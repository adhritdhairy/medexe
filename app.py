from flask import Flask, render_template_string, request, redirect, url_for, send_file, jsonify, Response, session
from werkzeug.security import generate_password_hash, check_password_hash
import pandas as pd
from datetime import datetime, timedelta
import os
import sys
import io
import math
import secrets

from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

app = Flask(__name__)

# Session secret key: reused across restarts if set via environment
# variable, otherwise a random one is generated (which will log
# everyone out on restart, but the app still works fine either way).
app.secret_key = os.environ.get("REAGENT_APP_SECRET_KEY", secrets.token_hex(32))

# Session cookie name: MUST be unique per app. Several of this developer's
# Flask apps run on the same PC/LAN address (just different ports), and
# browsers share cookies by hostname only, not by port. Without a unique
# name here, logging into one app overwrites another app's "session"
# cookie and silently logs it out. Do not rename this to "session" or
# reuse this exact name in another app.
app.config["SESSION_COOKIE_NAME"] = "reagent_tracker_session"

# How long a session lasts when someone checks "Remember me" at login.
# Without checking it, the session is a normal browser-session cookie
# that ends when the browser closes (Flask's default) — unaffected by
# this setting.
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=30)

# Per-person accounts are stored in reagent_users.xlsx (passwords are
# hashed, never stored as plain text). See ensure_default_admin() below
# for what happens the very first time the app runs with no users yet.

# When bundled into a standalone .exe (PyInstaller), __file__ resolves to a
# throwaway extraction folder that's wiped between runs, so data files must
# live next to the .exe itself instead — otherwise every restart would look
# like a fresh install with no data.
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILENAME = os.path.join(BASE_DIR, "reagent_database.xlsx")
HISTORY_DB_FILENAME = os.path.join(BASE_DIR, "reagent_history.xlsx")
RECEIPTS_DB_FILENAME = os.path.join(BASE_DIR, "reagent_receipts.xlsx")
CONSUMPTION_LOG_FILENAME = os.path.join(BASE_DIR, "reagent_consumption_log.xlsx")
USERS_FILENAME = os.path.join(BASE_DIR, "reagent_users.xlsx")
AUDIT_LOG_FILENAME = os.path.join(BASE_DIR, "reagent_audit_log.xlsx")

# In-app safety net: a short-lived, pre-write backup for every save, kept
# separate from the scheduled/external backup job. Not a replacement for
# real backups (it lives on the same disk) — it only protects against a
# single bad save overwriting the last-known-good file.
BACKUP_DIR = os.path.join(BASE_DIR, "_autobackups")
AUTOBACKUP_KEEP_PER_FILE = 20  # most-recent N backups kept per source file

DAYS_LIST = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]

import time

class ExcelFileLockedError(Exception):
    """Raised when a save fails because the xlsx file is locked by another
    program (most commonly: someone has it open in Excel on Windows)."""
    pass

def safe_write_excel(df, filename):
    """
    Write an Excel file safely:
      1. Back up the existing file (if any) to BACKUP_DIR with a timestamp.
      2. Write the new content to a temp file first.
      3. Atomically replace the target file with the temp file, retrying
         briefly if something else (antivirus scan, Excel itself, OneDrive
         sync, etc.) has the file locked for a moment.
    This avoids ever leaving a half-written/corrupted file on disk (e.g. if
    the app crashes or loses power mid-save), and keeps a rolling history of
    prior versions in case a bad save needs to be rolled back.
    """
    os.makedirs(BACKUP_DIR, exist_ok=True)

    if os.path.exists(filename):
        base = os.path.splitext(os.path.basename(filename))[0]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(BACKUP_DIR, f"{base}_{ts}.xlsx")
        try:
            with open(filename, "rb") as src, open(backup_path, "wb") as dst:
                dst.write(src.read())
        except Exception:
            pass  # never let a backup failure block the actual save

        # Prune old backups for this file, keep only the most recent N
        try:
            existing = sorted(
                f for f in os.listdir(BACKUP_DIR)
                if f.startswith(base + "_") and f.endswith(".xlsx")
            )
            for old_file in existing[:-AUTOBACKUP_KEEP_PER_FILE]:
                os.remove(os.path.join(BACKUP_DIR, old_file))
        except Exception:
            pass

    root, ext = os.path.splitext(filename)
    tmp_path = f"{root}.tmp{ext}"
    df.to_excel(tmp_path, index=False, engine="openpyxl")

    # Windows can briefly deny a rename/replace if the destination file is
    # open in Excel, being scanned by antivirus, or mid-sync with
    # OneDrive/Dropbox. Retry with gradual backoff before giving up, since
    # these locks are usually released within a few seconds.
    last_error = None
    delays = [0.3, 0.3, 0.5, 0.5, 1, 1, 1, 1.5, 1.5, 2, 2]  # ~12 seconds total
    for delay in delays:
        try:
            os.replace(tmp_path, filename)
            return
        except PermissionError as e:
            last_error = e
            time.sleep(delay)
    try:
        os.replace(tmp_path, filename)
        return
    except PermissionError as e:
        last_error = e

    # Still locked after retrying — clean up the temp file and fail with a
    # clear, human-readable message instead of a raw stack trace/500 error.
    try:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
    except Exception:
        pass
    raise ExcelFileLockedError(
        f"Could not save — {os.path.basename(filename)} appears to be open in Excel or "
        f"another program on the server computer. Please close it there and try again."
    )

def get_ordinal_suffix(d):
    return 'th' if 11 <= d <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(d % 10, 'th')

def format_date_with_suffix(date_obj):
    day = date_obj.day
    suffix = get_ordinal_suffix(day)
    return f"{day}{suffix} {date_obj.strftime('%B %Y')}"

def get_current_week_string():
    current_date = datetime.now()
    current_monday = current_date - timedelta(days=current_date.weekday())
    current_saturday = current_monday + timedelta(days=5)
    return f"Current Week ({format_date_with_suffix(current_monday)} to {format_date_with_suffix(current_saturday)})"

import sqlite3
import json
import threading

DB_PATH = os.path.join(BASE_DIR, "reagent_data.db")

# The app runs multi-threaded (threaded=True) on a LAN with several
# staff using it at once. Every data change follows a "load the whole
# list -> modify it in memory -> save the whole list back" cycle. Without
# coordination, two overlapping saves can interleave so that the second
# one, having read the list *before* the first one's write landed,
# overwrites the first one's change — a classic lost update, which in
# testing dropped a whole batch record under concurrent stock entries.
# This single global lock is held across the entire read-modify-write
# critical section of every data-mutating request (via the
# @serialized_write decorator below), so those cycles run one at a time.
# It's reentrant so a handler that itself calls another locked helper
# won't deadlock. Reads that don't write don't take the lock, so viewing
# pages stays fully concurrent.
_WRITE_LOCK = threading.RLock()

def serialized_write(view_func):
    """Decorator: run this request handler while holding the global write
    lock, so its load-modify-save cycle can't interleave with another
    writer's and lose an update. Applied to every mutating route."""
    from functools import wraps
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        with _WRITE_LOCK:
            return view_func(*args, **kwargs)
    return wrapper

def get_db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.execute("PRAGMA busy_timeout = 15000")
    conn.execute("PRAGMA journal_mode = WAL")
    return conn

TABLE_NAMES = ["items", "history", "receipts", "consumption_log", "audit_log", "users", "batches"]

def init_db():
    conn = get_db()
    for name in TABLE_NAMES:
        conn.execute(f"CREATE TABLE IF NOT EXISTS {name} (id INTEGER PRIMARY KEY AUTOINCREMENT, data TEXT NOT NULL)")
    conn.commit()
    conn.close()

SNAPSHOT_DIR = os.path.join(BASE_DIR, "_autobackups")
SNAPSHOT_INTERVAL_SECONDS = 2 * 60 * 60  # every 2 hours while the app is in use
SNAPSHOT_KEEP_COUNT = 40  # roughly a week's worth at this interval

def maybe_take_db_snapshot():
    """
    Periodic in-app safety net, separate from the nightly external backup
    task: every couple of hours while the app is actively being used,
    take a safe, consistent snapshot of the live database using SQLite's
    own backup API (not a raw file copy, which can capture an
    inconsistent state on a live WAL-mode database). This closes the gap
    between once-a-day scheduled backups in case something needs to be
    rolled back from earlier the same day. Cheap to check on every
    request — does almost nothing unless the interval has passed.
    """
    try:
        os.makedirs(SNAPSHOT_DIR, exist_ok=True)
        marker_path = os.path.join(SNAPSHOT_DIR, ".last_snapshot")
        now = time.time()
        if os.path.exists(marker_path):
            last = os.path.getmtime(marker_path)
            if now - last < SNAPSHOT_INTERVAL_SECONDS:
                return

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        snapshot_path = os.path.join(SNAPSHOT_DIR, f"reagent_data_{ts}.db")
        src = sqlite3.connect(DB_PATH)
        dst = sqlite3.connect(snapshot_path)
        src.backup(dst)
        dst.close()
        src.close()

        with open(marker_path, "w") as f:
            f.write(ts)

        existing = sorted(
            f for f in os.listdir(SNAPSHOT_DIR)
            if f.startswith("reagent_data_") and f.endswith(".db")
        )
        for old_file in existing[:-SNAPSHOT_KEEP_COUNT]:
            os.remove(os.path.join(SNAPSHOT_DIR, old_file))
        print(f"[snapshot] Took a database snapshot: reagent_data_{ts}.db")
    except Exception as e:
        # A missed snapshot must never block the app from working — but
        # printing it means a real problem (e.g. a permissions issue) is
        # visible in the terminal instead of failing invisibly forever.
        print(f"[snapshot] Could not take a database snapshot: {e}")

def load_table(name):
    conn = get_db()
    rows = conn.execute(f"SELECT data FROM {name} ORDER BY id").fetchall()
    conn.close()
    return [json.loads(r[0]) for r in rows]

def save_table(name, data):
    """
    Replaces the entire table's contents in one transaction — same
    "read everything, modify the list, write everything back" pattern
    the app already uses throughout, just backed by SQLite instead of an
    .xlsx file. Being a real transaction means a crash mid-write rolls
    back cleanly instead of risking a corrupted file, and — critically —
    nothing on Windows (Explorer previews, Search indexing, antivirus,
    leftover Office services) recognizes a .db file as a document to
    open, so this fully removes the "file appears to be open elsewhere"
    class of failure the .xlsx-based storage was exposed to.
    """
    conn = get_db()
    try:
        conn.execute(f"DELETE FROM {name}")
        conn.executemany(f"INSERT INTO {name} (data) VALUES (?)", [(json.dumps(row),) for row in data])
        conn.commit()
    finally:
        conn.close()

def _migrate_xlsx_to_sqlite_if_needed():
    """
    One-time migration, run automatically on first startup after this
    update: if a table is still empty but the old .xlsx file for it
    exists on disk, read the old file in and populate the table. Old
    .xlsx files are left in place afterward (untouched, harmless) as a
    historical reference — the app just stops reading from them.
    """
    init_db()
    legacy_files = {
        "items": DB_FILENAME,
        "history": HISTORY_DB_FILENAME,
        "receipts": RECEIPTS_DB_FILENAME,
        "consumption_log": CONSUMPTION_LOG_FILENAME,
        "audit_log": AUDIT_LOG_FILENAME,
        "users": USERS_FILENAME,
    }
    conn = get_db()
    for table, path in legacy_files.items():
        count = conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
        if count == 0 and os.path.exists(path):
            try:
                df = pd.read_excel(path)
                records = df.fillna("").to_dict('records')
                if records:
                    conn.executemany(f"INSERT INTO {table} (data) VALUES (?)", [(json.dumps(r, default=str),) for r in records])
                    conn.commit()
                    print(f"Migrated {len(records)} existing row(s) from {os.path.basename(path)} into the database.")
            except Exception as e:
                print(f"Note: could not auto-migrate {os.path.basename(path)} ({e}). It was left untouched.")
    conn.close()

def _migrate_items_to_batches_if_needed():
    """
    One-time migration for the new batch-tracking feature: if the
    batches table is still empty but items already have stock (Total
    Qty), create one "legacy" batch per item carrying over its current
    Total Qty, Batch No., and Expiry Date — so existing stock isn't
    orphaned outside the new batch system. From then on, all further
    stock changes go through proper batch records.
    """
    batches = load_batches()
    if batches:
        return  # already migrated (or batches already exist) — never re-run
    items = load_data()
    new_batches = []
    for item in items:
        qty = to_number(item.get("Total Qty", 0))
        if qty > 0:
            new_batches.append({
                "Item Name": item.get("Item Name", ""),
                "Batch No.": item.get("Batch No.", "") or "",
                "Received Date": datetime.now().strftime("%Y-%m-%d"),
                "Expiry Date": item.get("Expiry Date", "") or "",
                "Ref No": "(migrated - pre-existing stock)",
                "Qty Received": qty,
                "Qty Remaining": qty,
            })
    if new_batches:
        save_batches(new_batches)
        print(f"Created {len(new_batches)} starting batch record(s) from existing item stock.")


def _repair_missing_migrated_batches():
    """
    One-time repair for data migrated by an earlier version whose batch
    migration used a strict float() that rejected comma-grouped numbers
    like "14,000". Those items ended up with a positive Total Qty but NO
    backing batch, so their stock didn't show in the Batch Breakdown and
    would have been zeroed on the next recompute. Here we find any
    non-hidden item that has a real Total Qty but zero batch records of
    its own, and recreate the migrated backing batch from the item's own
    stored Total Qty / Batch No. / Expiry. This only ADDS the missing
    batch for stock the item already claims to have — it never changes an
    item that already has batches, so it's safe to run every startup and
    a no-op once everything is healthy.
    """
    try:
        data = load_data()
        batches = load_batches()
        names_with_batches = {b.get("Item Name") for b in batches}
        repaired = 0
        for item in data:
            if item.get("Hidden"):
                continue
            name = item.get("Item Name", "")
            if not name or name in names_with_batches:
                continue
            qty = to_number(item.get("Total Qty", 0))
            if qty > 0:
                batches.append({
                    "Item Name": name,
                    "Batch No.": item.get("Batch No.", "") or "",
                    "Received Date": datetime.now().strftime("%Y-%m-%d"),
                    "Expiry Date": item.get("Expiry Date", "") or "",
                    "Ref No": "(migrated - pre-existing stock)",
                    "Qty Received": qty,
                    "Qty Remaining": qty,
                })
                names_with_batches.add(name)
                repaired += 1
        if repaired:
            save_batches(batches)
            # Normalize the items' Total Qty to a clean numeric string so a
            # stored "14,000" becomes "14000", matching the batch it now
            # has and keeping later recompute() consistent.
            fresh = load_data()
            for item in fresh:
                if item.get("Hidden"):
                    continue
                recompute_item_from_batches(item.get("Item Name", ""), fresh, batches)
            save_data(fresh)
            print(f"Repaired {repaired} item(s) whose pre-existing stock had no batch record.")
    except Exception as e:
        # A repair failure must never stop the app from starting.
        print(f"[repair] skipped: {e}")


def load_data():
    data = load_table("items")
    if not data:
        return [
            {
                "Department": "BIOCHEMISTRY",
                "Type": "REAGENTS",
                "Item Name": "GLUCOSE",
                "Ledger No.": "L15-144",
                "Total Qty": "20.0",
                "Register No.": "C1-78",
                "Min Qty": "10",
                "Expiry Date": "",
                "Batch No.": "",
                "Hidden": False,
                "Monday": "", "Tuesday": "", "Wednesday": "", "Thursday": "", "Friday": "", "Saturday": "",
                "Last_Reset_Week": "",
                "Balance": ""
            }
        ]
    for row in data:
        if "Last_Reset_Week" not in row:
            row["Last_Reset_Week"] = ""
        if "Ledger No." not in row:
            row["Ledger No."] = ""
        if "Total Qty" not in row:
            row["Total Qty"] = ""
        if "Register No." not in row:
            row["Register No."] = ""
        if "Min Qty" not in row:
            row["Min Qty"] = "10"
        if "Expiry Date" not in row:
            row["Expiry Date"] = ""
        if "Balance" not in row:
            row["Balance"] = ""
        if "Batch No." not in row:
            row["Batch No."] = ""
        raw_hidden = row.get("Hidden", False)
        if isinstance(raw_hidden, bool):
            row["Hidden"] = raw_hidden
        else:
            row["Hidden"] = str(raw_hidden).strip().lower() in ("true", "1", "yes")
        for day in DAYS_LIST:
            if day not in row:
                row[day] = ""
    return data

def save_data(data):
    save_table("items", data)

def load_history():
    return load_table("history")

def save_history(history_data):
    save_table("history", history_data)

def load_receipts():
    return load_table("receipts")

def save_receipts(receipts_data):
    save_table("receipts", receipts_data)

def normalize_consumption_row(row):
    """
    Older versions of this app (or manually-edited log files) stored
    'Week' (the Monday of that week) + 'Day' instead of an exact 'Date',
    and 'Total Consumed' instead of 'Qty Consumed'. If a row is missing
    the current-schema fields but has the old ones, reconstruct them so
    downstream code (generate_consumption_pdf, etc.) always finds
    'Date' and 'Qty Consumed' regardless of which schema wrote the row.
    """
    if not row.get("Date"):
        week_str = row.get("Week")
        day_name = row.get("Day")
        if week_str:
            try:
                week_start = datetime.strptime(str(week_str).split('T')[0], '%Y-%m-%d').date()
                day_indices = {"Monday": 0, "Tuesday": 1, "Wednesday": 2,
                                "Thursday": 3, "Friday": 4, "Saturday": 5, "Sunday": 6}
                offset = day_indices.get(day_name, 0)
                row["Date"] = (week_start + timedelta(days=offset)).strftime('%Y-%m-%d')
            except Exception:
                row["Date"] = str(week_str)

    if not row.get("Qty Consumed") and row.get("Total Consumed") not in (None, ""):
        row["Qty Consumed"] = row.get("Total Consumed")

    return row

def load_consumption_log():
    records = load_table("consumption_log")
    return [normalize_consumption_row(r) for r in records]

def save_consumption_log(log_data):
    save_table("consumption_log", log_data)

def load_audit_log():
    return load_table("audit_log")

def log_audit(action, item_name="", details=""):
    """
    Record who did what and when. Staff name comes from the logged-in
    account.
    """
    try:
        entries = load_audit_log()
        entries.append({
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Staff": session.get("username", "Unknown"),
            "Action": action,
            "Item Name": item_name,
            "Details": details,
        })
        save_table("audit_log", entries)
    except Exception:
        pass  # audit logging must never block the actual user action

def load_users():
    return load_table("users")

def save_users(users):
    save_table("users", users)

def load_batches():
    return load_table("batches")

def save_batches(batches):
    save_table("batches", batches)

def _batch_sort_key(batch):
    """FEFO order: earliest expiry first. Batches with no expiry date are
    treated as expiring last (used only after every dated batch is gone)."""
    expiry = batch.get("Expiry Date") or ""
    return (expiry == "", expiry)

def recompute_item_from_batches(item_name, data, batches):
    """
    Recalculates an item's Total Qty, Expiry Date, and Batch No. summary
    field from its actual batch records. Total Qty becomes the sum of
    what's left in every batch that still has stock; Expiry Date becomes
    the soonest expiry among those active batches (the one that will be
    drawn from next); Batch No. shows that lead batch, plus a count of
    any others still in stock. Mutates the matching row in `data`
    in-place; does not save — the caller saves both data and batches.
    """
    active = [b for b in batches if b.get("Item Name") == item_name and to_number(b.get("Qty Remaining", 0)) > 0]
    active.sort(key=_batch_sort_key)
    total_qty = sum(to_number(b.get("Qty Remaining", 0)) for b in active)

    if active:
        lead = active[0]
        expiry = lead.get("Expiry Date") or ""
        batch_summary = lead.get("Batch No.", "") or "(no batch no.)"
        if len(active) > 1:
            batch_summary += f" (+{len(active) - 1} more)"
    else:
        expiry = ""
        batch_summary = ""

    for row in data:
        if row.get("Item Name") == item_name:
            row["Total Qty"] = str(total_qty)
            row["Expiry Date"] = expiry
            row["Batch No."] = batch_summary
            break

def deduct_stock_fefo(item_name, batches, qty_to_deduct, preferred_batch_no=None):
    """
    Deducts qty_to_deduct from the item's batches. By default this is
    oldest-expiring first (FEFO), automatically spilling into the next
    batch if one isn't enough. If preferred_batch_no is given (an
    operator explicitly chose a batch — e.g. it's already open on the
    bench), that batch is drawn from first instead; FEFO order still
    applies automatically for the rest if that batch runs out.
    Mutates `batches` in place. Returns (used, shortfall) where `used` is
    a list of (batch_no, qty_used_from_that_batch) actually deducted, and
    `shortfall` is any amount that couldn't be covered by recorded batch
    stock (logged, but not blocked — matches how the app already allows
    consumption entries to exceed recorded stock rather than rejecting
    them outright).
    """
    remaining = qty_to_deduct
    used = []
    active = [b for b in batches if b.get("Item Name") == item_name and to_number(b.get("Qty Remaining", 0)) > 0]
    active.sort(key=_batch_sort_key)

    if preferred_batch_no:
        preferred = [b for b in active if (b.get("Batch No.", "") or "(no batch no.)") == preferred_batch_no]
        rest = [b for b in active if (b.get("Batch No.", "") or "(no batch no.)") != preferred_batch_no]
        active = preferred + rest

    for batch in active:
        if remaining <= 0:
            break
        available = to_number(batch.get("Qty Remaining", 0))
        take = min(available, remaining)
        if take > 0:
            batch["Qty Remaining"] = available - take
            used.append((batch.get("Batch No.", "") or "(no batch no.)", take))
            remaining -= take

    return used, remaining

def find_matching_batch_index(batches, item_name, ref_no):
    """
    Receipts and batches aren't linked by a strict ID — a receipt creates
    a batch at the time it's added, matched by Item Name + Ref No
    (challan/indent number), which in practice is unique per delivery.
    Returns the batch's index in `batches`, or None if no confident match
    (e.g. blank ref_no, or it's very old data from before batch tracking
    existed) — callers must handle the "no match" case gracefully rather
    than guessing.
    """
    if not ref_no:
        return None
    for i, b in enumerate(batches):
        if b.get("Item Name") == item_name and b.get("Ref No") == ref_no:
            return i
    return None

def restore_batch_qty(batches, batch_index, restore_amount):
    """
    Reverses a receipt's worth of stock out of the batch it created —
    used when a receipt is edited down or deleted entirely. Never lets
    Qty Remaining go negative, since some of that batch's stock may
    already have been legitimately consumed (that consumption history
    is never erased — this only removes the *unused* portion, capped at
    what's actually left).
    """
    batch = batches[batch_index]
    current_remaining = to_number(batch.get("Qty Remaining", 0))
    current_received = to_number(batch.get("Qty Received", 0))
    batch["Qty Remaining"] = max(0.0, current_remaining - restore_amount)
    batch["Qty Received"] = max(0.0, current_received - restore_amount)

def parse_batch_note(batch_note):
    """
    Parses a stored consumption-log 'Batch No.' string like
    'B-NEW:10, (no batch no.):5, [2 short of recorded batch stock]'
    into [(batch_no, qty), ...], ignoring the bracketed shortfall note.
    """
    pairs = []
    if not batch_note:
        return pairs
    for part in str(batch_note).split(','):
        part = part.strip()
        if not part or part.startswith('['):
            continue
        if ':' not in part:
            continue
        name, qty_str = part.rsplit(':', 1)
        try:
            pairs.append((name.strip(), float(qty_str.strip())))
        except ValueError:
            continue
    return pairs

def restore_consumed_qty(batches, item_name, batch_no, qty):
    """
    Puts previously-consumed stock back into the specific batch it was
    drawn from — used when correcting or deleting a past consumption
    entry. Capped at the batch's original Qty Received, so a correction
    can never inflate stock beyond what was ever actually received.
    """
    for b in batches:
        if b.get("Item Name") == item_name and (b.get("Batch No.", "") or "(no batch no.)") == batch_no:
            received = to_number(b.get("Qty Received", 0))
            current = to_number(b.get("Qty Remaining", 0))
            b["Qty Remaining"] = min(received, current + qty)
            return True
    return False

def ensure_default_admin():
    """
    First time the app ever runs, there are no accounts yet, so nobody
    could log in. Create one default admin account automatically so the
    app is usable, and print the password to the console so whoever
    started the app can see it and change it immediately.
    """
    if not load_users():
        default_password = "admin123"
        users = [{
            "Username": "admin",
            "Password Hash": generate_password_hash(default_password),
            "Is Admin": True,
        }]
        save_users(users)
        print("=" * 60)
        print("No user accounts found — created a default admin account:")
        print("   Username: admin")
        print(f"   Password: {default_password}")
        print("Please log in and change this password immediately")
        print("(or create your own account and delete this one).")
        print("=" * 60)

def find_user(username):
    for u in load_users():
        if str(u.get("Username", "")).strip().lower() == str(username).strip().lower():
            return u
    return None

# Runs once when the app process starts: creates the SQLite database if it
# doesn't exist yet, and — only the very first time, if old .xlsx data
# files are found and the database is still empty — copies that data in.
# After this, the app reads and writes exclusively through SQLite; the old
# .xlsx files are left on disk untouched as a historical reference.
_migrate_xlsx_to_sqlite_if_needed()

def to_number(value, default=0.0):
    """
    Tolerantly coerce a stored value to a float. Handles the messy
    real-world forms that quantities can arrive in — plain numbers,
    numeric strings, comma-grouped strings like "14,000" (which plain
    float() rejects, and which was causing migrated stock to silently
    vanish because its batch never got created), surrounding
    whitespace, and blanks/None. Anything genuinely un-parseable falls
    back to `default` instead of raising. This is the single place
    quantity parsing tolerance lives, so every reader behaves the same.
    """
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if s == "":
        return default
    s = s.replace(",", "")  # strip thousands separators e.g. "14,000"
    try:
        num = float(s)
    except (ValueError, TypeError):
        return default
    if math.isnan(num) or math.isinf(num):
        return default
    return num

# Run these after to_number() is defined, since both depend on it for
# tolerant quantity parsing (a comma-grouped number like "14,000" must
# not be silently dropped).
_migrate_items_to_batches_if_needed()
_repair_missing_migrated_batches()

def parse_nonneg_number(value, allow_blank=True):
    """
    Returns (is_valid, cleaned_value). Accepts blank as valid (meaning
    "not set") when allow_blank=True. Rejects negative numbers and
    anything that isn't a plain number, so a stray letter or a
    fat-fingered '-5' can't silently corrupt a quantity field.
    """
    if value is None or str(value).strip() == "":
        return (True, "") if allow_blank else (False, None)
    try:
        num = float(str(value).strip())
    except ValueError:
        return (False, None)
    if num < 0 or math.isnan(num) or math.isinf(num):
        return (False, None)
    return (True, str(value).strip())

def sanitize_batch_no(value):
    """
    Batch numbers are stored inside the consumption log's 'Batch No.'
    note as a comma-and-colon delimited string (e.g. 'B1:10, B2:5'), and
    that note has to parse back cleanly when a consumption entry is
    later edited or deleted so the right quantity returns to the right
    batch. A literal comma or colon inside a batch number would corrupt
    that round-trip and silently lose stock, so those two characters are
    replaced with a space at the single point batch numbers enter the
    system. Everything else the user types is preserved exactly.
    """
    if value is None:
        return ""
    return str(value).replace(",", " ").replace(":", " ").strip()

def build_pdf_response(title, meta_line, columns, rows, col_widths, filename, bold_columns=None):
    """
    Shared PDF builder used by every report in the app, so each report
    route only needs to supply its title, a one-line summary, column
    headers, and the row data — the layout/styling stays consistent.
    bold_columns: optional list of column indices to render in bold
    (e.g. a consumption count column), body rows only.

    Every cell is wrapped in a Paragraph (not a plain string) so long
    text — item names especially — wraps onto a second line within its
    own column and the row grows taller, instead of overflowing into
    neighboring cells the way plain table text does when it's wider
    than the column.
    """
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=15, leftMargin=15, topMargin=20, bottomMargin=20)
    elements = []
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontSize=15, alignment=1, textColor=colors.HexColor('#2c3e50'))
    subtitle_style = ParagraphStyle('SubTitleStyle', parent=styles['Normal'], fontSize=9, alignment=1, textColor=colors.HexColor('#555555'))

    elements.append(Paragraph(title, title_style))
    elements.append(Spacer(1, 6))
    elements.append(Paragraph(meta_line, subtitle_style))
    elements.append(Spacer(1, 15))

    header_style = ParagraphStyle('TableHeader', parent=styles['Normal'], fontSize=7.5, leading=9, textColor=colors.white, fontName='Helvetica-Bold', alignment=1)
    cell_style = ParagraphStyle('TableCell', parent=styles['Normal'], fontSize=7, leading=8.5, alignment=1)
    bold_cell_style = ParagraphStyle('TableCellBold', parent=cell_style, fontName='Helvetica-Bold', fontSize=8)
    bold_columns = bold_columns or []

    def wrap_cell(value, style):
        text = str(value) if value not in (None, '') else '-'
        text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        return Paragraph(text, style)

    header_row = [wrap_cell(c, header_style) for c in columns]
    body_rows = rows if rows else [["-"] * (len(columns) - 1) + ["No matching records found."]]
    wrapped_rows = [
        [wrap_cell(cell, bold_cell_style if i in bold_columns else cell_style) for i, cell in enumerate(row)]
        for row in body_rows
    ]

    table_data = [header_row] + wrapped_rows
    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#2c3e50')),
        ('TOPPADDING', (0,0), (-1,0), 6),
        ('BOTTOMPADDING', (0,0), (-1,0), 6),
        ('BACKGROUND', (0,1), (-1,-1), colors.HexColor('#f8f9fa')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#dddddd')),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,1), (-1,-1), 3),
        ('BOTTOMPADDING', (0,1), (-1,-1), 3),
    ]))
    elements.append(t)
    doc.build(elements)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

def build_excel_response(columns, rows, filename):
    """Excel counterpart to build_pdf_response — same data, .xlsx output."""
    df = pd.DataFrame(rows, columns=columns) if rows else pd.DataFrame(columns=columns)
    buffer = io.BytesIO()
    df.to_excel(buffer, index=False, engine="openpyxl")
    buffer.seek(0)
    return send_file(
        buffer, as_attachment=True, download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

POLISH_CSS = """
        :root {
            --app-bg: #eef1f6; --app-surface: #ffffff; --app-border: #e3e8ef;
            --app-text: #1f2937; --app-muted: #6b7280; --app-primary: #2563eb;
            --app-primary-hover: #1d4ed8; --app-radius: 12px; --app-radius-sm: 8px;
            --app-shadow: 0 1px 3px rgba(16,24,40,0.06), 0 1px 2px rgba(16,24,40,0.04);
            --app-shadow-md: 0 4px 12px rgba(16,24,40,0.08);
        }
        body { background-color: var(--app-bg); font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; }
        .card, .table-container { border-radius: var(--app-radius) !important; box-shadow: var(--app-shadow) !important; border: 1px solid var(--app-border) !important; }
        .btn { border-radius: var(--app-radius-sm) !important; font-weight: 500; transition: all 0.15s ease; }
        .btn-sm { border-radius: 7px !important; }
        .btn:hover { transform: translateY(-1px); box-shadow: var(--app-shadow-md); }
        .btn:active { transform: translateY(0); }
        .btn-primary { background-color: var(--app-primary); border-color: var(--app-primary); }
        .btn-primary:hover { background-color: var(--app-primary-hover); border-color: var(--app-primary-hover); }
        .btn-success { background-color: #16a34a; border-color: #16a34a; }
        .btn-success:hover { background-color: #15803d; border-color: #15803d; }
        .dropdown-menu { border-radius: var(--app-radius) !important; border: 1px solid var(--app-border); box-shadow: var(--app-shadow-md); padding: 6px; }
        .dropdown-item { border-radius: 7px; padding: 7px 12px; }
        .dropdown-item:hover { background-color: #eff4ff; color: var(--app-primary); }
        .form-control, .form-select { border-radius: var(--app-radius-sm); border-color: var(--app-border); }
        .form-control:focus, .form-select:focus { border-color: var(--app-primary); box-shadow: 0 0 0 3px rgba(37,99,235,0.12); }
        .modal-content { border-radius: var(--app-radius) !important; border: none; box-shadow: 0 10px 40px rgba(16,24,40,0.18); }
        .modal-header { border-top-left-radius: var(--app-radius); border-top-right-radius: var(--app-radius); }
        .alert { border-radius: var(--app-radius-sm); }
        body.dark-mode {
            --app-bg: #0f1419; --app-surface: #1a1f27; --app-border: #2a313c;
            --app-text: #e5e9f0; --app-muted: #9aa4b2; --app-primary: #3b82f6;
            --app-primary-hover: #60a5fa; --app-shadow: 0 1px 3px rgba(0,0,0,0.4);
            --app-shadow-md: 0 4px 14px rgba(0,0,0,0.5);
        }
        body.dark-mode .card, body.dark-mode .table-container { border-color: #2a313c !important; }
        body.dark-mode .dropdown-item:hover { background-color: #1e2b3f; color: #60a5fa; }
        body.dark-mode .form-control:focus, body.dark-mode .form-select:focus { border-color: #3b82f6; box-shadow: 0 0 0 3px rgba(59,130,246,0.2); }
"""

DARK_MODE_CSS = """
        body.dark-mode { background-color: #16181d; color: #e0e0e0; }
        body.dark-mode .card, body.dark-mode .table-container,
        body.dark-mode .bg-white, body.dark-mode .row.mb-3.g-2.bg-white,
        body.dark-mode .bg-light,
        body.dark-mode .modal-content { background-color: #23262e !important; color: #e0e0e0; }
        /* Bootstrap's .text-dark utility carries its own !important, which
           otherwise wins over our .bg-light background-darkening above —
           leaving dark text invisible against the now-dark background
           (this is exactly what was happening to the Expiry Date badge).
           Scoped to .bg-light specifically so badges that intentionally
           keep a bright background in both themes (bg-warning etc.) keep
           their correct dark text rather than getting overridden too. */
        body.dark-mode .bg-light.text-dark { color: #e0e0e0 !important; }
        /* Setting Bootstrap's own table CSS variables (rather than
           fighting its table-striped/table-hover CSS with our own class
           rules) robustly darkens every table app-wide — including ones
           Bootstrap's striping would otherwise keep light regardless of
           our other overrides. */
        body.dark-mode .table {
            --bs-table-bg: #23262e;
            --bs-table-striped-bg: #262a32;
            --bs-table-striped-color: #e0e0e0;
            --bs-table-hover-bg: #2e3340;
            --bs-table-hover-color: #ffffff;
            --bs-table-color: #e0e0e0;
            --bs-table-border-color: #3a3f4b;
            color: #e0e0e0;
        }
        /* Direct fallback on top of the CSS-variable approach above —
           guarantees every table cell is actually dark even in cases
           where Bootstrap's own CSS doesn't fully pick up the custom
           properties (e.g. tables whose rows are inserted dynamically
           via JavaScript after the page has already loaded). */
        body.dark-mode table.table td, body.dark-mode table.table th:not(.week-header) {
            background-color: #23262e !important; color: #e0e0e0 !important;
        }
        body.dark-mode table.table thead th { background-color: #1a1d24 !important; color: #fff !important; }
        body.dark-mode table.table tbody tr:hover td { background-color: #2e3340 !important; }
        /* Explicit ID-scoped rules for tables whose rows are populated
           dynamically via JavaScript after the page loads — belt and
           suspenders on top of the class-based rules above. */
        body.dark-mode #receiptsLedgerTable td, body.dark-mode #receiptsLedgerTable th,
        body.dark-mode #itemBatchesBody td,
        body.dark-mode #consumptionLogTable td, body.dark-mode #consumptionLogTable th {
            background-color: #23262e !important; color: #e0e0e0 !important;
        }
        body.dark-mode tr.low-stock-alert td, body.dark-mode tr.hidden-row td { background-color: #4a2020 !important; color: #f0d0d0; }
        body.dark-mode tr.expiring-soon-alert td { background-color: #4a4020 !important; color: #f0ecd0; }
        body.dark-mode tr.table-danger td { background-color: #4a2020 !important; color: #f0d0d0; }
        body.dark-mode .form-control, body.dark-mode .form-select {
            background-color: #2b2f38; color: #e0e0e0; border-color: #444;
        }
        body.dark-mode .form-control::placeholder { color: #888; }
        body.dark-mode .text-muted { color: #9aa0aa !important; }
        body.dark-mode .card.text-center { background-color: #23262e !important; }
        /* Teal accent (inspired by a reference screenshot) for links and
           key interactive hover/active states — a small but noticeable
           refinement over plain default blue, without touching the
           overall dark background/layout that already works well. */
        body.dark-mode a { color: #20c997; }
        body.dark-mode a:hover { color: #3ddba8; }
        body.dark-mode .form-control:focus, body.dark-mode .form-select:focus {
            border-color: #20c997; box-shadow: 0 0 0 0.2rem rgba(32,201,151,0.25);
        }
        body.dark-mode th.sortable-col:hover { background-color: #1e4038 !important; }
        body.dark-mode .accordion-button:not(.collapsed) { color: #20c997 !important; }
        body.dark-mode .dropdown-menu { background-color: #23262e; }
        body.dark-mode .dropdown-item { color: #e0e0e0; }
        body.dark-mode .dropdown-item:hover { background-color: #1e4038; color: #20c997; }
        body.dark-mode tr.dept-group-header td { background-color: #2b2f38 !important; color: #e0e0e0; }
        body.dark-mode .accordion-item, body.dark-mode .accordion-body { background-color: #23262e; color: #e0e0e0; }
        body.dark-mode .accordion-button { background-color: #2b2f38; color: #e0e0e0; }
        body.dark-mode .accordion-button:not(.collapsed) { background-color: #1e4038; }
"""

DARK_MODE_RESTORE_SCRIPT = """
<script>
    document.addEventListener("DOMContentLoaded", function() {
        // Applies whatever Dark Mode preference was set on the main
        // tracker page, so it stays consistent across every other page
        // too — this page doesn't have its own toggle, it just respects
        // the setting already saved. Defaults to ON if nothing has been
        // saved yet, matching the main page's own default.
        let darkPref = localStorage.getItem("reagentDarkMode");
        if (darkPref === null || darkPref === "true") {
            document.body.classList.add("dark-mode");
        }
    });
</script>
"""

RESULTS_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ title }} - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background-color: #f4f6f9; }
        th { position: sticky; top: 0; background: #2c3e50; color: white; }
        @media print {
            body { background-color: white; }
            .no-print { display: none !important; }
            .table-responsive { max-height: none !important; overflow: visible !important; }
            th { position: static !important; }
            table { font-size: 11px; }
        }
    </style>
    <style>""" + POLISH_CSS + DARK_MODE_CSS + """</style>
</head>
<body>
<div class="container-fluid py-4">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3 no-print">&larr; Back to Tracker</a>
    <h4 class="mb-1">{{ title }}</h4>
    <p class="text-muted small mb-3">{{ meta_line }}</p>

    <form method="POST" class="mb-3 no-print">
        {% for key, values in hidden_fields.items() %}
            {% for v in values %}
            <input type="hidden" name="{{ key }}" value="{{ v }}">
            {% endfor %}
        {% endfor %}
        <button type="submit" formaction="{{ pdf_action }}" formtarget="_blank" class="btn btn-danger btn-sm">📥 Download as PDF</button>
        <button type="submit" formaction="{{ excel_action }}" formtarget="_blank" class="btn btn-success btn-sm ms-1">📊 Download as Excel</button>
        <button type="button" onclick="window.print()" class="btn btn-outline-secondary btn-sm ms-1">🖨️ Print</button>
        <span class="text-muted small ms-2">{{ rows|length }} record{{ 's' if rows|length != 1 else '' }} found</span>
    </form>

    <div class="table-responsive" style="max-height: 70vh;">
        <table class="table table-sm table-bordered table-striped bg-white mb-0">
            <thead><tr>{% for c in columns %}<th>{{ c }}</th>{% endfor %}</tr></thead>
            <tbody>
            {% for row in rows %}
                <tr>{% for cell in row %}<td{% if bold_last_column and loop.last %} class="fw-bold"{% endif %}>{{ cell }}</td>{% endfor %}</tr>
            {% endfor %}
            {% if not rows %}
                <tr><td colspan="{{ columns|length }}" class="text-center text-muted py-3">No matching records found.</td></tr>
            {% endif %}
            </tbody>
        </table>
    </div>
</div>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

def check_and_archive_weekly_data(data):
    current_date = datetime.now()
    current_monday = current_date - timedelta(days=current_date.weekday())
    current_monday_str = current_monday.strftime("%Y-%m-%d")
    
    history = load_history()
    updated = False

    for row in data:
        last_week = row.get("Last_Reset_Week", "")
        
        if last_week and last_week != current_monday_str:
            weekly_total = sum(float(row.get(d, 0) or 0) for d in DAYS_LIST)
            if weekly_total > 0:
                exists = any(str(h.get("Week_Start")) == str(last_week) and h.get("Item Name") == row.get("Item Name") for h in history)
                if not exists:
                    history.append({
                        "Week_Start": last_week,
                        "Department": row.get("Department"),
                        "Type": row.get("Type"),
                        "Item Name": row.get("Item Name"),
                        "Ledger No.": row.get("Ledger No."),
                        "Total Qty": row.get("Total Qty"),
                        "Register No.": row.get("Register No."),
                        "Weekly Total": weekly_total
                    })

            for day in DAYS_LIST:
                row[day] = ""
            row["Last_Reset_Week"] = current_monday_str
            updated = True
        elif not last_week:
            row["Last_Reset_Week"] = current_monday_str
            updated = True

    if updated:
        save_data(data)
        save_history(history)
        
    return data

LOGIN_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Sign in · Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        :root {
            --brand-900: #0f172a;
            --brand-800: #16233b;
            --brand-700: #1e3a5f;
            --brand-600: #2563eb;
            --brand-500: #3b82f6;
            --ink: #0f172a;
            --ink-soft: #475569;
            --line: #e2e8f0;
            --surface: #ffffff;
            --page: #eef2f7;
            --danger: #dc2626;
            --radius: 14px;
        }
        * { box-sizing: border-box; }
        html, body { height: 100%; }
        body {
            margin: 0;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
            background: var(--page);
            color: var(--ink);
            -webkit-font-smoothing: antialiased;
        }

        /* Split shell: brand panel + form panel */
        .auth-shell {
            display: flex;
            min-height: 100vh;
        }
        .auth-brand { flex: 1 1 52%; }
        .auth-form-wrap { flex: 1 1 48%; }

        /* ---- Left brand panel ---- */
        .auth-brand {
            position: relative;
            background: linear-gradient(160deg, var(--brand-900) 0%, var(--brand-800) 55%, var(--brand-700) 100%);
            color: #e6edf7;
            padding: 56px 60px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            overflow: hidden;
        }
        /* subtle, non-distracting geometric texture */
        .auth-brand::before {
            content: "";
            position: absolute; inset: 0;
            background-image:
                radial-gradient(circle at 18% 22%, rgba(59,130,246,0.18), transparent 38%),
                radial-gradient(circle at 88% 78%, rgba(37,99,235,0.14), transparent 42%);
            pointer-events: none;
        }
        .auth-brand > * { position: relative; z-index: 1; }
        .brand-logo {
            display: inline-flex; align-items: center; gap: 12px;
            font-weight: 700; font-size: 1.05rem; letter-spacing: 0.2px;
        }
        .brand-logo .mark {
            width: 40px; height: 40px; border-radius: 10px;
            background: rgba(255,255,255,0.10);
            border: 1px solid rgba(255,255,255,0.16);
            display: flex; align-items: center; justify-content: center;
            font-size: 20px;
        }
        .brand-headline {
            font-size: 2.05rem; line-height: 1.2; font-weight: 700;
            letter-spacing: -0.5px; margin: 0 0 14px; color: #f8fafc;
        }
        .brand-sub { font-size: 1.02rem; color: #b6c4da; max-width: 30ch; line-height: 1.55; margin: 0; }
        .brand-trust { display: flex; flex-direction: column; gap: 14px; margin-top: 8px; }
        .trust-item { display: flex; align-items: center; gap: 12px; font-size: 0.92rem; color: #cdd8ea; }
        .trust-item .ic {
            width: 30px; height: 30px; border-radius: 8px; flex: 0 0 auto;
            background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.14);
            display: flex; align-items: center; justify-content: center; font-size: 15px;
        }
        .brand-foot { font-size: 0.8rem; color: #8698b5; }

        /* ---- Right form panel ---- */
        .auth-form-wrap {
            display: flex; align-items: center; justify-content: center;
            padding: 40px 24px; background: var(--page);
        }
        .auth-card {
            width: 100%; max-width: 400px;
            background: var(--surface);
            border: 1px solid var(--line);
            border-radius: var(--radius);
            box-shadow: 0 10px 30px rgba(15,23,42,0.08), 0 2px 6px rgba(15,23,42,0.04);
            padding: 40px 36px;
        }
        .auth-card h1 { font-size: 1.5rem; font-weight: 700; letter-spacing: -0.3px; margin: 0 0 6px; color: var(--ink); }
        .auth-card .lede { font-size: 0.92rem; color: var(--ink-soft); margin: 0 0 26px; }

        .field { margin-bottom: 18px; }
        .field label {
            display: block; font-size: 0.82rem; font-weight: 600;
            color: #334155; margin-bottom: 7px; letter-spacing: 0.1px;
        }
        .input-wrap { position: relative; }
        .input-wrap .lead-ic {
            position: absolute; left: 13px; top: 50%; transform: translateY(-50%);
            color: #94a3b8; font-size: 15px; pointer-events: none; line-height: 1;
        }
        .auth-input {
            width: 100%; height: 46px;
            border: 1px solid #cbd5e1; border-radius: 10px;
            padding: 0 42px 0 40px; font-size: 0.95rem; color: var(--ink);
            background: #fff; transition: border-color .15s ease, box-shadow .15s ease;
        }
        .auth-input::placeholder { color: #9aa7b8; }
        .auth-input:hover { border-color: #94a3b8; }
        .auth-input:focus {
            outline: none; border-color: var(--brand-600);
            box-shadow: 0 0 0 3px rgba(37,99,235,0.16);
        }
        .pw-toggle {
            position: absolute; right: 6px; top: 50%; transform: translateY(-50%);
            border: none; background: transparent; color: #64748b;
            width: 34px; height: 34px; border-radius: 8px; cursor: pointer;
            display: flex; align-items: center; justify-content: center; font-size: 15px;
            transition: background .12s ease, color .12s ease;
        }
        .pw-toggle:hover { background: #f1f5f9; color: #334155; }
        .pw-toggle:focus-visible { outline: 2px solid var(--brand-600); outline-offset: 1px; }

        .row-between { display: flex; align-items: center; justify-content: space-between; margin: 4px 0 22px; }
        .remember { display: inline-flex; align-items: center; gap: 8px; font-size: 0.86rem; color: #475569; cursor: pointer; user-select: none; }
        .remember input { width: 16px; height: 16px; accent-color: var(--brand-600); cursor: pointer; }
        .link-subtle {
            font-size: 0.86rem; color: var(--brand-600); text-decoration: none; font-weight: 500;
            background: none; border: none; padding: 0; cursor: pointer;
        }
        .link-subtle:hover { color: var(--brand-700); text-decoration: underline; }

        .btn-signin {
            width: 100%; height: 48px; border: none; border-radius: 10px;
            background: var(--brand-600); color: #fff; font-size: 0.98rem; font-weight: 600;
            letter-spacing: 0.2px; cursor: pointer;
            display: inline-flex; align-items: center; justify-content: center; gap: 10px;
            transition: background .15s ease, box-shadow .15s ease, transform .05s ease;
            box-shadow: 0 1px 2px rgba(37,99,235,0.25);
        }
        .btn-signin:hover { background: var(--brand-700); box-shadow: 0 4px 14px rgba(37,99,235,0.30); }
        .btn-signin:focus-visible { outline: none; box-shadow: 0 0 0 3px rgba(37,99,235,0.35); }
        .btn-signin:active { transform: translateY(1px); }
        .btn-signin:disabled { background: #93b4f0; cursor: not-allowed; box-shadow: none; }
        .btn-signin .spinner {
            width: 16px; height: 16px; border: 2px solid rgba(255,255,255,0.5);
            border-top-color: #fff; border-radius: 50%; animation: spin .6s linear infinite; display: none;
        }
        .btn-signin.loading .spinner { display: inline-block; }
        .btn-signin.loading .label { opacity: 0.9; }
        @keyframes spin { to { transform: rotate(360deg); } }

        /* Error banner */
        .auth-error {
            display: flex; align-items: flex-start; gap: 10px;
            background: #fef2f2; border: 1px solid #fecaca; color: #991b1b;
            border-radius: 10px; padding: 11px 13px; font-size: 0.87rem; margin-bottom: 20px;
        }
        .auth-error .ic { font-size: 15px; line-height: 1.3; }
        .auth-input.is-invalid { border-color: var(--danger); box-shadow: 0 0 0 3px rgba(220,38,38,0.12); }

        .card-foot { margin-top: 24px; text-align: center; font-size: 0.78rem; color: #94a3b8; }
        .card-foot .sep { margin: 0 6px; opacity: 0.6; }

        /* Reset-help note (honest: passwords are reset by an admin) */
        .help-note {
            display: none; margin-top: 14px;
            background: #f8fafc; border: 1px solid var(--line); border-radius: 10px;
            padding: 12px 14px; font-size: 0.83rem; color: #475569; line-height: 1.5;
        }
        .help-note.show { display: block; }

        /* ---- Responsive ---- */
        @media (max-width: 900px) {
            .auth-shell { flex-direction: column; }
            .auth-brand {
                flex: 0 0 auto; padding: 22px 28px; min-height: auto;
                flex-direction: row; align-items: center; justify-content: center; gap: 16px;
            }
            .brand-headline, .brand-sub, .brand-trust, .brand-foot { display: none; }
            .auth-form-wrap { flex: 1 1 auto; padding: 40px 18px 56px; align-items: flex-start; }
        }
        @media (max-width: 420px) {
            .auth-card { padding: 30px 22px; border-radius: 12px; }
            .auth-card h1 { font-size: 1.35rem; }
            .auth-brand { padding: 24px 20px; }
        }
        @media (prefers-reduced-motion: reduce) {
            .btn-signin, .auth-input, .pw-toggle { transition: none; }
            .btn-signin .spinner { animation: none; }
        }
    </style>
</head>
<body>
    <main class="auth-shell">
        <!-- Brand / trust panel -->
        <section class="auth-brand" aria-hidden="true">
            <div class="brand-logo">
                <span class="mark">🧪</span>
                <span>Pathology Reagent Tracker</span>
            </div>
            <div>
                <h2 class="brand-headline">Reagent &amp; inventory control, done right.</h2>
                <p class="brand-sub">Track stock, batches, and expiry across your laboratory — accurately, and in real time.</p>
                <div class="brand-trust" style="margin-top:28px;">
                    <div class="trust-item"><span class="ic">🔒</span><span>Secure, account-based access</span></div>
                    <div class="trust-item"><span class="ic">📊</span><span>Batch-level tracking &amp; audit trail</span></div>
                    <div class="trust-item"><span class="ic">⏱️</span><span>Automatic expiry &amp; low-stock alerts</span></div>
                </div>
            </div>
            <div class="brand-foot">&copy; {{ current_year }} Rajeev Kumar. All Rights Reserved.</div>
        </section>

        <!-- Form panel -->
        <section class="auth-form-wrap">
            <div class="auth-card">
                <h1>Sign in</h1>
                <p class="lede">Welcome back. Please enter your credentials to continue.</p>

                {% if error %}
                <div class="auth-error" role="alert">
                    <span class="ic">⚠️</span>
                    <span>{{ error }}</span>
                </div>
                {% endif %}

                <form method="POST" id="loginForm" novalidate>
                    <div class="field">
                        <label for="username">Username</label>
                        <div class="input-wrap">
                            <span class="lead-ic" aria-hidden="true">👤</span>
                            <input type="text" id="username" name="username" class="auth-input {% if error %}is-invalid{% endif %}"
                                   placeholder="Enter your username" autocomplete="username"
                                   required autofocus aria-required="true">
                        </div>
                    </div>

                    <div class="field">
                        <label for="password">Password</label>
                        <div class="input-wrap">
                            <span class="lead-ic" aria-hidden="true">🔑</span>
                            <input type="password" id="password" name="password" class="auth-input {% if error %}is-invalid{% endif %}"
                                   placeholder="Enter your password" autocomplete="current-password"
                                   required aria-required="true">
                            <button type="button" class="pw-toggle" id="pwToggle"
                                    aria-label="Show password" aria-pressed="false" title="Show password">👁️</button>
                        </div>
                    </div>

                    <div class="row-between">
                        <label class="remember">
                            <input type="checkbox" name="remember" id="remember">
                            <span>Remember me</span>
                        </label>
                        <button type="button" class="link-subtle" id="forgotBtn"
                                aria-expanded="false" aria-controls="forgotNote">Forgot password?</button>
                    </div>

                    <button type="submit" class="btn-signin" id="signinBtn">
                        <span class="spinner" aria-hidden="true"></span>
                        <span class="label">Sign in</span>
                    </button>

                    <div class="help-note" id="forgotNote" role="region" aria-label="Password reset help">
                        For security, passwords are reset by an administrator. Please contact your lab administrator to have your password reset.
                    </div>
                </form>

                <div class="card-foot">
                    Secure access <span class="sep">·</span> Authorized personnel only
                </div>
                <div class="card-foot">
                    No account yet? <a href="{{ url_for('signup') }}" class="link-subtle">Create one</a>
                </div>
            </div>
        </section>
    </main>

    <script>
        // Show / hide password
        (function () {
            var pw = document.getElementById('password');
            var toggle = document.getElementById('pwToggle');
            if (toggle && pw) {
                toggle.addEventListener('click', function () {
                    var showing = pw.type === 'text';
                    pw.type = showing ? 'password' : 'text';
                    toggle.textContent = showing ? '👁️' : '🙈';
                    toggle.setAttribute('aria-pressed', showing ? 'false' : 'true');
                    toggle.setAttribute('aria-label', showing ? 'Show password' : 'Hide password');
                    toggle.setAttribute('title', showing ? 'Show password' : 'Hide password');
                    pw.focus();
                });
            }

            // Forgot-password note (honest: admin resets passwords)
            var forgotBtn = document.getElementById('forgotBtn');
            var note = document.getElementById('forgotNote');
            if (forgotBtn && note) {
                forgotBtn.addEventListener('click', function () {
                    var open = note.classList.toggle('show');
                    forgotBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
                });
            }

            // Submit: show loading state (form still posts normally)
            var form = document.getElementById('loginForm');
            var btn = document.getElementById('signinBtn');
            if (form && btn) {
                form.addEventListener('submit', function () {
                    if (form.checkValidity()) {
                        btn.classList.add('loading');
                        btn.disabled = true;
                        // Re-enable shortly in case of client-side validation quirks / back nav
                        setTimeout(function () { btn.disabled = false; btn.classList.remove('loading'); }, 6000);
                    }
                });
            }
        })();
    </script>
</body>
</html>
"""

USERS_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Manage Users - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body>
<div class="container py-4" style="max-width: 700px;">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Tracker</a>
    <h4 class="mb-3">Manage User Accounts</h4>
    {% if error %}<div class="alert alert-danger py-2">{{ error }}</div>{% endif %}
    {% if success %}<div class="alert alert-success py-2">{{ success }}</div>{% endif %}

    <div class="card mb-4">
        <div class="card-body">
            <table class="table table-sm align-middle mb-0">
                <thead><tr><th>Username</th><th>Admin?</th><th></th></tr></thead>
                <tbody>
                {% for u in users %}
                    <tr>
                        <td>{{ u['Username'] }}</td>
                        <td>{{ 'Yes' if u['Is Admin'] else 'No' }}</td>
                        <td class="text-end">
                            {% if u['Username'] != session.get('username') %}
                            <button type="button" class="btn btn-sm btn-outline-secondary me-1" data-username="{{ u['Username'] }}"
                                    onclick="var p=prompt('New password for ' + this.dataset.username + ' (min 4 characters):'); if(p && p.length>=4){ document.getElementById('resetPw_{{ loop.index }}').value=p; document.getElementById('resetForm_{{ loop.index }}').submit(); } else if(p!==null){ alert('Password must be at least 4 characters.'); }">Reset Password</button>
                            <form method="POST" action="/manage_users/reset_password" id="resetForm_{{ loop.index }}" class="d-none">
                                <input type="hidden" name="username" value="{{ u['Username'] }}">
                                <input type="hidden" name="new_password" id="resetPw_{{ loop.index }}">
                            </form>
                            <form method="POST" action="/manage_users/delete" class="d-inline" data-username="{{ u['Username'] }}"
                                  onsubmit="return confirm('Remove account ' + this.dataset.username + '? They will no longer be able to log in.');">
                                <input type="hidden" name="username" value="{{ u['Username'] }}">
                                <button type="submit" class="btn btn-sm btn-outline-danger">Remove</button>
                            </form>
                            {% else %}
                            <span class="text-muted small">(you)</span>
                            {% endif %}
                        </td>
                    </tr>
                {% endfor %}
                </tbody>
            </table>
        </div>
    </div>

    <div class="card">
        <div class="card-body">
            <h6 class="mb-3">Add New Account</h6>
            <form method="POST" action="/manage_users/add">
                <div class="row g-2">
                    <div class="col-md-4">
                        <input type="text" name="new_username" class="form-control" placeholder="Username" required>
                    </div>
                    <div class="col-md-4">
                        <input type="password" name="new_password" class="form-control" placeholder="Password" required minlength="4">
                    </div>
                    <div class="col-md-2 d-flex align-items-center">
                        <div class="form-check">
                            <input class="form-check-input" type="checkbox" name="is_admin" id="isAdminCheck">
                            <label class="form-check-label small" for="isAdminCheck">Admin</label>
                        </div>
                    </div>
                    <div class="col-md-2">
                        <button type="submit" class="btn btn-success w-100">Add</button>
                    </div>
                </div>
            </form>
        </div>
    </div>
</div>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

@app.before_request
def require_login():
    if request.endpoint in ("login", "signup", "static"):
        return None
    ensure_default_admin()
    if not session.get("logged_in"):
        return redirect(url_for('login'))
    maybe_take_db_snapshot()
    return None

@app.route('/login', methods=['GET', 'POST'])
def login():
    ensure_default_admin()
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        remember = request.form.get('remember') == 'on'
        user = find_user(username)
        if user and check_password_hash(user.get("Password Hash", ""), password):
            session['logged_in'] = True
            session['username'] = user.get("Username")
            session['is_admin'] = bool(user.get("Is Admin"))
            # "Remember me" checked -> session persists for
            # PERMANENT_SESSION_LIFETIME (30 days) instead of ending
            # when the browser closes.
            session.permanent = remember
            return redirect(url_for('index'))
        return render_template_string(LOGIN_TEMPLATE, error="Incorrect username or password.", current_year=datetime.now().year)
    return render_template_string(LOGIN_TEMPLATE, error=None, current_year=datetime.now().year)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

SIGNUP_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Sign up · Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body class="d-flex align-items-center justify-content-center" style="min-height: 100vh;">
    <div class="card shadow-sm" style="width: 400px;">
        <div class="card-body p-4">
            <div class="text-center mb-3">
                <span style="font-size: 32px;">🧪</span>
                <h5 class="card-title mt-2 mb-0">Create an account</h5>
                <p class="text-muted small mb-0">Pathology Reagent Tracker</p>
            </div>
            {% if error %}<div class="alert alert-danger py-2">{{ error }}</div>{% endif %}
            <form method="POST">
                <div class="mb-3">
                    <label class="form-label">Username</label>
                    <input type="text" name="username" class="form-control" required autofocus autocomplete="username">
                </div>
                <div class="mb-3">
                    <label class="form-label">Password</label>
                    <input type="password" name="password" class="form-control" required minlength="4" autocomplete="new-password">
                    <div class="form-text">At least 4 characters.</div>
                </div>
                <div class="mb-3">
                    <label class="form-label">Confirm Password</label>
                    <input type="password" name="confirm_password" class="form-control" required minlength="4" autocomplete="new-password">
                </div>
                <div class="mb-3 form-check">
                    <input type="checkbox" name="is_admin" id="isAdminCheck" class="form-check-input">
                    <label for="isAdminCheck" class="form-check-label">Register as admin</label>
                </div>
                <button type="submit" class="btn btn-primary w-100">Create account</button>
            </form>
            <div class="text-center mt-3 small">
                Already have an account? <a href="{{ url_for('login') }}">Sign in</a>
            </div>
        </div>
    </div>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

@app.route('/signup', methods=['GET', 'POST'])
@serialized_write
def signup():
    ensure_default_admin()
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        confirm_password = request.form.get('confirm_password', '')
        is_admin = request.form.get('is_admin') == 'on'

        if not username or len(password) < 4:
            return render_template_string(SIGNUP_TEMPLATE, error="Username required and password must be at least 4 characters.")
        if password != confirm_password:
            return render_template_string(SIGNUP_TEMPLATE, error="Password and confirmation don't match.")
        if find_user(username):
            return render_template_string(SIGNUP_TEMPLATE, error=f"An account named '{username}' already exists.")

        users = load_users()
        users.append({
            "Username": username,
            "Password Hash": generate_password_hash(password),
            "Is Admin": is_admin,
        })
        save_users(users)
        log_audit("Add User Account (Self Sign-up)", username, f"Admin: {is_admin}")

        session['logged_in'] = True
        session['username'] = username
        session['is_admin'] = is_admin
        return redirect(url_for('index'))

    return render_template_string(SIGNUP_TEMPLATE, error=None)

@app.route('/manage_users')
def manage_users():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage users."))
    return render_template_string(USERS_TEMPLATE, users=load_users(), error=request.args.get('error'), success=request.args.get('success'))

@app.route('/manage_users/add', methods=['POST'])
@serialized_write
def manage_users_add():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage users."))
    new_username = request.form.get('new_username', '').strip()
    new_password = request.form.get('new_password', '')
    is_admin = request.form.get('is_admin') == 'on'

    if not new_username or len(new_password) < 4:
        return redirect(url_for('manage_users', error="Username required and password must be at least 4 characters."))
    if find_user(new_username):
        return redirect(url_for('manage_users', error=f"An account named '{new_username}' already exists."))

    users = load_users()
    users.append({
        "Username": new_username,
        "Password Hash": generate_password_hash(new_password),
        "Is Admin": is_admin,
    })
    save_users(users)
    log_audit("Add User Account", new_username, f"Admin: {is_admin}")
    return redirect(url_for('manage_users', success=f"Account '{new_username}' created."))

@app.route('/manage_users/delete', methods=['POST'])
@serialized_write
def manage_users_delete():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage users."))
    username = request.form.get('username', '').strip()
    if username == session.get('username'):
        return redirect(url_for('manage_users', error="You can't remove your own account while logged in."))

    users = load_users()
    remaining_admins = [u for u in users if u.get("Is Admin") and u.get("Username") != username]
    target = find_user(username)
    if target and target.get("Is Admin") and not remaining_admins:
        return redirect(url_for('manage_users', error="Can't remove the last remaining admin account."))

    new_users = [u for u in users if u.get("Username") != username]
    if len(new_users) != len(users):
        save_users(new_users)
        log_audit("Remove User Account", username)
        return redirect(url_for('manage_users', success=f"Account '{username}' removed."))
    return redirect(url_for('manage_users', error="Account not found."))

CHANGE_PASSWORD_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Change Password - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body class="d-flex align-items-center justify-content-center" style="height: 100vh;">
    <div class="card shadow-sm" style="width: 380px;">
        <div class="card-body p-4">
            <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Tracker</a>
            <h5 class="card-title mb-3">Change Password</h5>
            {% if error %}<div class="alert alert-danger py-2">{{ error }}</div>{% endif %}
            {% if success %}<div class="alert alert-success py-2">{{ success }}</div>{% endif %}
            <form method="POST">
                <div class="mb-3">
                    <label class="form-label">Current Password</label>
                    <input type="password" name="current_password" class="form-control" required autofocus>
                </div>
                <div class="mb-3">
                    <label class="form-label">New Password</label>
                    <input type="password" name="new_password" class="form-control" required minlength="4">
                </div>
                <div class="mb-3">
                    <label class="form-label">Confirm New Password</label>
                    <input type="password" name="confirm_password" class="form-control" required minlength="4">
                </div>
                <button type="submit" class="btn btn-primary w-100">Update Password</button>
            </form>
        </div>
    </div>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

@app.route('/change_password', methods=['GET', 'POST'])
def change_password():
    if request.method == 'POST':
        current_password = request.form.get('current_password', '')
        new_password = request.form.get('new_password', '')
        confirm_password = request.form.get('confirm_password', '')

        user = find_user(session.get('username', ''))
        if not user or not check_password_hash(user.get("Password Hash", ""), current_password):
            return render_template_string(CHANGE_PASSWORD_TEMPLATE, error="Current password is incorrect.", success=None)
        if len(new_password) < 4:
            return render_template_string(CHANGE_PASSWORD_TEMPLATE, error="New password must be at least 4 characters.", success=None)
        if new_password != confirm_password:
            return render_template_string(CHANGE_PASSWORD_TEMPLATE, error="New password and confirmation don't match.", success=None)

        users = load_users()
        for u in users:
            if u.get("Username") == user.get("Username"):
                u["Password Hash"] = generate_password_hash(new_password)
                break
        save_users(users)
        log_audit("Change Own Password", user.get("Username"))
        return render_template_string(CHANGE_PASSWORD_TEMPLATE, error=None, success="Password updated successfully.")

    return render_template_string(CHANGE_PASSWORD_TEMPLATE, error=None, success=None)

@app.route('/manage_users/reset_password', methods=['POST'])
@serialized_write
def manage_users_reset_password():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage users."))
    username = request.form.get('username', '').strip()
    new_password = request.form.get('new_password', '')
    if len(new_password) < 4:
        return redirect(url_for('manage_users', error="New password must be at least 4 characters."))

    users = load_users()
    found = False
    for u in users:
        if u.get("Username") == username:
            u["Password Hash"] = generate_password_hash(new_password)
            found = True
            break
    if not found:
        return redirect(url_for('manage_users', error="Account not found."))

    save_users(users)
    log_audit("Reset User Password", username, f"Reset by admin: {session.get('username')}")
    return redirect(url_for('manage_users', success=f"Password for '{username}' has been reset."))

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Pathology Reagent & Register Tracker (LAN Edition)</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        /* ============================================================
           PROFESSIONAL POLISH LAYER (modern SaaS look)
           Purely visual — no functional selectors/IDs changed. Works
           in both light and dark themes via the .dark-mode overrides
           that already exist further down.
           ============================================================ */
        :root {
            --app-bg: #eef1f6;
            --app-surface: #ffffff;
            --app-border: #e3e8ef;
            --app-text: #1f2937;
            --app-muted: #6b7280;
            --app-primary: #2563eb;
            --app-primary-hover: #1d4ed8;
            --app-accent: #0ea5e9;
            --app-radius: 12px;
            --app-radius-sm: 8px;
            --app-shadow: 0 1px 3px rgba(16,24,40,0.06), 0 1px 2px rgba(16,24,40,0.04);
            --app-shadow-md: 0 4px 12px rgba(16,24,40,0.08);
        }
        body { background-color: var(--app-bg); color: var(--app-text); font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; }

        /* Cards / surfaces: soft rounded with subtle shadow */
        .table-container, .card, .dashboard-card {
            border-radius: var(--app-radius) !important;
            box-shadow: var(--app-shadow) !important;
            border: 1px solid var(--app-border) !important;
        }
        .table-container { background: var(--app-surface); padding: 16px; }

        /* Buttons: softer corners, gentle lift on hover */
        .btn { border-radius: var(--app-radius-sm) !important; font-weight: 500; transition: all 0.15s ease; }
        .btn-sm { border-radius: 7px !important; }
        .btn:hover { transform: translateY(-1px); box-shadow: var(--app-shadow-md); }
        .btn:active { transform: translateY(0); }
        .btn-success { background-color: #16a34a; border-color: #16a34a; }
        .btn-success:hover { background-color: #15803d; border-color: #15803d; }
        .btn-primary { background-color: var(--app-primary); border-color: var(--app-primary); }
        .btn-primary:hover { background-color: var(--app-primary-hover); border-color: var(--app-primary-hover); }

        /* Dropdown menus: rounded, elevated, roomy items */
        .dropdown-menu { border-radius: var(--app-radius) !important; border: 1px solid var(--app-border); box-shadow: var(--app-shadow-md); padding: 6px; }
        .dropdown-item { border-radius: 7px; padding: 7px 12px; font-size: 0.9rem; }
        .dropdown-item:hover { background-color: #eff4ff; color: var(--app-primary); }
        .dropdown-header { font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.4px; }

        /* Inputs: rounded, clear focus ring */
        .form-control, .form-select { border-radius: var(--app-radius-sm); border-color: var(--app-border); }
        .form-control:focus, .form-select:focus { border-color: var(--app-primary); box-shadow: 0 0 0 3px rgba(37,99,235,0.12); }
        .input-group > .form-control { border-top-left-radius: var(--app-radius-sm); border-bottom-left-radius: var(--app-radius-sm); }

        /* Dashboard stat cards: cleaner, tighter, with hover lift */
        .dashboard-card { background: var(--app-surface); transition: transform 0.15s ease, box-shadow 0.15s ease; }
        .dashboard-card:hover { transform: translateY(-2px); box-shadow: var(--app-shadow-md) !important; }

        /* Filter toolbar as a clean panel */
        .filter-panel { background: var(--app-surface); border: 1px solid var(--app-border); border-radius: var(--app-radius); box-shadow: var(--app-shadow); }

        /* Header title */
        .app-title { color: var(--app-primary); font-weight: 700; letter-spacing: -0.3px; }
    </style>
    <style>
        body { background-color: #f8f9fa; }
        .table-container { background: white; padding: 20px; border-radius: 8px; box-shadow: 0 4px 6px rgba(0,0,0,0.05); }

        /* ---- Modern data table ---- */
        #reagentTable { border-collapse: separate; border-spacing: 0; }
        th {
            background-color: #3b4a5e !important; color: #f1f5f9 !important; text-align: center;
            font-size: 0.82rem; font-weight: 600; letter-spacing: 0.2px;
            border-color: #4a5a70; position: sticky; top: 0; z-index: 2;
            padding: 10px 8px !important; text-transform: none;
        }
        th.week-header { background-color: #2d3a4c !important; letter-spacing: 1px; }
        th.sortable-col { cursor: pointer; user-select: none; transition: background-color 0.12s ease; }
        th.sortable-col:hover { background-color: #4a5c73 !important; }
        .sort-indicator { font-size: 0.7em; opacity: 0.7; margin-left: 2px; }
        td {
            text-align: center; vertical-align: middle !important; font-size: 0.86rem;
            padding: 8px 8px; border-color: #eef1f5; color: #2b3546;
        }
        td.item-name { text-align: left !important; font-weight: 600; color: #1f2937; }
        td.col-dept, td.col-type { text-align: left !important; }

        /* Zebra striping + subtle row dividers for scannability */
        #reagentTable tbody tr:nth-child(even) td { background-color: #f7f9fc; }
        #reagentTable tbody tr:nth-child(odd) td { background-color: #ffffff; }
        #reagentTable tbody tr { border-bottom: 1px solid #eef1f5; }
        #reagentTable tbody tr:hover td { background-color: #eaf2fe !important; }

        /* Alert rows: subtle left-border stripe + soft tint (not a heavy
           full-row fill). The stripe sits on the first cell so it reads as
           a clean accent bar down the left of the row. */
        .low-stock-alert td { background-color: #fdf0f1 !important; }
        .low-stock-alert td:first-child { box-shadow: inset 4px 0 0 0 #e05260; }
        .expiring-soon-alert td { background-color: #fdf8ec !important; }
        .expiring-soon-alert td:first-child { box-shadow: inset 4px 0 0 0 #e0a52e; }
        /* Expired rows: a slightly stronger red stripe than low-stock. */
        #reagentTable tr.table-danger td { background-color: #fbe9ea !important; color: #7a1f28; }
        #reagentTable tr.table-danger td:first-child { box-shadow: inset 4px 0 0 0 #c9303f; }
        /* If a row is both low-stock and expiring, low-stock (red) wins the tint,
           handled by source order — expiring rule above, low-stock can override. */

        .just-saved-flash td { animation: savedFlash 2.5s ease-out; }
        @keyframes savedFlash {
            0% { background-color: #b6f2c1 !important; }
            100% { background-color: transparent; }
        }
        #reagentTableWrapper { max-height: 72vh; overflow-y: auto; border-radius: 8px; }

        /* Compact mode: shrinks fonts/padding so more fits on a small
           (e.g. 14") screen without scrolling as much. Toggled by the
           "Compact View" switch and remembered per browser. */
        body.compact-mode .table-container { padding: 10px; }
        body.compact-mode th, body.compact-mode td { font-size: 0.68rem; padding: 3px 4px !important; }
        body.compact-mode .btn { font-size: 0.72rem; padding: 2px 6px; }
        body.compact-mode h3 { font-size: 1.15rem; }
        body.compact-mode .row.mb-3 { margin-bottom: 0.4rem !important; }
        body.compact-mode #reagentTableWrapper { max-height: 78vh; }

        /* Dark Mode */
        body.dark-mode { background-color: #16181d; color: #e0e0e0; }
        /* Professional dark-theme token overrides for the polish layer */
        body.dark-mode {
            --app-bg: #0f1419;
            --app-surface: #1a1f27;
            --app-border: #2a313c;
            --app-text: #e5e9f0;
            --app-muted: #9aa4b2;
            --app-primary: #3b82f6;
            --app-primary-hover: #60a5fa;
            --app-shadow: 0 1px 3px rgba(0,0,0,0.4);
            --app-shadow-md: 0 4px 14px rgba(0,0,0,0.5);
        }
        body.dark-mode .table-container, body.dark-mode .filter-panel,
        body.dark-mode .dashboard-card { border-color: #2a313c !important; }
        body.dark-mode .dropdown-item:hover { background-color: #1e2b3f; color: #60a5fa; }
        body.dark-mode .app-title { color: #60a5fa; }
        body.dark-mode .card, body.dark-mode .table-container,
        body.dark-mode .bg-white, body.dark-mode .row.mb-3.g-2.bg-white,
        body.dark-mode .bg-light,
        body.dark-mode .modal-content { background-color: #23262e !important; color: #e0e0e0; }
        body.dark-mode .bg-light.text-dark { color: #e0e0e0 !important; }
        body.dark-mode .table { color: #e0e0e0; }
        /* Normal (non-alert) rows: zebra striping in dark mode. */
        body.dark-mode #reagentTable tbody tr:nth-child(even) td { background-color: #1f242c !important; color: #e0e0e0; }
        body.dark-mode #reagentTable tbody tr:nth-child(odd) td { background-color: #23262e !important; color: #e0e0e0; }
        /* Alert rows: soft dark tint + colored left stripe, matching the
           light-theme treatment (subtle, not a heavy full-row fill). */
        body.dark-mode #reagentTable tr.low-stock-alert td { background-color: #2e2224 !important; color: #f0d5d8; }
        body.dark-mode #reagentTable tr.low-stock-alert td:first-child { box-shadow: inset 4px 0 0 0 #e05260; }
        body.dark-mode #reagentTable tr.expiring-soon-alert td { background-color: #2c2820 !important; color: #efe6cf; }
        body.dark-mode #reagentTable tr.expiring-soon-alert td:first-child { box-shadow: inset 4px 0 0 0 #e0a52e; }
        body.dark-mode #reagentTable tr.table-danger td { background-color: #2e2224 !important; color: #f0d5d8; }
        body.dark-mode #reagentTable tbody tr:hover td { background-color: #2b3444 !important; }
        body.dark-mode .form-control, body.dark-mode .form-select {
            background-color: #2b2f38; color: #e0e0e0; border-color: #444;
        }
        body.dark-mode .form-control::placeholder { color: #888; }
        body.dark-mode .text-muted { color: #9aa0aa !important; }
        body.dark-mode .card.text-center { background-color: #23262e !important; }
        body.dark-mode a { color: #20c997; }
        body.dark-mode a:hover { color: #3ddba8; }
        body.dark-mode .form-control:focus, body.dark-mode .form-select:focus {
            border-color: #20c997; box-shadow: 0 0 0 0.2rem rgba(32,201,151,0.25);
        }
        body.dark-mode th.sortable-col:hover { background-color: #1e4038 !important; }
        body.dark-mode .dropdown-menu { background-color: #23262e; }
        body.dark-mode .dropdown-item { color: #e0e0e0; }
        body.dark-mode .dropdown-item:hover { background-color: #1e4038; color: #20c997; }
        body.dark-mode tr.dept-group-header td { background-color: #2b2f38 !important; color: #e0e0e0; }
    </style>
</head>
<body>
<div class="container-fluid py-2" id="mainAppContent">
    {% if request.args.get('error') %}
    <div class="alert alert-danger alert-dismissible fade show" role="alert">
        {{ request.args.get('error') }}
        <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
    </div>
    {% endif %}
    <div id="toastContainer" style="position: fixed; top: 75px; right: 20px; z-index: 1200; max-width: 350px;"></div>
    <div class="row mb-2 align-items-center g-2">
        <div class="col-md-4">
            <div class="d-flex align-items-center gap-2">
                <div>
                    <h3 class="app-title mb-0" style="line-height: 1.1;">Pathology Reagent Tracker</h3>
                    <small class="text-muted" style="font-size: 0.72rem;">Developed by Rajeev kumar</small>
                </div>
            </div>
            <div class="d-flex align-items-center gap-2 mt-2 flex-wrap">
                <!-- Account dropdown -->
                <div class="dropdown">
                    <button class="btn btn-sm btn-outline-secondary dropdown-toggle" type="button" data-bs-toggle="dropdown">
                        👤 {{ session.get('username', '') }}
                    </button>
                    <ul class="dropdown-menu">
                        <li><span class="dropdown-item-text small text-muted">Signed in as <b>{{ session.get('username', '') }}</b></span></li>
                        <li><hr class="dropdown-divider"></li>
                        <li><a class="dropdown-item" href="/change_password">🔑 Change Password</a></li>
                        <li><a class="dropdown-item text-danger" href="/logout">🚪 Log out</a></li>
                    </ul>
                </div>
                <!-- Navigation menu dropdown -->
                <div class="dropdown">
                    <button class="btn btn-sm btn-outline-secondary dropdown-toggle" type="button" data-bs-toggle="dropdown">
                        ☰ Menu
                    </button>
                    <ul class="dropdown-menu">
                        <li><a class="dropdown-item" href="/consumption_log">📋 Consumption Log</a></li>
                        <li><a class="dropdown-item" href="/consumption_trend">📈 Trend Chart</a></li>
                        {% if session.get('is_admin') %}
                        <li><hr class="dropdown-divider"></li>
                        <li><a class="dropdown-item" href="/manage_users">👥 Manage Users</a></li>
                        <li><a class="dropdown-item" href="/manage_inventory">📦 Manage Inventory</a></li>
                        {% endif %}
                    </ul>
                </div>
                <!-- Manage / setup dropdown (rare actions like defining a new reagent type) -->
                <div class="dropdown">
                    <button class="btn btn-sm btn-outline-success dropdown-toggle" type="button" data-bs-toggle="dropdown">
                        ⚙️ Manage
                    </button>
                    <ul class="dropdown-menu">
                        <li><span class="dropdown-item-text small text-muted">Catalogue setup</span></li>
                        <li><a class="dropdown-item" href="#" data-bs-toggle="modal" data-bs-target="#addItemModal">➕ Create New Reagent / Item Type</a></li>
                        <li><span class="dropdown-item-text text-muted" style="font-size: 0.72rem; white-space: normal; max-width: 240px;">Use this only to add a brand-new reagent to the catalogue. To log incoming stock against an indent/challan, use <b>📦 Stock → Received Stock Ledger</b>.</span></li>
                    </ul>
                </div>
            </div>
        </div>
        <div class="col-md-3">
            <div class="input-group">
                <input type="text" id="searchInput" class="form-control" placeholder="Search items, register, ledger... (press / to focus)" onkeyup="applyFilters()">
                <button type="button" class="btn btn-outline-info" data-bs-toggle="modal" data-bs-target="#quickTipsModal" title="Quick Tips / Help">ℹ️</button>
                <button type="button" class="btn btn-outline-secondary" id="darkModeIconBtn" onclick="toggleDarkMode()" title="Toggle Dark / Light Mode">🌙</button>
            </div>
            <div class="d-flex align-items-center gap-3 mt-1 flex-wrap">
                <div class="form-check form-switch mb-0">
                    <input class="form-check-input" type="checkbox" id="compactModeToggle" onchange="toggleCompactMode()" checked>
                    <label class="form-check-label small text-muted" for="compactModeToggle">Compact</label>
                </div>
                <div class="form-check form-switch mb-0">
                    <input class="form-check-input" type="checkbox" id="groupByDeptToggle" onchange="toggleGrouping()">
                    <label class="form-check-label small text-muted" for="groupByDeptToggle">Group by Dept.</label>
                </div>
                <div class="dropdown">
                    <button class="btn btn-sm btn-outline-secondary dropdown-toggle py-0" type="button" id="recentItemsBtn" data-bs-toggle="dropdown">🕒 Recently Edited</button>
                    <ul class="dropdown-menu" id="recentItemsList" style="max-height: 250px; overflow-y: auto;">
                        <li><span class="dropdown-item-text text-muted small">No recent items yet</span></li>
                    </ul>
                </div>
            </div>
        </div>
        <div class="col-md-5 text-end">
            <div class="d-flex justify-content-end align-items-center gap-2 flex-wrap">

                <!-- Stock dropdown -->
                <div class="dropdown">
                    <button class="btn btn-outline-primary btn-sm dropdown-toggle" type="button" data-bs-toggle="dropdown">📦 Stock</button>
                    <ul class="dropdown-menu dropdown-menu-end p-2" style="width: 300px;">
                        <li><h6 class="dropdown-header px-0 text-primary fw-bold">Manage Stock</h6></li>
                        <li><a class="dropdown-item rounded" href="#" data-bs-toggle="modal" data-bs-target="#receivedStockLedgerModal" onclick="loadReceiptsLedger()">📥 Received Stock &amp; Expiry Ledger</a></li>
                        <li><hr class="dropdown-divider"></li>
                        <li><h6 class="dropdown-header px-0 text-primary fw-bold">Stock Reports</h6></li>
                        <li><a class="dropdown-item rounded" href="#" data-bs-toggle="modal" data-bs-target="#receiptsReportModal">📦 Stock Received Report</a></li>
                        <li><a class="dropdown-item rounded" href="#" data-bs-toggle="modal" data-bs-target="#batchBreakdownReportModal">🧪 Batch-wise Stock Report</a></li>
                    </ul>
                </div>

                <!-- Reports dropdown -->
                <div class="dropdown">
                    <button class="btn btn-outline-primary btn-sm dropdown-toggle" type="button" data-bs-toggle="dropdown">📊 Reports</button>
                    <ul class="dropdown-menu dropdown-menu-end p-2" style="width: 300px;">
                        <li><h6 class="dropdown-header px-0 text-primary fw-bold">Consumption &amp; Alerts</h6></li>
                        <li><a class="dropdown-item rounded" href="#" data-bs-toggle="modal" data-bs-target="#consumptionReportModal">📄 Consumption PDF Report</a></li>
                        <li><a class="dropdown-item rounded" href="#" data-bs-toggle="modal" data-bs-target="#customReportModal">🔍 Custom Report</a></li>
                        <li><a class="dropdown-item rounded" href="/alerts/preview">🔔 Alerts Report</a></li>
                        <li><hr class="dropdown-divider"></li>
                        <li><h6 class="dropdown-header px-0 text-primary fw-bold">Data Backups (CSV)</h6></li>
                        <li><a class="dropdown-item rounded" href="/export/daily">Daily Data</a></li>
                        <li><a class="dropdown-item rounded" href="/export/weekly">Weekly Data</a></li>
                        <li><a class="dropdown-item rounded" href="/export/receipts">Received Stock</a></li>
                    </ul>
                </div>
            </div>
        </div>
    </div>

    <!-- Batch-wise Stock Report Modal -->
    <div class="modal fade" id="batchBreakdownReportModal" tabindex="-1">
        <div class="modal-dialog">
            <form action="/batch_breakdown/preview" method="POST" target="_blank" class="modal-content">
                <div class="modal-header bg-primary text-white">
                    <h5 class="modal-title">📦 Batch-wise Stock Report</h5>
                    <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <p class="text-muted small mb-3">Shows every item's Total Qty broken down by individual batch — Batch No., Expiry Date, and quantity remaining in each. Items with no batches show a single summary row.</p>
                    <div class="mb-2">
                        <label class="form-label fw-bold small">Department(s)</label>
                        <div class="border rounded p-2" style="max-height: 150px; overflow-y: auto;">
                            {% for dept in existing_departments %}
                            <div class="form-check">
                                <input class="form-check-input" type="checkbox" name="departments" value="{{ dept }}" id="batchRptDept_{{ loop.index }}">
                                <label class="form-check-label small" for="batchRptDept_{{ loop.index }}">{{ dept }}</label>
                            </div>
                            {% endfor %}
                        </div>
                        <div class="form-text">Leave all unchecked to include every department.</div>
                    </div>
                </div>
                <div class="modal-footer">
                    <button type="submit" class="btn btn-primary">🔍 View Results</button>
                </div>
            </form>
        </div>
    </div>

    <!-- Quick Tips Modal -->
    <div class="modal fade" id="quickTipsModal" tabindex="-1">
        <div class="modal-dialog modal-lg modal-dialog-scrollable">
            <div class="modal-content">
                <div class="modal-header bg-info text-white">
                    <h5 class="modal-title">ℹ️ Help &amp; User Guide</h5>
                    <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <p class="text-muted small mb-3">A complete guide to every part of this app. Click any section to expand it. New here? Start with <b>“Where things are”</b>.</p>
                    <div class="accordion" id="helpAccordion">

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button" type="button" data-bs-toggle="collapse" data-bs-target="#help0">🧭 Where things are (the menus)</button>
                            </h2>
                            <div id="help0" class="accordion-collapse collapse show" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <p class="mb-2 small">The controls along the top are grouped into menus so the screen stays uncluttered:</p>
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>👤 (your name)</b> — your account: Change Password, Log out.</li>
                                        <li class="mb-2"><b>☰ Menu</b> — the other pages: Consumption Log, Trend Chart, and (for admins) Manage Users and Manage Inventory.</li>
                                        <li class="mb-2"><b>⚙️ Manage</b> — one-time setup: <b>Create New Reagent / Item Type</b> (adds a brand-new reagent to the catalogue). <span class="text-danger">This is NOT for logging incoming stock.</span></li>
                                        <li class="mb-2"><b>📦 Stock</b> — everything about receiving stock: the Received Stock &amp; Expiry Ledger, plus the Stock Received and Batch-wise reports.</li>
                                        <li class="mb-2"><b>📊 Reports</b> — Consumption PDF, Custom Report, Alerts, and CSV data backups.</li>
                                        <li><b>🔍 search box</b>, <b>ℹ️ this help</b>, and <b>🌙 / ☀️ theme toggle</b> sit together in the middle. Below them: Compact view, Group by Dept., and Recently Edited.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help1">🔍 Finding items: Search, Sort, Filter &amp; Group</button>
                            </h2>
                            <div id="help1" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Search box</b> — type any part of an item name, ledger no., or register no. and the list filters instantly. Tip: press the <code>/</code> key anywhere to jump into the search box without clicking.</li>
                                        <li class="mb-2"><b>Sort any column</b> — click a column header (Department, Type, Item Name, Total Qty, Min Qty, Expiry Date, Weekly Total, Balance). A ▲/▼ arrow shows the direction; click the same header again to reverse it.</li>
                                        <li class="mb-2"><b>Filter by Department</b> — show only one department (e.g. BIOCHEMISTRY).</li>
                                        <li class="mb-2"><b>Filter by Type</b> — show only one type (e.g. REAGENTS, CONTROLS, CALIBRATORS).</li>
                                        <li class="mb-2"><b>Filter by Stock Status</b> — show only Low Stock items, or only items <b>Missing Batch No. or Expiry</b> (handy for cleaning up old records).</li>
                                        <li class="mb-2"><b>Filter by Expiry Date</b> — show items already expired, or expiring within 1 / 2 / 3 / 4 / 6 months.</li>
                                        <li class="mb-2"><b>Filter by Total Qty</b> — show Nil (0) stock, a preset range (1–3, 1–5, 1–10), or type your own Min/Max range.</li>
                                        <li class="mb-2">All filters <b>combine</b> — e.g. BIOCHEMISTRY + Low Stock + expiring soon, together. Click <b>Reset Filters</b> to clear them all at once.</li>
                                        <li class="mb-2"><b>Group by Dept.</b> (toggle) — organizes the list into collapsible department sections; click a section header to fold/unfold it.</li>
                                        <li class="mb-2"><b>Reading the row colours</b> — rows needing attention carry a coloured stripe down their left edge with a soft matching tint: a <span style="color:#c9303f;font-weight:600;">red</span> stripe = expired, a lighter <span style="color:#e05260;font-weight:600;">red</span> stripe = low stock (at or below its Min Qty), and an <span style="color:#c98a00;font-weight:600;">amber</span> stripe = expiring soon. Rows with no stripe are fine. Zebra shading (alternating light rows) is just for easier reading and doesn't signal anything.</li>
                                        <li><b>Compact</b> (toggle) — shrinks rows so more fits on a small screen. <b>Recently Edited</b> — jump back to an item you just worked on. Both your theme and these toggles are remembered next time.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help2">➕ Creating &amp; editing items</button>
                            </h2>
                            <div id="help2" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Create a new reagent/item</b> — <b>⚙️ Manage → Create New Reagent / Item Type</b>. Fill in Department, Type, Item Name, and Min Qty. Do this only once per reagent, when it first enters the catalogue.</li>
                                        <li class="mb-2"><b>Log incoming stock instead?</b> If the reagent already exists and you just received more, don't create a new item — use <b>📦 Stock → Received Stock Ledger</b> (see “Receiving stock”).</li>
                                        <li class="mb-2"><b>⚙️ gear icon</b> (on each row) — edit that item's basic details: Ledger No., Register No., Min Qty, Department, Type, or rename it. Renaming safely carries its stock and history along.</li>
                                        <li><b>To change Batch No. or Expiry</b>, use the <b>📦 icon</b> on the row instead of the gear — see “Batches &amp; expiry”. (Quantities and expiry are driven by real batch records, so that's the place they stick.)</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help3">📝 Logging consumption (daily use)</button>
                            </h2>
                            <div id="help3" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2">Click the blue <b>Consume</b> button on an item's row, pick the day, and enter how many were used.</li>
                                        <li class="mb-2">The number you enter is <b>added</b> to whatever is already logged for that day — it doesn't replace it. <span class="text-muted small">Example: log 5, then later log 3 → the day shows 8.</span></li>
                                        <li class="mb-2">Stock is drawn automatically from the batch expiring <b>soonest</b> (FEFO). If an item has several batches, you can pick a specific one with <b>“Draw From Batch”</b>.</li>
                                        <li class="mb-2">The <b>weekday columns</b> show this week's usage per day; <b>Weekly Total</b> sums them; <b>Balance</b> is stock left.</li>
                                        <li><b>Fix a mistake</b> — <b>☰ Menu → Consumption Log</b>, then edit or delete any past entry. The app automatically returns the old quantity to stock and re-applies the corrected amount.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help4">📥 Receiving stock (indent / challan)</button>
                            </h2>
                            <div id="help4" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2">Open <b>📦 Stock → Received Stock &amp; Expiry Ledger</b>.</li>
                                        <li class="mb-2"><b>+ Add Stock Receipt</b> — log one item: date, Indent or Challan, ref/challan no., batch no., quantity, and expiry date.</li>
                                        <li class="mb-2"><b>📥 Bulk Entry (Multiple Items)</b> — when one delivery brings several different items: enter the shared date and ref/challan no. once, then add a row per item. Nothing is saved unless every row is valid, so a typo can't half-save.</li>
                                        <li class="mb-2">After saving, a confirmation lists exactly what was recorded, with an <b>Edit</b> button right there for quick corrections.</li>
                                        <li class="mb-2">The ledger table below lists every past receipt. <b>Edit</b> or <b>Delete</b> any of them — the item's stock adjusts correctly, even if part of that batch was already consumed (you'll get a heads-up note if so).</li>
                                        <li>Each receipt creates its own <b>batch</b>, so quantities and expiry stay accurate per delivery.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help5">🧪 Batches &amp; expiry</button>
                            </h2>
                            <div id="help5" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2">Every stock receipt becomes a separate <b>batch</b> with its own quantity and expiry, even when the item already had stock from earlier deliveries.</li>
                                        <li class="mb-2">The row's <b>Batch No.</b> shows the lead batch (e.g. “91575901 (+1 more)”) and <b>Expiry Date</b> shows the soonest one. Rows that need attention are flagged with a coloured stripe down their left edge and a soft tint — see “Reading the row colours” under <b>Finding items</b> for what each colour means.</li>
                                        <li class="mb-2"><b>See every batch</b> — click the <b>📦 icon</b> on a row to open its Batch Breakdown: each batch's number, expiry, and quantity remaining.</li>
                                        <li class="mb-2"><b>Fix Batch No. / Expiry</b> — in that Batch Breakdown, click <b>Edit</b> on the batch row. This works even for older stock recorded before batch tracking, and it's the edit that reliably sticks.</li>
                                        <li><b>Find gaps fast</b> — <b>Filter by Stock Status → “Missing Batch No. or Expiry”</b> lists everything that still needs these filled in.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help6">📦 Stock reports</button>
                            </h2>
                            <div id="help6" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <p class="mb-2 small">Found under <b>📦 Stock</b>:</p>
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Stock Received Report</b> — what came in over a period. Search by a specific Indent/Challan No. (the dropdown updates to the ones in your chosen dates) and filter Indent vs. Challan.</li>
                                        <li class="mb-2"><b>Batch-wise Stock Report</b> — every item broken out by batch: batch no., expiry, and quantity remaining in each. Optionally limit to certain departments. Best when you need to see exactly what's in each lot.</li>
                                        <li><b>Full Inventory List</b> (from <b>Manage Inventory</b>) — the complete catalogue, now with one row per batch too, downloadable as PDF or Excel.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help7">📊 Consumption reports &amp; backups</button>
                            </h2>
                            <div id="help7" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <p class="mb-2 small">Found under <b>📊 Reports</b>:</p>
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Consumption PDF Report</b> — usage for Today / This Week / Previous Week / This Month / Previous Month / a Custom date range, optionally by department.</li>
                                        <li class="mb-2"><b>Custom Report</b> — tick any combination of filters (Low Stock, Expired, Expiring Soon, Qty less than X, consumption in a period). An item appears if it matches <b>any</b> ticked filter.</li>
                                        <li class="mb-2"><b>Alerts Report</b> — one click for everything needing attention right now: low stock, expired, expiring soon. (Also reachable from the “View Alerts Report” card up top.)</li>
                                        <li class="mb-2"><b>Data Backups (CSV)</b> — export Daily, Weekly, or Received-stock data for your own records or spreadsheets.</li>
                                        <li><b>Every on-screen report</b> can be downloaded as <b>PDF</b> or <b>Excel</b>, or <b>🖨️ Printed</b> cleanly (menus/buttons are hidden from the printout).</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help8">📈 Trend chart &amp; past weeks</button>
                            </h2>
                            <div id="help8" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Trend Chart</b> (<b>☰ Menu → Trend Chart</b>) — pick one or more items to compare, choose Bar or Line, and a range: Daily (last 30 days), Weekly (last 12 weeks), Monthly (last 12 months), or Custom. Values are printed on the chart, and you can Export as PDF.</li>
                                        <li class="mb-2"><b>View Past Weeks</b> — the “View Past Weeks” link in the weekday columns shows historical weekly totals from before the current week.</li>
                                        <li><b>Dashboard cards</b> at the top (Expired, Expiring This Week, Low Stock, Received Today, Total Items) give an at-a-glance summary and update automatically.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                        <div class="accordion-item">
                            <h2 class="accordion-header">
                                <button class="accordion-button collapsed" type="button" data-bs-toggle="collapse" data-bs-target="#help9">👤 Accounts, admin &amp; safety</button>
                            </h2>
                            <div id="help9" class="accordion-collapse collapse" data-bs-parent="#helpAccordion">
                                <div class="accordion-body">
                                    <ul class="mb-0 ps-3">
                                        <li class="mb-2"><b>Change Password</b> — <b>👤 (your name) → Change Password</b>, anytime.</li>
                                        <li class="mb-2"><b>Manage Users</b> <span class="text-muted">(admin only, ☰ Menu)</span> — create accounts for staff, reset a forgotten password, or remove an account.</li>
                                        <li class="mb-2"><b>Manage Inventory</b> <span class="text-muted">(admin only, ☰ Menu)</span> — mark an item “Not In Use” (hides it but keeps all its history) or permanently delete it. Both ask you to confirm and show exactly which items are affected first. Also has the Full Inventory List export.</li>
                                        <li class="mb-2"><b>Audit trail</b> — every add / edit / delete is recorded with who did it and when.</li>
                                        <li><b>Your data is safe</b> — it's stored separately and backed up automatically; several staff can use the app at once on the LAN without stepping on each other's entries.</li>
                                    </ul>
                                </div>
                            </div>
                        </div>

                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Dashboard Summary Strip -->
    <div class="row g-2 mb-2">
        <div class="col-6 col-md-2">
            <div class="dashboard-card text-center h-100">
                <div class="card-body py-1">
                    <div class="fs-5 fw-bold {{ 'text-danger' if expired_count > 0 else 'text-muted' }}">{{ expired_count }}</div>
                    <div class="small text-muted">🔴 Expired</div>
                </div>
            </div>
        </div>
        <div class="col-6 col-md-2">
            <div class="dashboard-card text-center h-100">
                <div class="card-body py-1">
                    <div class="fs-5 fw-bold {{ 'text-warning' if expiring_this_week_count > 0 else 'text-muted' }}">{{ expiring_this_week_count }}</div>
                    <div class="small text-muted">🟡 Expiring This Week</div>
                </div>
            </div>
        </div>
        <div class="col-6 col-md-2">
            <div class="dashboard-card text-center h-100">
                <div class="card-body py-1">
                    <div class="fs-5 fw-bold {{ 'text-danger' if low_stock_count > 0 else 'text-muted' }}">{{ low_stock_count }}</div>
                    <div class="small text-muted">📉 Low Stock</div>
                </div>
            </div>
        </div>
        <div class="col-6 col-md-2">
            <div class="dashboard-card text-center h-100">
                <div class="card-body py-1">
                    <div class="fs-5 fw-bold {{ 'text-success' if receipts_today_count > 0 else 'text-muted' }}">{{ receipts_today_count }}</div>
                    <div class="small text-muted">📦 Received Today</div>
                </div>
            </div>
        </div>
        <div class="col-6 col-md-2">
            <div class="dashboard-card text-center h-100">
                <div class="card-body py-1">
                    <div class="fs-5 fw-bold text-muted">{{ total_items_count }}</div>
                    <div class="small text-muted">📋 Total Items</div>
                </div>
            </div>
        </div>
        <div class="col-6 col-md-2 d-flex align-items-stretch">
            <a href="/alerts/preview" class="btn btn-outline-dark btn-sm w-100 d-flex align-items-center justify-content-center">📋 View Alerts Report</a>
        </div>
    </div>

    <!-- Filter Toolbar -->
    <div class="row mb-2 g-2 filter-panel p-2 align-items-center">
        <div class="col-md-2">
            <label class="form-label fw-bold small mb-1">Filter by Department</label>
            <select id="deptFilter" class="form-select form-select-sm" onchange="applyFilters()">
                <option value="">All Departments</option>
                {% for dept in existing_departments %}
                <option value="{{ dept|lower }}">{{ dept }}</option>
                {% endfor %}
            </select>
        </div>
        <div class="col-md-2">
            <label class="form-label fw-bold small mb-1">Filter by Type</label>
            <select id="typeFilter" class="form-select form-select-sm" onchange="applyFilters()">
                <option value="">All Types</option>
                {% for t in existing_types %}
                <option value="{{ t|lower }}">{{ t }}</option>
                {% endfor %}
            </select>
        </div>
        <div class="col-md-2">
            <label class="form-label fw-bold small mb-1">Filter by Stock Status</label>
            <select id="stockFilter" class="form-select form-select-sm" onchange="applyFilters()">
                <option value="">All Statuses</option>
                <option value="low">Low Stock Only</option>
                <option value="missing_batch_expiry">Missing Batch No. or Expiry</option>
            </select>
        </div>
        <div class="col-md-2">
            <label class="form-label fw-bold small mb-1">Filter by Expiry Date</label>
            <select id="expiryFilter" class="form-select form-select-sm" onchange="applyFilters()">
                <option value="">All Expiry Dates</option>
                <option value="expired">Expired</option>
                <option value="1m">Less than 1 Month</option>
                <option value="2m">Less than 2 Months</option>
                <option value="3m">Less than 3 Months</option>
                <option value="4m">Less than 4 Months</option>
                <option value="6m">Less than 6 Months</option>
            </select>
        </div>
        <div class="col-md-2">
            <label class="form-label fw-bold small mb-1">Filter by Total Qty</label>
            <select id="qtyFilter" class="form-select form-select-sm" onchange="toggleCustomQtyRange()">
                <option value="">All Quantities</option>
                <option value="nil">Nil (0)</option>
                <option value="1-3">1 to 3</option>
                <option value="1-5">1 to 5</option>
                <option value="1-10">1 to 10</option>
                <option value="custom">Custom Range...</option>
            </select>
            <div class="d-flex gap-1 mt-1" id="customQtyRangeInputs" style="display: none;">
                <input type="number" id="customQtyMin" class="form-control form-control-sm" placeholder="Min" min="0" step="any" onchange="applyFilters()">
                <input type="number" id="customQtyMax" class="form-control form-control-sm" placeholder="Max" min="0" step="any" onchange="applyFilters()">
            </div>
        </div>
        <div class="col-md-2 text-end mt-4">
            <button class="btn btn-outline-secondary btn-sm w-100" onclick="resetFilters()">Reset Filters</button>
        </div>
    </div>

    <div class="table-container">
        <div class="table-responsive" id="reagentTableWrapper">
            <table class="table table-bordered table-hover align-middle" id="reagentTable">
                <thead>
                    <tr>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="dept" data-sort-type="text" onclick="sortTable(this)">Department <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="type" data-sort-type="text" onclick="sortTable(this)">Type <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="name" data-sort-type="text" onclick="sortTable(this)">Item Name <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle">Ledger No.</th>
                        <th rowspan="2" class="align-middle">Batch No.</th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="totalqty" data-sort-type="number" onclick="sortTable(this)">Total Qty <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="minqty" data-sort-type="number" onclick="sortTable(this)">Min Qty <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="expiry" data-sort-type="text" onclick="sortTable(this)">Expiry Date <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle">Register No.</th>
                        <th colspan="6" class="week-header" id="tableWeekDurationTitle">
                            {{ week_duration_str }}
                            <a href="/week_view" class="text-white small ms-2" style="text-decoration: underline;" title="View a past week's totals">📅 View Past Weeks</a>
                        </th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="weeklytotal" data-sort-type="number" onclick="sortTable(this)">Weekly Total <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle sortable-col" data-sort-key="balance" data-sort-type="number" onclick="sortTable(this)">Balance <span class="sort-indicator"></span></th>
                        <th rowspan="2" class="align-middle">Batches</th>
                        <th rowspan="2" class="align-middle">Actions</th>
                    </tr>
                    <tr>
                        <th>Monday</th>
                        <th>Tuesday</th>
                        <th>Wednesday</th>
                        <th>Thursday</th>
                        <th>Friday</th>
                        <th>Saturday</th>
                    </tr>
                </thead>
                <tbody>
                    {% for item in data %}
                    {% set total = namespace(val=0) %}
                    {% set min_qty = item['Min Qty']|float if item['Min Qty'] != '' and item['Min Qty'] is not none else 0 %}
                    {% set current_balance = (item['Total Qty']|float) if item['Total Qty'] != '' and item['Total Qty'] is not none else 0 %}
                    {% set is_expired = item['Expiry Date'] != '' and item['Expiry Date'] < today_str %}
                    {% set is_expiring_soon = item['Expiry Date'] != '' and not is_expired and item['Expiry Date'] <= expiry_warn_str %}
                    {% set is_low_stock = current_balance <= min_qty and item['Total Qty'] != '' %}
                    {% set weekly_calc = namespace(val=0) %}
                    {% for wday in DAYS_LIST %}
                        {% if item[wday] and item[wday] != '' %}
                            {% set weekly_calc.val = weekly_calc.val + item[wday]|float %}
                        {% endif %}
                    {% endfor %}
                    
                    <tr class="{% if is_expired %}table-danger{% elif is_low_stock %}low-stock-alert{% elif is_expiring_soon %}expiring-soon-alert{% endif %}"
                        data-name="{{ item['Item Name']|lower }}"
                        data-dept="{{ item['Department']|lower }}"
                        data-type="{{ item['Type']|lower }}"
                        data-ledger="{{ item['Ledger No.']|lower }}"
                        data-register="{{ item['Register No.']|lower }}"
                        data-totalqty="{{ item['Total Qty'] if item['Total Qty'] != '' else '' }}"
                        data-expiry="{{ item['Expiry Date'] }}"
                        data-batch="{{ item['Batch No.'] }}"
                        data-minqty="{{ min_qty }}"
                        data-balance="{{ current_balance }}"
                        data-weeklytotal="{{ weekly_calc.val }}"
                        data-lowstock="{% if is_low_stock %}1{% else %}0{% endif %}"
                        data-expired="{% if is_expired %}1{% else %}0{% endif %}">
                        
                        <td class="col-dept">{{ item.Department }}</td>
                        <td class="col-type">{{ item.Type }}</td>
                        <td class="item-name col-name">
                            {{ item['Item Name'] }}
                            {% if is_expired %}
                                <span class="badge bg-danger ms-1" title="Item is expired!">EXPIRED</span>
                            {% elif is_low_stock %}
                                <span class="badge bg-danger ms-1" title="Stock is below or equal to Minimum Threshold!">LOW STOCK</span>
                            {% elif is_expiring_soon %}
                                <span class="badge bg-warning text-dark ms-1" title="Expires within 30 days">EXPIRING SOON</span>
                            {% endif %}
                            <button class="btn btn-sm btn-link p-0 float-end text-secondary" data-bs-toggle="modal" data-bs-target="#editItemModal" 
                                    data-dept="{{ item.Department }}" 
                                    data-type="{{ item.Type }}" 
                                    data-name="{{ item['Item Name'] }}"
                                    data-ledger="{{ item['Ledger No.'] }}"
                                    data-batch="{{ item['Batch No.'] }}"
                                    data-totalqty="{{ item['Total Qty'] }}"
                                    data-minqty="{{ item['Min Qty'] }}"
                                    data-expiry="{{ item['Expiry Date'] }}"
                                    data-register="{{ item['Register No.'] }}"
                                    title="Edit Item Details">⚙️</button>
                        </td>
                        <td>
                            <form action="/update_ledger" method="POST" class="d-inline">
                                <input type="hidden" name="item_name" value="{{ item['Item Name'] }}">
                                <input type="text" name="ledger_no" value="{{ item['Ledger No.'] }}" class="form-control form-control-sm d-inline-block" style="width: 75px;">
                                <button type="submit" class="btn btn-outline-secondary btn-sm py-0 px-1">✓</button>
                            </form>
                        </td>
                        <td>{{ item['Batch No.'] if item['Batch No.'] != '' else '-' }}</td>
                        <td>
                            <div class="d-flex align-items-center justify-content-center">
                                <span class="fw-bold me-1 col-totalqty">{{ item['Total Qty'] if item['Total Qty'] != '' else '0' }}</span>
                                <button type="button" class="btn btn-outline-primary btn-sm py-0 px-1" title="Add Received Stock" 
                                        data-item-name="{{ item['Item Name'] }}" onclick="openAddStockModal(this.dataset.itemName)">+</button>
                            </div>
                        </td>
                        <td class="fw-bold text-secondary">{{ item['Min Qty'] if item['Min Qty'] != '' else '-' }}</td>
                        <td class="expiry-cell">
                            <span class="badge {% if is_expired %}bg-danger text-white{% elif item['Expiry Date'] == '' %}bg-secondary{% else %}bg-light text-dark border{% endif %}">
                                {{ item['Expiry Date'] if item['Expiry Date'] != '' else 'N/A' }}
                            </span>
                        </td>
                        <td>
                            <form action="/update_register" method="POST" class="d-inline">
                                <input type="hidden" name="item_name" value="{{ item['Item Name'] }}">
                                <input type="text" name="register_no" value="{{ item['Register No.'] }}" class="form-control form-control-sm d-inline-block" style="width: 75px;">
                                <button type="submit" class="btn btn-outline-secondary btn-sm py-0 px-1">✓</button>
                            </form>
                        </td>
                        {% for day in ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'] %}
                            {% set val = item[day] %}
                            {% if val != '' and val is not none %}
                                {% set total.val = total.val + val|float %}
                            {% endif %}
                            <td>{{ val if val != '' else '-' }}</td>
                        {% endfor %}
                        <td class="fw-bold text-primary">{{ '%.0f' % total.val if total.val > 0 else '0' }}</td>
                        <td class="fw-bold text-success">
                            {% if item['Total Qty'] != '' and item['Total Qty'] is not none %}
                                {{ '%.0f' % (item['Total Qty']|float) }}
                            {% else %}
                                -
                            {% endif %}
                        </td>
                        <td class="text-center">
                            <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-1" title="View batch breakdown" data-item-name="{{ item['Item Name'] }}" onclick="showItemBatches(this.dataset.itemName)">📦</button>
                        </td>
                        <td>
                            <button class="btn btn-primary btn-sm py-0 px-2" data-bs-toggle="modal" data-bs-target="#consumeModal" 
                                    data-item="{{ item['Item Name'] }}"
                                    data-monday="{{ item['Monday'] if item['Monday'] != '' else 0 }}"
                                    data-tuesday="{{ item['Tuesday'] if item['Tuesday'] != '' else 0 }}"
                                    data-wednesday="{{ item['Wednesday'] if item['Wednesday'] != '' else 0 }}"
                                    data-thursday="{{ item['Thursday'] if item['Thursday'] != '' else 0 }}"
                                    data-friday="{{ item['Friday'] if item['Friday'] != '' else 0 }}"
                                    data-saturday="{{ item['Saturday'] if item['Saturday'] != '' else 0 }}">Consume</button>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
        </div>
    </div>
</div>

<!-- Consumption PDF Report Modal -->
<div class="modal fade" id="consumptionReportModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/consumption_report/preview" method="POST" target="_blank" class="modal-content">
            <div class="modal-header bg-danger text-white">
                <h5 class="modal-title">📄 Generate Consumption Report</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <div class="mb-3">
                    <label class="form-label fw-bold">Select Report Period</label>
                    <select name="report_period" id="reportPeriodSelect" class="form-select" onchange="toggleCustomDates(this)" required>
                        <option value="today">Today</option>
                        <option value="current_week">Current Calendar Week</option>
                        <option value="previous_week">Previous Calendar Week</option>
                        <option value="current_month">Current Calendar Month</option>
                        <option value="previous_month">Previous Calendar Month</option>
                        <option value="custom">Custom Date Range</option>
                    </select>
                </div>
                <div class="row" id="customDateRangeSection" style="display: none;">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Start Date</label>
                        <input type="date" name="start_date" id="reportStartDate" class="form-control">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">End Date</label>
                        <input type="date" name="end_date" id="reportEndDate" class="form-control">
                    </div>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Department(s)</label>
                    <div class="border rounded p-2" style="max-height: 150px; overflow-y: auto;">
                        {% for dept in existing_departments %}
                        <div class="form-check">
                            <input class="form-check-input" type="checkbox" name="departments" value="{{ dept }}" id="consRptDept_{{ loop.index }}">
                            <label class="form-check-label small" for="consRptDept_{{ loop.index }}">{{ dept }}</label>
                        </div>
                        {% endfor %}
                    </div>
                    <div class="form-text">Leave all unchecked to include every department.</div>
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-danger">🔍 View Results</button>
            </div>
        </form>
    </div>
</div>

<!-- Bulk Stock Receipt Entry Modal -->
<div class="modal fade" id="bulkReceiptModal" tabindex="-1">
    <div class="modal-dialog modal-xl">
        <form action="/add_stock_receipt_bulk" method="POST" class="modal-content">
            <div class="modal-header bg-dark text-white">
                <h5 class="modal-title">📥 Bulk Stock Receipt Entry</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <p class="text-muted small mb-3">For one delivery that brought in several different items at once — enter the shared details below, then add one row per item. Each item can have its own batch and expiry date.</p>
                <div class="row mb-3">
                    <div class="col-md-4">
                        <label class="form-label fw-bold">Date of Receipt</label>
                        <input type="date" name="receipt_date" id="bulkReceiptDate" class="form-control" required>
                    </div>
                    <div class="col-md-4">
                        <label class="form-label fw-bold d-block">Source Type</label>
                        <div class="btn-group" role="group">
                            <input type="radio" class="btn-check" name="entry_type" id="bulkTypeIndent" value="INDENT" checked>
                            <label class="btn btn-outline-primary btn-sm" for="bulkTypeIndent">INDENT</label>
                            <input type="radio" class="btn-check" name="entry_type" id="bulkTypeChallan" value="CHALLAN">
                            <label class="btn btn-outline-primary btn-sm" for="bulkTypeChallan">CHALLAN</label>
                        </div>
                    </div>
                    <div class="col-md-4">
                        <label class="form-label fw-bold">Ref / Challan No.</label>
                        <input type="text" name="ref_no" class="form-control" placeholder="e.g. IND-2026-01" required>
                    </div>
                </div>
                <hr>
                <div class="table-responsive">
                    <table class="table table-sm table-bordered align-middle" id="bulkReceiptTable">
                        <thead class="table-dark">
                            <tr>
                                <th style="min-width: 220px;">Item</th>
                                <th style="min-width: 130px;">Batch No.</th>
                                <th style="min-width: 100px;">Qty Received</th>
                                <th style="min-width: 150px;">Expiry Date</th>
                                <th style="width: 40px;"></th>
                            </tr>
                        </thead>
                        <tbody id="bulkReceiptRows">
                            <!-- rows added by JS -->
                        </tbody>
                    </table>
                </div>
                <button type="button" class="btn btn-outline-primary btn-sm" onclick="addBulkReceiptRow()">+ Add Another Item</button>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Save All Items</button>
            </div>
        </form>
    </div>
</div>

<!-- Edit Receipt Modal -->
<div class="modal fade" id="editReceiptModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/edit_receipt" method="POST" class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">✏️ Edit Stock Receipt</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" name="index" id="editReceiptIndex">
                <div class="mb-3">
                    <label class="form-label fw-bold">Item</label>
                    <input type="text" id="editReceiptItemDisplay" class="form-control bg-light" readonly>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Date of Receipt</label>
                        <input type="date" name="receipt_date" id="editReceiptDate" class="form-control" required>
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Expiry Date</label>
                        <input type="date" name="expiry_date" id="editReceiptExpiry" class="form-control">
                    </div>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Quantity Received</label>
                        <input type="number" step="any" name="qty_added" id="editReceiptQty" class="form-control" min="0" required>
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Batch No. / Lot No.</label>
                        <input type="text" name="batch_no" id="editReceiptBatch" class="form-control">
                    </div>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Ref / Indent / Challan No.</label>
                        <input type="text" name="ref_no" id="editReceiptRefNo" class="form-control">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Type</label>
                        <select name="entry_type" id="editReceiptType" class="form-select">
                            <option value="CHALLAN">Challan</option>
                            <option value="INDENT">Indent</option>
                        </select>
                    </div>
                </div>
                <p class="text-muted small mb-0">Changing the quantity here adjusts the item's current stock automatically — including reducing what's left in this batch if it's already been partially used.</p>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Save Changes</button>
            </div>
        </form>
    </div>
</div>

<!-- Item Batches Modal -->
<div class="modal fade" id="itemBatchesModal" tabindex="-1">
    <div class="modal-dialog modal-lg">
        <div class="modal-content">
            <div class="modal-header bg-dark text-white">
                <h5 class="modal-title" id="itemBatchesModalTitle">📦 Batch Breakdown</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <p class="text-muted small mb-2">Batches are listed oldest-expiry-first — this is the order consumption is automatically drawn from (FEFO). Batches with zero remaining are kept for history but no longer used. Use <b>Edit</b> to add or correct a Batch No. or Expiry Date — useful for older stock that was recorded before batch tracking existed.</p>
                <div class="table-responsive">
                    <table class="table table-sm table-bordered">
                        <thead class="table-dark">
                            <tr>
                                <th>Batch No.</th><th>Received</th><th>Expiry</th><th>Ref No.</th><th>Qty Received</th><th>Qty Remaining</th><th>Actions</th>
                            </tr>
                        </thead>
                        <tbody id="itemBatchesBody">
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    </div>
</div>

<!-- Edit Batch Modal -->
<div class="modal fade" id="editBatchModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">✏️ Edit Batch Details</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" id="editBatchIndex">
                <div class="mb-3">
                    <label class="form-label fw-bold">Item</label>
                    <input type="text" id="editBatchItemDisplay" class="form-control bg-light" readonly>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Batch No. / Lot No.</label>
                    <input type="text" id="editBatchNo" class="form-control" placeholder="e.g. B-2026-045">
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Expiry Date</label>
                    <input type="date" id="editBatchExpiry" class="form-control">
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Qty Remaining <span class="text-muted fw-normal">(stock on hand in this batch)</span></label>
                    <input type="number" step="any" min="0" id="editBatchQtyRemaining" class="form-control" placeholder="e.g. 41">
                    <div class="form-text">Correct this if the physical count doesn't match — useful for older stock migrated in before batch tracking. The item's Total Qty updates automatically. Leave unchanged if you're only fixing the batch no. or expiry.</div>
                </div>
                <p class="text-muted small mb-0">This updates the batch's own record. Past consumption entries already logged against it keep showing whatever batch label was in place at the time — this only affects the batch going forward.</p>
            </div>
            <div class="modal-footer">
                <button type="button" class="btn btn-primary" onclick="saveBatchDetails()">Save Changes</button>
            </div>
        </div>
    </div>
</div>

<!-- Stock Received Report Modal -->
<div class="modal fade" id="receiptsReportModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/receipts_report/preview" method="POST" target="_blank" class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">📦 Stock Received Report</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <p class="text-muted small mb-3">Shows Indent/Challan No., date received, and quantity received for each stock entry. Leave dates blank to include everything on record.</p>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Start Date (optional)</label>
                        <input type="date" name="start_date" id="receiptsRptStartDate" class="form-control" onchange="refreshRefNoOptions()">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">End Date (optional)</label>
                        <input type="date" name="end_date" id="receiptsRptEndDate" class="form-control" onchange="refreshRefNoOptions()">
                    </div>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold d-block">Type</label>
                    <div class="btn-group" role="group">
                        <input type="radio" class="btn-check" name="entry_type_filter" id="typeAll" value="" checked onchange="refreshRefNoOptions()">
                        <label class="btn btn-outline-secondary btn-sm" for="typeAll">All</label>
                        <input type="radio" class="btn-check" name="entry_type_filter" id="typeIndent" value="INDENT" onchange="refreshRefNoOptions()">
                        <label class="btn btn-outline-secondary btn-sm" for="typeIndent">Indent Only</label>
                        <input type="radio" class="btn-check" name="entry_type_filter" id="typeChallan" value="CHALLAN" onchange="refreshRefNoOptions()">
                        <label class="btn btn-outline-secondary btn-sm" for="typeChallan">Challan Only</label>
                    </div>
                </div>
                <div class="mb-2">
                    <label class="form-label fw-bold">Indent / Challan No.</label>
                    <select name="ref_no_search" id="receiptsRptRefSelect" class="form-select">
                        <option value="">All — every Indent/Challan No. in range</option>
                    </select>
                    <div class="form-text">This list updates automatically based on the dates and type selected above — pick one to see every item received under it.</div>
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">🔍 View Results</button>
            </div>
        </form>
    </div>
</div>

<!-- Custom Report Modal -->
<div class="modal fade" id="customReportModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/custom_report/preview" method="POST" target="_blank" class="modal-content">
            <div class="modal-header bg-warning">
                <h5 class="modal-title">🔍 Generate Custom Inventory Report</h5>
                <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <p class="text-muted small mb-2">Select any combination of criteria. An item appears in the report if it matches <b>any</b> of the checked filters.</p>
                <div class="mb-3">
                    <label class="form-label fw-bold small">Department(s)</label>
                    <div class="border rounded p-2" style="max-height: 130px; overflow-y: auto;">
                        {% for dept in existing_departments %}
                        <div class="form-check">
                            <input class="form-check-input" type="checkbox" name="departments" value="{{ dept }}" id="customRptDept_{{ loop.index }}">
                            <label class="form-check-label small" for="customRptDept_{{ loop.index }}">{{ dept }}</label>
                        </div>
                        {% endfor %}
                    </div>
                    <div class="form-text">Leave all unchecked to include every department.</div>
                </div>
                <hr>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="low_stock" id="cf_low_stock">
                    <label class="form-check-label" for="cf_low_stock">Low Stock (at or below Min Qty)</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="expired" id="cf_expired">
                    <label class="form-check-label" for="cf_expired">Expired</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="near_expiry" id="cf_near_expiry">
                    <label class="form-check-label" for="cf_near_expiry">Near to Expire (within 30 days)</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="today" id="cf_today">
                    <label class="form-check-label" for="cf_today"><b>Consumed Today</b></label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="last_day" id="cf_last_day">
                    <label class="form-check-label" for="cf_last_day">Consumed in Last 1 Day</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="current_week" id="cf_current_week">
                    <label class="form-check-label" for="cf_current_week">Consumed This Week (current week)</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="previous_week" id="cf_previous_week">
                    <label class="form-check-label" for="cf_previous_week">Consumed Previous Week</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="current_month" id="cf_current_month">
                    <label class="form-check-label" for="cf_current_month">Consumed Current Month</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="previous_month" id="cf_previous_month">
                    <label class="form-check-label" for="cf_previous_month">Consumed Previous Month</label>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="consumed_custom_range" id="cf_custom_range">
                    <label class="form-check-label" for="cf_custom_range">Consumed - Custom Date Range:</label>
                    <div class="row g-1 mt-1" style="max-width: 320px;">
                        <div class="col-6">
                            <input type="date" name="consumed_custom_start" class="form-control form-control-sm" onchange="document.getElementById('cf_custom_range').checked = true;">
                        </div>
                        <div class="col-6">
                            <input type="date" name="consumed_custom_end" class="form-control form-control-sm" onchange="document.getElementById('cf_custom_range').checked = true;">
                        </div>
                    </div>
                </div>
                <div class="form-check mb-2">
                    <input class="form-check-input" type="checkbox" name="filters" value="less_than_qty" id="cf_less_than_qty">
                    <label class="form-check-label" for="cf_less_than_qty">Qty Less Than:</label>
                    <input type="number" step="any" min="0" name="qty_threshold" class="form-control form-control-sm mt-1" placeholder="e.g. 5" style="width: 150px;">
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-warning">🔍 View Results</button>
            </div>
        </form>
    </div>
</div>

<!-- Add New Item Modal -->
<div class="modal fade" id="addItemModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/add_item" method="POST" class="modal-content">
            <div class="modal-header bg-success text-white">
                <h5 class="modal-title">Add New Reagent / Item</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <div class="mb-3">
                    <label class="form-label fw-bold">Department</label>
                    <select name="department_select" id="departmentSelect" class="form-select mb-2" onchange="toggleNewDepartment(this)">
                        {% for dept in existing_departments %}
                            <option value="{{ dept }}">{{ dept }}</option>
                        {% endfor %}
                        <option value="NEW">+ Add New Department...</option>
                    </select>
                    <input type="text" name="department_new" id="departmentNewInput" class="form-control" placeholder="Enter new department name" style="display: none;">
                </div>

                <div class="mb-3">
                    <label class="form-label fw-bold">Type</label>
                    <select name="type_select" id="typeSelect" class="form-select mb-2" onchange="toggleNewType(this)">
                        {% for t in existing_types %}
                            <option value="{{ t }}">{{ t }}</option>
                        {% endfor %}
                        <option value="NEW">+ Add New Type...</option>
                    </select>
                    <input type="text" name="type_new" id="typeNewInput" class="form-control" placeholder="Enter new type name" style="display: none;">
                </div>

                <div class="mb-3">
                    <label class="form-label fw-bold">Item Name</label>
                    <input type="text" name="item_name" class="form-control" placeholder="e.g. Glucose GOD-POD" required>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Ledger Number</label>
                        <input type="text" name="ledger_no" class="form-control" placeholder="e.g. L-101">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Register Number</label>
                        <input type="text" name="register_no" class="form-control" placeholder="e.g. C-101">
                    </div>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold text-danger">Min Stock Threshold</label>
                        <input type="number" step="any" name="min_qty" class="form-control" value="10" required>
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Initial Total Qty</label>
                        <input type="number" step="any" name="total_qty" class="form-control" value="0" required>
                    </div>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Expiry Date</label>
                    <input type="date" name="expiry_date" class="form-control">
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Batch No. / Lot No.</label>
                    <input type="text" name="batch_no" class="form-control" placeholder="e.g. B-2026-045">
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-success">Add Item</button>
            </div>
        </form>
    </div>
</div>

<!-- Add Stock Modal -->
<div class="modal fade" id="addStockModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/add_stock_receipt" method="POST" class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">Add Received Stock & Expiry Information</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" name="item_name" id="stockModalItemName">
                
                <div class="mb-3">
                    <label class="form-label fw-bold text-primary">Item Selected</label>
                    <input type="text" id="displayStockItemName" class="form-control fw-bold bg-light" readonly>
                </div>

                <div class="mb-3">
                    <label class="form-label fw-bold">Select Receipt Source Type</label>
                    <div>
                        <div class="form-check form-check-inline">
                            <input class="form-check-input" type="radio" name="entry_type" id="typeIndent" value="INDENT" checked onchange="updateRefLabel()">
                            <label class="form-check-label fw-bold" for="typeIndent">INDENT</label>
                        </div>
                        <div class="form-check form-check-inline">
                            <input class="form-check-input" type="radio" name="entry_type" id="typeChallan" value="CHALLAN" onchange="updateRefLabel()">
                            <label class="form-check-label fw-bold" for="typeChallan">CHALLAN</label>
                        </div>
                    </div>
                </div>

                <div class="mb-3">
                    <label class="form-label fw-bold" id="refNoLabel">Indent Number / Reference</label>
                    <input type="text" name="ref_no" class="form-control" placeholder="e.g. IND-2026-88" required>
                </div>

                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Date of Receipt</label>
                        <input type="date" name="receipt_date" id="receiptDateField" class="form-control" required>
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold text-danger">Reagent Expiry Date</label>
                        <input type="date" name="expiry_date" class="form-control" required>
                    </div>
                </div>

                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Quantity Received</label>
                        <input type="number" step="any" name="qty_added" class="form-control" placeholder="e.g. 50" required min="0.01">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold">Batch No. / Lot No.</label>
                        <input type="text" name="batch_no" class="form-control" placeholder="e.g. B-2026-045">
                    </div>
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Save Entry & Update Stock</button>
            </div>
        </form>
    </div>
</div>

<!-- Add Consumption Modal -->
<div class="modal fade" id="consumeModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/add_consumption" method="POST" class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">Add Reagent Consumption</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" name="item_name" id="consumeModalItemName">
                <input type="hidden" name="search_term" id="consumeSearchTerm">
                <div class="mb-3">
                    <label class="form-label fw-bold">Item</label>
                    <input type="text" id="displayConsumeItemName" class="form-control bg-light" readonly>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Select Day of Consumption</label>
                    <select name="day_of_week" id="consumeDaySelect" class="form-select" required onchange="updateAlreadyLoggedDisplay()">
                        <option value="Monday">Monday</option>
                        <option value="Tuesday">Tuesday</option>
                        <option value="Wednesday">Wednesday</option>
                        <option value="Thursday">Thursday</option>
                        <option value="Friday">Friday</option>
                        <option value="Saturday">Saturday</option>
                    </select>
                </div>
                <div class="alert alert-secondary py-2 mb-3" id="alreadyLoggedDisplay">
                    Already logged for this day: <b>0</b>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Quantity to Add</label>
                    <input type="number" step="any" name="qty_consumed" class="form-control" placeholder="e.g. 5" required min="0">
                    <div class="form-text">This is added on top of what's already logged for the day above — it does not replace it.</div>
                </div>
                <div class="mb-2" id="consumeBatchSection" style="display: none;">
                    <label class="form-label fw-bold">Draw From Batch</label>
                    <select name="manual_batch" id="consumeBatchSelect" class="form-select">
                        <option value="">Auto — oldest expiry first (recommended)</option>
                    </select>
                    <div class="form-text">This item has more than one batch in stock. Pick one only if this consumption specifically must come from that batch (e.g. it's already open on the bench) — otherwise leave on Auto.</div>
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Record Consumption</button>
            </div>
        </form>
    </div>
</div>

<!-- Received Stock & Expiry Ledger Modal -->
<div class="modal fade" id="receivedStockLedgerModal" tabindex="-1">
    <div class="modal-dialog modal-xl">
        <div class="modal-content">
            <div class="modal-header bg-dark text-white">
                <h5 class="modal-title">📦 Received Stock, Batch & Expiry Tracker</h5>
                <button type="button" class="btn btn-success btn-sm ms-3" data-bs-toggle="collapse" data-bs-target="#inlineAddStockSection">+ Add Stock Receipt</button>
                <button type="button" class="btn btn-outline-light btn-sm ms-2" data-bs-toggle="modal" data-bs-target="#bulkReceiptModal">📥 Bulk Entry (Multiple Items)</button>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <div class="alert alert-success d-none" id="stockReceiptConfirmation" role="alert"></div>
                <div class="collapse mb-4 p-3 bg-light border rounded shadow-sm" id="inlineAddStockSection">
                    <h6 class="text-primary fw-bold mb-3">Add New Stock Receipt</h6>
                    <form action="/add_stock_receipt" method="POST">
                        <div class="row">
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Select Item (Searchable)</label>
                                <input class="form-control" list="receiptItemOptions" name="item_name" placeholder="Type to search item name..." required>
                                <datalist id="receiptItemOptions">
                                    {% for item in data %}
                                        <option value="{{ item['Item Name'] }}">Dept: {{ item['Department'] }}</option>
                                    {% endfor %}
                                </datalist>
                            </div>
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Source Type</label>
                                <div>
                                    <div class="form-check form-check-inline">
                                        <input class="form-check-input" type="radio" name="entry_type" id="inlineIndent" value="INDENT" checked>
                                        <label class="form-check-label fw-bold" for="inlineIndent">INDENT</label>
                                    </div>
                                    <div class="form-check form-check-inline">
                                        <input class="form-check-input" type="radio" name="entry_type" id="inlineChallan" value="CHALLAN">
                                        <label class="form-check-label fw-bold" for="inlineChallan">CHALLAN</label>
                                    </div>
                                </div>
                            </div>
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Ref / Challan No.</label>
                                <input type="text" name="ref_no" class="form-control" placeholder="e.g. IND-2026-01" required>
                            </div>
                        </div>
                        <div class="row">
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Date of Receipt</label>
                                <input type="date" name="receipt_date" id="inlineReceiptDateField" class="form-control" required>
                            </div>
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold text-danger">Expiry Date</label>
                                <input type="date" name="expiry_date" class="form-control" required>
                            </div>
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Quantity Received</label>
                                <input type="number" step="any" name="qty_added" class="form-control" placeholder="e.g. 50" required min="0.01">
                            </div>
                        </div>
                        <div class="row">
                            <div class="col-md-4 mb-3">
                                <label class="form-label fw-bold">Batch No. / Lot No.</label>
                                <input type="text" name="batch_no" class="form-control" placeholder="e.g. B-2026-045">
                            </div>
                        </div>
                        <button type="submit" class="btn btn-primary btn-sm">Save Stock Receipt</button>
                    </form>
                </div>

                <div class="d-flex align-items-center mb-2">
                    <input type="text" id="receiptsLedgerSearch" class="form-control form-control-sm" style="max-width: 320px;"
                           placeholder="🔍 Search item, ref/challan no., or batch no..." oninput="filterReceiptsLedger()" autocomplete="off">
                    <span class="text-muted small ms-2" id="receiptsLedgerCount"></span>
                </div>
                <div class="table-responsive" style="max-height: 420px; overflow-y: auto;">
                    <table class="table table-bordered table-striped align-middle" id="receiptsLedgerTable">
                        <thead class="table-dark">
                            <tr>
                                <th>Receipt Date</th>
                                <th>Item Name</th>
                                <th>Source Type</th>
                                <th>Ref / Challan No.</th>
                                <th>Batch No.</th>
                                <th>Qty Received</th>
                                <th>Expiry Date</th>
                                <th>Status</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody id="receiptsLedgerBody">
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    </div>
</div>

<!-- Edit Item Modal -->
<div class="modal fade" id="editItemModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/edit_item" method="POST" class="modal-content">
            <div class="modal-header">
                <h5 class="modal-title">Edit Item & Low-Stock Thresholds</h5>
                <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" name="original_item_name" id="editOriginalItemName">
                
                <div class="mb-3">
                    <label class="form-label">Department</label>
                    <input type="text" name="department" id="editDepartment" class="form-control" required>
                </div>
                <div class="mb-3">
                    <label class="form-label">Type</label>
                    <input type="text" name="type" id="editType" class="form-control" required>
                </div>
                <div class="mb-3">
                    <label class="form-label">Item Name</label>
                    <input type="text" name="item_name" id="editItemName" class="form-control" required>
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label">Ledger Number</label>
                        <input type="text" name="ledger_no" id="editLedgerNo" class="form-control">
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label">Register Number</label>
                        <input type="text" name="register_no" id="editRegisterNo" class="form-control">
                    </div>
                </div>
                <div class="mb-3">
                    <label class="form-label">Batch No. / Lot No.</label>
                    <input type="text" name="batch_no" id="editBatchNo" class="form-control">
                </div>
                <div class="row">
                    <div class="col-md-6 mb-3">
                        <label class="form-label fw-bold text-danger">Min Stock Threshold</label>
                        <input type="number" step="any" name="min_qty" id="editMinQty" class="form-control" required>
                    </div>
                    <div class="col-md-6 mb-3">
                        <label class="form-label">Expiry Date</label>
                        <input type="date" name="expiry_date" id="editExpiryDate" class="form-control">
                    </div>
                </div>
                <div class="mb-3">
                    <label class="form-label">Total Quantity</label>
                    <input type="number" step="any" name="total_qty" id="editTotalQty" class="form-control">
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Save Changes</button>
            </div>
        </form>
    </div>
</div>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
<script>
    document.addEventListener("DOMContentLoaded", function() {
        let inlineDate = document.getElementById("inlineReceiptDateField");
        if (inlineDate) inlineDate.valueAsDate = new Date();

        // Restore the operator's Compact View preference (defaults to ON
        // — most screens this app runs on are small lab/office monitors).
        let compactPref = localStorage.getItem("reagentCompactMode");
        let compactOn = compactPref === null ? true : compactPref === "true";
        document.getElementById("compactModeToggle").checked = compactOn;
        document.body.classList.toggle("compact-mode", compactOn);

        // Restore Dark Mode preference (defaults to ON — see toggleDarkMode).
        let darkPref = localStorage.getItem("reagentDarkMode");
        let darkOn = darkPref === null ? true : darkPref === "true";
        document.body.classList.toggle("dark-mode", darkOn);
        updateDarkModeIcon(darkOn);

        // Capture the server-rendered row order once, before any sorting
        // or grouping touches the DOM — sorting/grouping always rebuilds
        // from this original list rather than re-sorting an
        // already-reordered table, so repeated actions stay predictable.
        if (document.getElementById("reagentTable")) {
            originalRowOrder = Array.from(document.querySelectorAll("#reagentTable tbody tr"));
        }

        renderRecentItemsList();

        // Restore the search box after a save (e.g. logging consumption)
        // so the operator can see the row they just updated instead of
        // the search resetting and losing their place.
        let urlParams = new URLSearchParams(window.location.search);

        let successMsg = urlParams.get('success');
        if (successMsg) {
            showToast(successMsg, 'success');
        }

        let restoredSearch = urlParams.get('search');
        if (restoredSearch) {
            let searchBox = document.getElementById("searchInput");
            searchBox.value = restoredSearch;
            applyFilters();
        }
        let savedItem = urlParams.get('saved');
        if (savedItem) {
            document.querySelectorAll('#reagentTable tbody tr').forEach(function(tr) {
                if (tr.getAttribute('data-name') === savedItem.toLowerCase()) {
                    tr.classList.add('just-saved-flash');
                    setTimeout(function() { tr.classList.remove('just-saved-flash'); }, 2500);
                }
            });
            trackRecentItem(savedItem);
        }

        // After saving a stock receipt, reopen the ledger with a
        // confirmation summarizing exactly what was saved, plus a
        // one-click Edit option in case the operator spots a mistake.
        let stockSaved = urlParams.get('stock_saved');
        let stockIndex = urlParams.get('stock_index');
        if (stockSaved && stockIndex !== null) {
            let ledgerModal = new bootstrap.Modal(document.getElementById("receivedStockLedgerModal"));
            ledgerModal.show();
            loadReceiptsLedger().then(function () {
                let idx = parseInt(stockIndex, 10);
                let entry = currentReceiptsData[idx];
                if (entry) {
                    let box = document.getElementById("stockReceiptConfirmation");
                    box.classList.remove("d-none");
                    box.innerHTML =
                        "✅ <b>Saved:</b> " + entry["Item Name"] +
                        " &middot; " + (entry["Type"] || "") +
                        " #" + (entry["Ref No"] || "-") +
                        " &middot; Batch: " + (entry["Batch No"] || "-") +
                        " &middot; Qty: " + entry["Qty Added"] +
                        " &middot; Received: " + (entry["Date"] || "-") +
                        " &middot; Expiry: " + (entry["Expiry Date"] || "-") +
                        "<br>Please check the details above. " +
                        '<button type="button" class="btn btn-sm btn-outline-dark mt-2" onclick="editReceipt(' + idx + ')">✏️ Edit This Entry</button>';
                    trackRecentItem(entry["Item Name"]);
                }
            });
        }

        // Same idea, but for a bulk (multi-item) receipt entry — lists
        // every item that was just saved together, each with its own
        // Edit shortcut.
        let bulkSaved = urlParams.get('bulk_saved');
        let bulkStartIndex = urlParams.get('bulk_start_index');
        let bulkCount = urlParams.get('bulk_count');
        if (bulkSaved && bulkStartIndex !== null && bulkCount !== null) {
            let ledgerModal = new bootstrap.Modal(document.getElementById("receivedStockLedgerModal"));
            ledgerModal.show();
            loadReceiptsLedger().then(function () {
                let startIdx = parseInt(bulkStartIndex, 10);
                let count = parseInt(bulkCount, 10);
                let box = document.getElementById("stockReceiptConfirmation");
                box.classList.remove("d-none");
                let lines = "✅ <b>Saved " + count + " item(s):</b><br>";
                for (let i = 0; i < count; i++) {
                    let idx = startIdx + i;
                    let entry = currentReceiptsData[idx];
                    if (!entry) continue;
                    lines += entry["Item Name"] + " — Qty: " + entry["Qty Added"] +
                        (entry["Batch No"] ? (", Batch: " + entry["Batch No"]) : "") +
                        (entry["Expiry Date"] ? (", Expiry: " + entry["Expiry Date"]) : "") +
                        ' <button type="button" class="btn btn-sm btn-outline-dark py-0 px-1" onclick="editReceipt(' + idx + ')">✏️ Edit</button><br>';
                    trackRecentItem(entry["Item Name"]);
                }
                lines += '<span class="small text-muted">Please check the details above.</span>';
                box.innerHTML = lines;
            });
        }

        // Clean the URL bar so a page refresh doesn't re-trigger the flash
        // or accidentally resubmit search/saved params oddly.
        if (restoredSearch || savedItem || stockSaved || bulkSaved || successMsg) {
            window.history.replaceState({}, document.title, window.location.pathname);
        }
    });

    function toggleCustomDates(selectElem) {
        let customSec = document.getElementById("customDateRangeSection");
        if (selectElem.value === "custom") {
            customSec.style.display = "flex";
            document.getElementById("reportStartDate").required = true;
            document.getElementById("reportEndDate").required = true;
        } else {
            customSec.style.display = "none";
            document.getElementById("reportStartDate").required = false;
            document.getElementById("reportEndDate").required = false;
        }
    }

    function toggleCompactMode() {
        let isOn = document.getElementById("compactModeToggle").checked;
        document.body.classList.toggle("compact-mode", isOn);
        localStorage.setItem("reagentCompactMode", isOn);
    }

    function toggleDarkMode() {
        let isOn = !document.body.classList.contains("dark-mode");
        document.body.classList.toggle("dark-mode", isOn);
        localStorage.setItem("reagentDarkMode", isOn);
        updateDarkModeIcon(isOn);
    }

    function updateDarkModeIcon(isOn) {
        let btn = document.getElementById("darkModeIconBtn");
        if (btn) {
            btn.textContent = isOn ? "☀️" : "🌙";
            btn.title = isOn ? "Switch to Light Mode" : "Switch to Dark Mode";
        }
    }

    // --- Sorting & Department Grouping ---
    // originalRowOrder is captured once on page load (see DOMContentLoaded
    // above) and never mutated — every sort/group rebuild starts fresh
    // from it, so results stay predictable no matter how many times the
    // operator re-sorts or toggles grouping.
    let originalRowOrder = [];
    let currentSort = { key: null, type: null, dir: 1 };

    function sortTable(thElem) {
        let key = thElem.getAttribute("data-sort-key");
        let type = thElem.getAttribute("data-sort-type");
        if (currentSort.key === key) {
            currentSort.dir = -currentSort.dir;
        } else {
            currentSort = { key: key, type: type, dir: 1 };
        }
        document.querySelectorAll("#reagentTable .sortable-col .sort-indicator").forEach(el => el.textContent = "");
        thElem.querySelector(".sort-indicator").textContent = currentSort.dir === 1 ? "▲" : "▼";
        rebuildTable();
    }

    function toggleGrouping() {
        rebuildTable();
    }

    function rebuildTable() {
        if (!originalRowOrder.length) return;
        let rows = originalRowOrder.slice();

        if (currentSort.key) {
            rows.sort((a, b) => {
                let av = a.getAttribute("data-" + currentSort.key) || "";
                let bv = b.getAttribute("data-" + currentSort.key) || "";
                let cmp;
                if (currentSort.type === "number") {
                    let an = av === "" ? -Infinity : parseFloat(av);
                    let bn = bv === "" ? -Infinity : parseFloat(bv);
                    cmp = an - bn;
                } else {
                    cmp = av.localeCompare(bv);
                }
                return cmp * currentSort.dir;
            });
        }

        let tbody = document.querySelector("#reagentTable tbody");
        let groupOn = document.getElementById("groupByDeptToggle").checked;

        if (groupOn) {
            let groups = {};
            let deptOrder = [];
            rows.forEach(row => {
                let dept = row.getAttribute("data-dept") || "(no department)";
                if (!groups[dept]) { groups[dept] = []; deptOrder.push(dept); }
                groups[dept].push(row);
            });
            deptOrder.sort();

            tbody.innerHTML = "";
            deptOrder.forEach(dept => {
                let headerRow = document.createElement("tr");
                headerRow.className = "dept-group-header";
                headerRow.style.cursor = "pointer";
                let displayName = dept === "(no department)" ? dept : dept.toUpperCase();
                headerRow.innerHTML = '<td colspan="20" class="fw-bold bg-light">▼ ' + displayName + ' (' + groups[dept].length + ' item' + (groups[dept].length !== 1 ? 's' : '') + ')</td>';
                headerRow.onclick = function () {
                    let collapsed = headerRow.classList.toggle("collapsed-group");
                    headerRow.querySelector('td').textContent = (collapsed ? '▶ ' : '▼ ') + displayName + ' (' + groups[dept].length + ' item' + (groups[dept].length !== 1 ? 's' : '') + ')';
                    groups[dept].forEach(r => { r.style.display = collapsed ? 'none' : (r.dataset.filteredOut === '1' ? 'none' : ''); });
                };
                tbody.appendChild(headerRow);
                groups[dept].forEach(row => tbody.appendChild(row));
            });
        } else {
            tbody.innerHTML = "";
            rows.forEach(row => tbody.appendChild(row));
        }

        applyFilters();
    }

    // --- Recently Edited quick-access list ---
    function trackRecentItem(itemName) {
        if (!itemName) return;
        let list = JSON.parse(localStorage.getItem("reagentRecentItems") || "[]");
        list = list.filter(n => n.toLowerCase() !== itemName.toLowerCase());
        list.unshift(itemName);
        list = list.slice(0, 8);
        localStorage.setItem("reagentRecentItems", JSON.stringify(list));
        renderRecentItemsList();
    }

    function renderRecentItemsList() {
        let listEl = document.getElementById("recentItemsList");
        if (!listEl) return;
        let list = JSON.parse(localStorage.getItem("reagentRecentItems") || "[]");
        listEl.innerHTML = "";
        if (list.length === 0) {
            let li = document.createElement("li");
            let span = document.createElement("span");
            span.className = "dropdown-item-text text-muted small";
            span.textContent = "No recent items yet";
            li.appendChild(span);
            listEl.appendChild(li);
            return;
        }
        list.forEach(function (name) {
            let li = document.createElement("li");
            let a = document.createElement("a");
            a.className = "dropdown-item small";
            a.href = "#";
            a.textContent = name;
            a.addEventListener("click", function (e) {
                e.preventDefault();
                document.getElementById("searchInput").value = name;
                applyFilters();
            });
            li.appendChild(a);
            listEl.appendChild(li);
        });
    }

    // --- Toast notifications ---
    // Tolerant number parsing for display, mirroring the backend
    // to_number(): strips thousands-separator commas so "14,000" reads
    // as 14000 (plain parseFloat stops at the comma and would show 14),
    // and treats blank/None as 0 without mangling a legitimate 0.
    function toNum(v) {
        if (v === null || v === undefined || v === "") return 0;
        if (typeof v === "number") return v;
        let n = parseFloat(String(v).replace(/,/g, "").trim());
        return isNaN(n) ? 0 : n;
    }
    // Show whole numbers without a trailing ".0", but keep real decimals.
    function fmtNum(n) {
        return Number.isInteger(n) ? String(n) : String(n);
    }

    function showToast(message, type) {
        let container = document.getElementById("toastContainer");
        if (!container) return;
        let bg = type === 'error' ? 'bg-danger' : type === 'info' ? 'bg-info' : 'bg-success';
        let toastEl = document.createElement('div');
        toastEl.className = 'toast align-items-center text-white ' + bg + ' border-0 mb-2';
        toastEl.setAttribute('role', 'alert');
        toastEl.innerHTML = '<div class="d-flex"><div class="toast-body">' + message + '</div>' +
            '<button type="button" class="btn-close btn-close-white me-2 m-auto" data-bs-dismiss="toast"></button></div>';
        container.appendChild(toastEl);
        let toast = new bootstrap.Toast(toastEl, { delay: 4000 });
        toast.show();
        toastEl.addEventListener('hidden.bs.toast', () => toastEl.remove());
    }

    // --- Keyboard shortcut: "/" focuses the search box ---
    document.addEventListener('keydown', function (e) {
        if (e.key !== '/') return;
        let active = document.activeElement;
        let tag = active ? active.tagName : '';
        if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (active && active.isContentEditable)) return;
        let searchBox = document.getElementById('searchInput');
        if (searchBox) {
            e.preventDefault();
            searchBox.focus();
        }
    });

    function applyFilters() {
        let searchInput = document.getElementById("searchInput").value.toLowerCase();
        let deptFilter = document.getElementById("deptFilter").value;
        let typeFilter = document.getElementById("typeFilter").value;
        let stockFilter = document.getElementById("stockFilter").value;
        let expiryFilter = document.getElementById("expiryFilter").value;
        let qtyFilter = document.getElementById("qtyFilter").value;

        let rows = document.querySelectorAll("#reagentTable tbody tr");
        let today = new Date();
        today.setHours(0,0,0,0);

        rows.forEach(row => {
            if (row.classList.contains('dept-group-header')) return;
            let text = row.innerText.toLowerCase();
            let matchesSearch = text.includes(searchInput);

            let matchesDept = !deptFilter || (row.getAttribute("data-dept") || "") === deptFilter;
            let matchesType = !typeFilter || (row.getAttribute("data-type") || "") === typeFilter;

            let isLowStock = row.getAttribute("data-lowstock") === "1";
            let matchesStock = true;
            if (stockFilter === "low") {
                matchesStock = isLowStock;
            } else if (stockFilter === "missing_batch_expiry") {
                let batchVal = (row.getAttribute("data-batch") || "").trim();
                let expiryVal = (row.getAttribute("data-expiry") || "").trim();
                matchesStock = (batchVal === "" || expiryVal === "");
            }

            let expiryStr = row.getAttribute("data-expiry");
            let matchesExpiry = true;
            if (expiryFilter) {
                if (!expiryStr) {
                    matchesExpiry = false;
                } else {
                    let expDate = new Date(expiryStr);
                    expDate.setHours(0,0,0,0);
                    let diffDays = Math.ceil((expDate - today) / (1000 * 60 * 60 * 24));

                    if (expiryFilter === "expired") {
                        matchesExpiry = (diffDays < 0);
                    } else if (expiryFilter === "1m") {
                        matchesExpiry = (diffDays >= 0 && diffDays <= 30);
                    } else if (expiryFilter === "2m") {
                        matchesExpiry = (diffDays >= 0 && diffDays <= 60);
                    } else if (expiryFilter === "3m") {
                        matchesExpiry = (diffDays >= 0 && diffDays <= 90);
                    } else if (expiryFilter === "4m") {
                        matchesExpiry = (diffDays >= 0 && diffDays <= 120);
                    } else if (expiryFilter === "6m") {
                        matchesExpiry = (diffDays >= 0 && diffDays <= 180);
                    }
                }
            }

            let totalQtyAttr = row.getAttribute("data-totalqty");
            let totalQty = totalQtyAttr !== "" ? parseFloat(totalQtyAttr) : NaN;
            let matchesQty = true;
            if (qtyFilter) {
                if (qtyFilter === "nil") {
                    matchesQty = (isNaN(totalQty) || totalQty === 0);
                } else if (isNaN(totalQty)) {
                    matchesQty = false;
                } else if (qtyFilter === "1-3") {
                    matchesQty = (totalQty >= 1 && totalQty <= 3);
                } else if (qtyFilter === "1-5") {
                    matchesQty = (totalQty >= 1 && totalQty <= 5);
                } else if (qtyFilter === "1-10") {
                    matchesQty = (totalQty >= 1 && totalQty <= 10);
                } else if (qtyFilter === "custom") {
                    let minVal = document.getElementById("customQtyMin").value;
                    let maxVal = document.getElementById("customQtyMax").value;
                    let minNum = minVal !== "" ? parseFloat(minVal) : -Infinity;
                    let maxNum = maxVal !== "" ? parseFloat(maxVal) : Infinity;
                    matchesQty = (totalQty >= minNum && totalQty <= maxNum);
                }
            }

            if (matchesSearch && matchesDept && matchesType && matchesStock && matchesExpiry && matchesQty) {
                row.dataset.filteredOut = "0";
                row.style.display = isRowInCollapsedGroup(row) ? "none" : "";
            } else {
                row.dataset.filteredOut = "1";
                row.style.display = "none";
            }
        });

        // If grouping is on, hide a department's header entirely when none
        // of its rows currently match the active filters — otherwise an
        // empty-looking section stays visible for every non-matching
        // department.
        document.querySelectorAll("#reagentTable tbody tr.dept-group-header").forEach(header => {
            let el = header.nextElementSibling;
            let anyVisible = false;
            while (el && !el.classList.contains("dept-group-header")) {
                if (el.dataset.filteredOut === "0") { anyVisible = true; break; }
                el = el.nextElementSibling;
            }
            header.style.display = anyVisible ? "" : "none";
        });
    }

    function isRowInCollapsedGroup(row) {
        let el = row.previousElementSibling;
        while (el) {
            if (el.classList.contains('dept-group-header')) {
                return el.classList.contains('collapsed-group');
            }
            el = el.previousElementSibling;
        }
        return false;
    }

    function toggleCustomQtyRange() {
        let isCustom = document.getElementById("qtyFilter").value === "custom";
        document.getElementById("customQtyRangeInputs").style.display = isCustom ? "flex" : "none";
        applyFilters();
    }

    function resetFilters() {
        document.getElementById("searchInput").value = "";
        document.getElementById("deptFilter").value = "";
        document.getElementById("typeFilter").value = "";
        document.getElementById("stockFilter").value = "";
        document.getElementById("expiryFilter").value = "";
        document.getElementById("qtyFilter").value = "";
        document.getElementById("customQtyMin").value = "";
        document.getElementById("customQtyMax").value = "";
        document.getElementById("customQtyRangeInputs").style.display = "none";
        applyFilters();
    }

    function toggleNewDepartment(selectElem) {
        let inputElem = document.getElementById("departmentNewInput");
        if (selectElem.value === "NEW") {
            inputElem.style.display = "block";
            inputElem.required = true;
            inputElem.focus();
        } else {
            inputElem.style.display = "none";
            inputElem.required = false;
            inputElem.value = "";
        }
    }

    function toggleNewType(selectElem) {
        let inputElem = document.getElementById("typeNewInput");
        if (selectElem.value === "NEW") {
            inputElem.style.display = "block";
            inputElem.required = true;
            inputElem.focus();
        } else {
            inputElem.style.display = "none";
            inputElem.required = false;
            inputElem.value = "";
        }
    }

    function openAddStockModal(itemName) {
        document.getElementById("stockModalItemName").value = itemName;
        document.getElementById("displayStockItemName").value = itemName;
        document.getElementById("receiptDateField").valueAsDate = new Date();
        new bootstrap.Modal(document.getElementById("addStockModal")).show();
    }

    function updateRefLabel() {
        let isIndent = document.getElementById("typeIndent").checked;
        document.getElementById("refNoLabel").innerText = isIndent ? "Indent Number / Reference" : "Challan Number / Reference";
    }

    document.getElementById("editItemModal").addEventListener("show.bs.modal", function (event) {
        let button = event.relatedTarget;
        document.getElementById("editOriginalItemName").value = button.getAttribute("data-name");
        document.getElementById("editDepartment").value = button.getAttribute("data-dept");
        document.getElementById("editType").value = button.getAttribute("data-type");
        document.getElementById("editItemName").value = button.getAttribute("data-name");
        document.getElementById("editLedgerNo").value = button.getAttribute("data-ledger");
        document.getElementById("editTotalQty").value = button.getAttribute("data-totalqty");
        document.getElementById("editMinQty").value = button.getAttribute("data-minqty");
        document.getElementById("editExpiryDate").value = button.getAttribute("data-expiry");
        document.getElementById("editRegisterNo").value = button.getAttribute("data-register");
        document.getElementById("editBatchNo").value = button.getAttribute("data-batch");
    });

    let currentConsumeDayValues = {};

    document.getElementById("consumeModal").addEventListener("show.bs.modal", function (event) {
        let button = event.relatedTarget;
        let itemName = button.getAttribute("data-item");
        document.getElementById("consumeModalItemName").value = itemName;
        document.getElementById("displayConsumeItemName").value = itemName;
        document.getElementById("consumeSearchTerm").value = document.getElementById("searchInput").value;

        currentConsumeDayValues = {
            "Monday": button.getAttribute("data-monday") || "0",
            "Tuesday": button.getAttribute("data-tuesday") || "0",
            "Wednesday": button.getAttribute("data-wednesday") || "0",
            "Thursday": button.getAttribute("data-thursday") || "0",
            "Friday": button.getAttribute("data-friday") || "0",
            "Saturday": button.getAttribute("data-saturday") || "0",
        };

        const days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
        let todayName = days[new Date().getDay()];
        if (todayName === "Sunday") {
            todayName = "Monday";
        }
        document.getElementById("consumeDaySelect").value = todayName;
        updateAlreadyLoggedDisplay();

        // Populate the batch selector only if this item actually has more
        // than one batch currently in stock — otherwise there's no real
        // choice to make, so keep the modal simple and hide it.
        let batchSection = document.getElementById("consumeBatchSection");
        let batchSelect = document.getElementById("consumeBatchSelect");
        batchSection.style.display = "none";
        batchSelect.innerHTML = '<option value="">Auto — oldest expiry first (recommended)</option>';
        fetch("/item_batches_json?item_name=" + encodeURIComponent(itemName))
            .then(res => res.json())
            .then(data => {
                let activeBatches = (data || []).filter(b => toNum(b["Qty Remaining"]) > 0);
                if (activeBatches.length > 1) {
                    activeBatches.forEach(b => {
                        let opt = document.createElement("option");
                        opt.value = b["Batch No."] || "(no batch no.)";
                        let expiryText = b["Expiry Date"] ? (" — expires " + b["Expiry Date"]) : " — no expiry set";
                        opt.textContent = (b["Batch No."] || "(no batch no.)") + expiryText + " — " + fmtNum(toNum(b["Qty Remaining"])) + " left";
                        batchSelect.appendChild(opt);
                    });
                    batchSection.style.display = "block";
                }
            });
    });

    function updateAlreadyLoggedDisplay() {
        let day = document.getElementById("consumeDaySelect").value;
        let alreadyLogged = currentConsumeDayValues[day] || "0";
        document.getElementById("alreadyLoggedDisplay").innerHTML =
            "Already logged for " + day + ": <b>" + alreadyLogged + "</b>";
    }

    // Fixes Bootstrap's default behavior where a modal opened from inside
    // another already-open modal (e.g. editing a receipt from within the
    // Received Stock Ledger) renders BEHIND the first one instead of on
    // top of it. Whenever a modal is about to open while another is
    // already open, this bumps its z-index (and its backdrop's) above
    // the existing one so it's always visible and usable.
    // Gives visible feedback the moment any form is submitted — disables
    // the button and shows "Saving..." so it's clear something happened
    // (instead of the button looking clickable while the page reloads),
    // and prevents an accidental double-submit from a second click.
    document.addEventListener('submit', function (event) {
        if (event.defaultPrevented) return;  // e.g. user clicked Cancel on a confirm() dialog
        let form = event.target;
        if (form.tagName !== 'FORM') return;
        let submitBtn = form.querySelector('button[type="submit"]');
        if (submitBtn && !submitBtn.disabled) {
            submitBtn.dataset.originalText = submitBtn.innerHTML;
            submitBtn.disabled = true;
            submitBtn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span>Saving...';

            // Forms that open their result in a new tab (target="_blank",
            // like the report preview forms) never navigate the current
            // page away — so there's no page reload to naturally reset
            // this button. Restore it here after a short delay instead,
            // or it would stay stuck on "Saving..." until a manual refresh.
            if (form.target === '_blank') {
                setTimeout(function () {
                    submitBtn.disabled = false;
                    submitBtn.innerHTML = submitBtn.dataset.originalText;
                }, 1200);
            }
        }
    });

    document.addEventListener('show.bs.modal', function (event) {
        let alreadyOpenCount = document.querySelectorAll('.modal.show').length;
        if (alreadyOpenCount > 0) {
            let newModal = event.target;
            setTimeout(function () {
                let zBase = 1060 + alreadyOpenCount * 20;
                newModal.style.zIndex = zBase + 10;
                let backdrops = document.querySelectorAll('.modal-backdrop');
                let newestBackdrop = backdrops[backdrops.length - 1];
                if (newestBackdrop) {
                    newestBackdrop.style.zIndex = zBase;
                }
            }, 0);
        }
    });

    function refreshRefNoOptions() {
        let startDate = document.getElementById("receiptsRptStartDate").value;
        let endDate = document.getElementById("receiptsRptEndDate").value;
        let typeFilter = document.querySelector('input[name="entry_type_filter"]:checked').value;
        let select = document.getElementById("receiptsRptRefSelect");
        let previousValue = select.value;

        let url = "/receipts_ref_options?start_date=" + encodeURIComponent(startDate) + "&end_date=" + encodeURIComponent(endDate) + "&entry_type=" + encodeURIComponent(typeFilter);
        fetch(url)
            .then(res => res.json())
            .then(data => {
                select.innerHTML = '<option value="">All — every Indent/Challan No. in range</option>';
                (data || []).forEach(opt => {
                    let o = document.createElement("option");
                    o.value = opt.ref_no;
                    o.textContent = opt.ref_no + " — " + opt.item_count + " item(s), " + opt.date;
                    select.appendChild(o);
                });
                if ([...select.options].some(o => o.value === previousValue)) {
                    select.value = previousValue;
                }
            });
    }

    document.getElementById("receiptsReportModal").addEventListener("show.bs.modal", function () {
        refreshRefNoOptions();
    });

    let currentItemBatchesData = [];
    let currentBatchItemName = '';

    function showItemBatches(itemName) {
        currentBatchItemName = itemName;
        let modal = new bootstrap.Modal(document.getElementById("itemBatchesModal"));
        modal.show();
        refreshItemBatchesTable(itemName);
    }

    function refreshItemBatchesTable(itemName) {
        document.getElementById("itemBatchesModalTitle").textContent = "📦 Batch Breakdown — " + itemName;
        let tbody = document.getElementById("itemBatchesBody");
        tbody.innerHTML = '<tr><td colspan="7" class="text-center text-muted py-3"><span class="spinner-border spinner-border-sm text-primary me-1"></span>Loading...</td></tr>';
        fetch("/item_batches_json?item_name=" + encodeURIComponent(itemName))
            .then(res => res.json())
            .then(data => {
                currentItemBatchesData = data || [];
                if (!data || data.length === 0) {
                    tbody.innerHTML = '<tr><td colspan="7" class="text-center text-muted py-3">No batch records for this item.</td></tr>';
                    return;
                }
                tbody.innerHTML = data.map(b => {
                    let remaining = toNum(b["Qty Remaining"]);
                    let received = toNum(b["Qty Received"]);
                    let rowClass = remaining <= 0 ? 'text-muted' : '';
                    return `<tr class="${rowClass}">
                        <td>${b["Batch No."] || '-'}</td>
                        <td>${b["Received Date"] || '-'}</td>
                        <td>${b["Expiry Date"] || '-'}</td>
                        <td>${b["Ref No"] || '-'}</td>
                        <td>${fmtNum(received)}</td>
                        <td class="fw-bold">${fmtNum(remaining)}</td>
                        <td><button type="button" class="btn btn-sm btn-outline-primary py-0 px-1" onclick="editBatchDetails(${b._index})">Edit</button></td>
                    </tr>`;
                }).join('');
            })
            .catch(() => {
                tbody.innerHTML = '<tr><td colspan="7" class="text-center text-danger py-3">Could not load batch data.</td></tr>';
            });
    }

    function editBatchDetails(batchIndex) {
        let batch = currentItemBatchesData.find(b => b._index === batchIndex);
        if (!batch) return;
        document.getElementById("editBatchIndex").value = batchIndex;
        document.getElementById("editBatchItemDisplay").value = batch["Item Name"] || currentBatchItemName;
        document.getElementById("editBatchNo").value = batch["Batch No."] || '';
        document.getElementById("editBatchExpiry").value = batch["Expiry Date"] || '';
        document.getElementById("editBatchQtyRemaining").value = (batch["Qty Remaining"] !== undefined && batch["Qty Remaining"] !== null) ? batch["Qty Remaining"] : '';
        new bootstrap.Modal(document.getElementById("editBatchModal")).show();
    }

    function saveBatchDetails() {
        let formData = new FormData();
        formData.append('batch_index', document.getElementById("editBatchIndex").value);
        formData.append('batch_no', document.getElementById("editBatchNo").value);
        formData.append('expiry_date', document.getElementById("editBatchExpiry").value);
        formData.append('qty_remaining', document.getElementById("editBatchQtyRemaining").value);

        fetch('/edit_batch', { method: 'POST', body: formData })
            .then(res => res.json())
            .then(result => {
                if (result.error) {
                    showToast(result.error, 'error');
                    return;
                }
                bootstrap.Modal.getInstance(document.getElementById("editBatchModal")).hide();
                // Only refresh the table contents — the parent Batch
                // Breakdown modal is already open, so we must not call
                // modal.show() on it again here. Doing so while the
                // child modal's own hide/backdrop-removal transition is
                // still finishing is what caused the stuck, unclickable
                // overlay (Bootstrap's backdrop count gets confused when
                // a modal is shown again mid-way through another one's
                // close animation).
                if (result.qty_changed) {
                    // Stock actually changed, so the item's Total Qty,
                    // low-stock flag, balance and the dashboard counts
                    // are all now out of date on this page. Reload so
                    // every derived figure updates together rather than
                    // leaving some cells showing stale numbers. The
                    // reload is scheduled *before* the toast so that a
                    // failure in the toast can never strand the user
                    // looking at out-of-date quantities.
                    setTimeout(function () { window.location.reload(); }, 900);
                    try { showToast('Stock quantity updated — refreshing...', 'success'); } catch (e) {}
                    return;
                }
                refreshItemBatchesTable(currentBatchItemName);
                showToast('Batch details updated.', 'success');
            })
            .catch(() => showToast("Could not save — please try again.", 'error'));
    }

    let currentReceiptsData = [];

    function loadReceiptsLedger() {
        let searchBox = document.getElementById("receiptsLedgerSearch");
        if (searchBox) searchBox.value = "";
        let loadingTbody = document.getElementById("receiptsLedgerBody");
        if (loadingTbody) {
            loadingTbody.innerHTML = '<tr><td colspan="9" class="text-center text-muted py-3"><span class="spinner-border spinner-border-sm text-primary me-1"></span>Loading...</td></tr>';
        }
        return fetch('/get_receipts_json')
            .then(res => res.json())
            .then(data => {
                currentReceiptsData = data || [];
                let tbody = document.getElementById("receiptsLedgerBody");
                tbody.innerHTML = "";
                if (!data || data.length === 0) {
                    tbody.innerHTML = '<tr><td colspan="9" class="text-center text-muted py-3">No stock receipts recorded yet.</td></tr>';
                    return;
                }
                let todayStr = new Date().toISOString().split('T')[0];
                data.forEach((row, index) => {
                    let exp = row["Expiry Date"] || "";
                    let statusBadge = '<span class="badge bg-success">Valid</span>';
                    if (exp && exp < todayStr) {
                        statusBadge = '<span class="badge bg-danger">EXPIRED</span>';
                    } else if (exp) {
                        let expDate = new Date(exp);
                        let today = new Date();
                        let diffDays = Math.ceil((expDate - today) / (1000 * 60 * 60 * 24));
                        if (diffDays <= 30 && diffDays >= 0) {
                            statusBadge = '<span class="badge bg-warning text-dark">Expiring Soon</span>';
                        }
                    }

                    let tr = document.createElement("tr");
                    if (exp && exp < todayStr) tr.classList.add("table-danger");
                    tr.setAttribute("data-search", `${row["Item Name"] || ''} ${row["Ref No"] || ''} ${row["Batch No"] || ''}`.toLowerCase());
                    
                    tr.innerHTML = `
                        <td>${row["Date"] || ''}</td>
                        <td class="fw-bold">${row["Item Name"] || ''}</td>
                        <td><span class="badge bg-secondary">${row["Type"] || ''}</span></td>
                        <td>${row["Ref No"] || ''}</td>
                        <td>${row["Batch No"] || '-'}</td>
                        <td class="fw-bold text-success">${row["Qty Added"] || 0}</td>
                        <td class="fw-bold">${exp || 'N/A'}</td>
                        <td>${statusBadge}</td>
                        <td>
                            <button class="btn btn-outline-primary btn-sm py-0 px-1 me-1" onclick="editReceipt(${index})">Edit</button>
                            <button class="btn btn-outline-danger btn-sm py-0 px-1" onclick="deleteReceipt(${index})">Delete</button>
                        </td>
                    `;
                    tbody.appendChild(tr);
                });
                let countEl = document.getElementById("receiptsLedgerCount");
                if (countEl) countEl.textContent = data.length + " receipt(s)";
            });
    }

    function filterReceiptsLedger() {
        let term = (document.getElementById("receiptsLedgerSearch").value || "").trim().toLowerCase();
        let rows = document.querySelectorAll("#receiptsLedgerBody tr[data-search]");
        let visible = 0;
        rows.forEach(row => {
            let match = !term || row.getAttribute("data-search").includes(term);
            row.style.display = match ? "" : "none";
            if (match) visible++;
        });
        let countEl = document.getElementById("receiptsLedgerCount");
        if (countEl) {
            countEl.textContent = term ? `${visible} of ${rows.length} receipt(s)` : rows.length + " receipt(s)";
        }
    }

    let bulkRowCounter = 0;

    function addBulkReceiptRow() {
        bulkRowCounter++;
        let tbody = document.getElementById("bulkReceiptRows");
        let tr = document.createElement("tr");
        tr.innerHTML = `
            <td>
                <input class="form-control form-control-sm" list="receiptItemOptions" name="item_name[]" placeholder="Type to search item name...">
            </td>
            <td><input type="text" class="form-control form-control-sm" name="batch_no[]" placeholder="e.g. B-2026-045"></td>
            <td><input type="number" step="any" min="0" class="form-control form-control-sm" name="qty_added[]" placeholder="e.g. 50"></td>
            <td><input type="date" class="form-control form-control-sm" name="expiry_date[]"></td>
            <td class="text-center"><button type="button" class="btn btn-sm btn-outline-danger" onclick="this.closest('tr').remove()">✕</button></td>
        `;
        tbody.appendChild(tr);
    }

    document.getElementById("bulkReceiptModal").addEventListener("show.bs.modal", function () {
        document.getElementById("bulkReceiptDate").valueAsDate = new Date();
        let tbody = document.getElementById("bulkReceiptRows");
        tbody.innerHTML = "";
        addBulkReceiptRow();
        addBulkReceiptRow();
        addBulkReceiptRow();
    });

    function editReceipt(index) {
        let row = currentReceiptsData[index];
        if (!row) return;
        document.getElementById("editReceiptIndex").value = index;
        document.getElementById("editReceiptItemDisplay").value = row["Item Name"] || '';
        document.getElementById("editReceiptDate").value = row["Date"] || '';
        document.getElementById("editReceiptExpiry").value = row["Expiry Date"] || '';
        document.getElementById("editReceiptQty").value = row["Qty Added"] || '';
        document.getElementById("editReceiptBatch").value = row["Batch No"] || '';
        document.getElementById("editReceiptRefNo").value = row["Ref No"] || '';
        document.getElementById("editReceiptType").value = row["Type"] || 'CHALLAN';
        new bootstrap.Modal(document.getElementById("editReceiptModal")).show();
    }

    function deleteReceipt(index) {
        if (confirm("Are you sure you want to delete this received stock record?")) {
            fetch('/delete_receipt', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({index: index})
            }).then(res => res.json()).then(result => {
                loadReceiptsLedger();
                if (result.warning) {
                    if (typeof showToast === 'function') {
                        showToast(result.warning, 'error');
                    } else {
                        alert(result.warning);
                    }
                }
            });
        }
    }
</script>
</body>
</html>
"""

@app.route('/')
def index():
    all_data = load_data()
    all_data = check_and_archive_weekly_data(all_data)
    data = [item for item in all_data if not item.get('Hidden')]  # hide "Not In Use" items from the active view only
    week_duration_str = get_current_week_string()
    today_str = datetime.now().strftime('%Y-%m-%d')
    expiry_warn_str = (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d')

    existing_departments = sorted(list(set(str(item.get('Department', '')).strip().upper() for item in data if item.get('Department'))))
    existing_types = sorted(list(set(str(item.get('Type', '')).strip().upper() for item in data if item.get('Type'))))

    expiry_week_str = (datetime.now() + timedelta(days=7)).strftime('%Y-%m-%d')
    low_stock_count = 0
    expiring_soon_count = 0
    expiring_this_week_count = 0
    expired_count = 0
    for item in data:
        min_qty = float(item['Min Qty']) if item.get('Min Qty') not in ('', None) else 0
        total_qty = item.get('Total Qty')
        expiry = item.get('Expiry Date', '')
        if total_qty not in ('', None):
            try:
                if float(total_qty) <= min_qty:
                    low_stock_count += 1
            except (ValueError, TypeError):
                pass
        if expiry:
            if expiry < today_str:
                expired_count += 1
            elif expiry <= expiry_warn_str:
                expiring_soon_count += 1
                if expiry <= expiry_week_str:
                    expiring_this_week_count += 1

    receipts_today_count = sum(1 for r in load_receipts() if str(r.get('Date', '')).split('T')[0] == today_str)

    return render_template_string(
        HTML_TEMPLATE, 
        data=data, 
        week_duration_str=week_duration_str,
        today_str=today_str,
        expiry_warn_str=expiry_warn_str,
        existing_departments=existing_departments,
        existing_types=existing_types,
        low_stock_count=low_stock_count,
        expiring_soon_count=expiring_soon_count,
        expiring_this_week_count=expiring_this_week_count,
        expired_count=expired_count,
        receipts_today_count=receipts_today_count,
        total_items_count=len(data),
        DAYS_LIST=DAYS_LIST
    )

MANAGE_INVENTORY_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Manage Inventory - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } tr.hidden-row { background-color: #f1f1f1; color: #888; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body>
<div class="container-fluid py-4">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Tracker</a>
    <h4 class="mb-1">Manage Inventory</h4>
    <p class="text-muted small mb-3">Delete or mark items "Not In Use" here. Hiding an item removes it only from the main tracker screen — all its past consumption, receipt, and audit history is kept.</p>
    {% if request.args.get('error') %}<div class="alert alert-danger py-2">{{ request.args.get('error') }}</div>{% endif %}
    {% if request.args.get('success') %}<div class="alert alert-success py-2">{{ request.args.get('success') }}</div>{% endif %}

    <div class="mb-2">
        <a href="/export/inventory_list" target="_blank" class="btn btn-outline-danger btn-sm">📥 Download as PDF</a>
        <a href="/export/inventory_list_excel" target="_blank" class="btn btn-outline-success btn-sm">📊 Download as Excel</a>
    </div>

    <form method="POST" action="/manage_inventory/confirm" id="manageInventoryForm">
        <div class="mb-2">
            <button type="submit" name="action" value="hide" class="btn btn-warning btn-sm" onclick="return checkSelection(this)">🙈 Mark Selected as Not In Use</button>
            <button type="submit" name="action" value="unhide" class="btn btn-outline-secondary btn-sm" onclick="return checkSelection(this)">👁️ Restore Selected (Mark In Use)</button>
            <button type="submit" name="action" value="delete" class="btn btn-danger btn-sm" onclick="return checkSelection(this)">🗑️ Delete Selected Permanently</button>
        </div>
        <div class="table-responsive" style="max-height: 65vh;">
            <table class="table table-sm table-bordered table-striped bg-white mb-0">
                <thead class="table-dark">
                    <tr>
                        <th><input type="checkbox" onclick="document.querySelectorAll('.itemCheck').forEach(c => c.checked = this.checked)"></th>
                        <th>Department</th><th>Item Name</th><th>Total Qty</th><th>Expiry</th><th>Status</th>
                    </tr>
                </thead>
                <tbody>
                {% for item in items %}
                    <tr class="{% if item['Hidden'] %}hidden-row{% endif %}">
                        <td><input type="checkbox" class="itemCheck" name="item_names" value="{{ item['Item Name'] }}"></td>
                        <td>{{ item['Department'] }}</td>
                        <td>{{ item['Item Name'] }}</td>
                        <td>{{ item['Total Qty'] if item['Total Qty'] != '' else '-' }}</td>
                        <td>{{ item['Expiry Date'] if item['Expiry Date'] != '' else '-' }}</td>
                        <td>{% if item['Hidden'] %}<span class="badge bg-secondary">Not In Use</span>{% else %}<span class="badge bg-success">Active</span>{% endif %}</td>
                    </tr>
                {% endfor %}
                {% if not items %}
                    <tr><td colspan="6" class="text-center text-muted py-3">No items in inventory.</td></tr>
                {% endif %}
                </tbody>
            </table>
        </div>
    </form>
</div>
<script>
    function checkSelection(btn) {
        let checked = document.querySelectorAll('.itemCheck:checked').length;
        if (checked === 0) {
            alert("Select at least one item first.");
            return false;
        }
        return true;
    }
</script>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

MANAGE_INVENTORY_CONFIRM_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Confirm Action - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body>
<div class="container py-4" style="max-width: 650px;">
    <div class="card shadow-sm">
        <div class="card-body">
            <h5 class="{{ 'text-danger' if action == 'delete' else 'text-warning' }} mb-3">
                {% if action == 'delete' %}⚠️ Confirm Permanent Deletion{% elif action == 'hide' %}Confirm: Mark Not In Use{% else %}Confirm: Restore Items{% endif %}
            </h5>
            <p>
                {% if action == 'delete' %}
                    You are about to <b>permanently delete</b> the following {{ item_names|length }} item(s) from the inventory list. This cannot be undone from within the app (a backup copy is kept separately). Their past consumption and receipt history will <b>not</b> be deleted.
                {% elif action == 'hide' %}
                    You are about to mark the following {{ item_names|length }} item(s) as <b>Not In Use</b>. They will disappear from the main tracker screen, but all their data and history is kept, and they can be restored anytime from this page.
                {% else %}
                    You are about to <b>restore</b> the following {{ item_names|length }} item(s) so they reappear on the main tracker screen.
                {% endif %}
            </p>
            <ul class="list-group mb-3">
                {% for name in item_names %}
                <li class="list-group-item py-1">{{ name }}</li>
                {% endfor %}
            </ul>
            <form method="POST" action="/manage_inventory/execute">
                <input type="hidden" name="action" value="{{ action }}">
                {% for name in item_names %}
                <input type="hidden" name="item_names" value="{{ name }}">
                {% endfor %}
                {% if action == 'delete' %}
                <div class="mb-3">
                    <label class="form-label small text-muted">Type <b>DELETE</b> to confirm:</label>
                    <input type="text" name="confirm_text" class="form-control" required>
                </div>
                {% endif %}
                <button type="submit" class="btn {{ 'btn-danger' if action == 'delete' else 'btn-warning' }}">
                    {% if action == 'delete' %}Yes, Delete Permanently{% elif action == 'hide' %}Yes, Mark Not In Use{% else %}Yes, Restore{% endif %}
                </button>
                <a href="/manage_inventory" class="btn btn-outline-secondary">Cancel</a>
            </form>
        </div>
    </div>
</div>
</body>
</html>
"""

WEEK_VIEW_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Past Weeks - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body>
<div class="container-fluid py-4">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Current Week</a>
    <h4 class="mb-1">Past Weeks</h4>
    <p class="text-muted small mb-3">
        Shows each item's total quantity on hand and how much was consumed, for whichever past week you pick below.
        Day-by-day (Monday–Saturday) detail is only kept for the <b>current</b> week — once a week closes, only its total is archived here.
        For a day-by-day breakdown of a specific period instead, use <a href="/">Consumption PDF Report</a> from the main screen.
    </p>

    <form method="GET" class="mb-3 d-flex align-items-center gap-2" style="max-width: 420px;">
        <label class="fw-bold small mb-0">Select week:</label>
        <select name="week" class="form-select form-select-sm" onchange="this.form.submit()">
            {% for w in available_weeks %}
            <option value="{{ w.start }}" {% if w.start == selected_week %}selected{% endif %}>{{ w.label }}</option>
            {% endfor %}
        </select>
    </form>

    {% if not available_weeks %}
    <div class="alert alert-info">No past weeks have been archived yet — this fills in automatically once a week closes out.</div>
    {% elif not rows %}
    <div class="alert alert-info">No consumption was recorded for this week.</div>
    {% else %}
    <div class="table-responsive">
        <table class="table table-sm table-bordered table-striped bg-white">
            <thead class="table-dark">
                <tr><th>Department</th><th>Item Name</th><th>Ledger No.</th><th>Register No.</th><th>Total Qty (at week's end)</th><th>Weekly Total Consumed</th></tr>
            </thead>
            <tbody>
                {% for row in rows %}
                <tr>
                    <td>{{ row['Department'] }}</td>
                    <td>{{ row['Item Name'] }}</td>
                    <td>{{ row['Ledger No.'] }}</td>
                    <td>{{ row['Register No.'] }}</td>
                    <td>{{ row['Total Qty'] }}</td>
                    <td class="fw-bold">{{ row['Weekly Total'] }}</td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
    </div>
    {% endif %}
</div>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

CONSUMPTION_LOG_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Consumption Log - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <style> body { background-color: #f4f6f9; } """ + POLISH_CSS + DARK_MODE_CSS + """ </style>
</head>
<body>
<div class="container-fluid py-4">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Tracker</a>
    <h4 class="mb-1">Consumption Log — Recent Entries</h4>
    <p class="text-muted small mb-3">
        Fix a wrongly-entered quantity here. Correcting an entry automatically adjusts the item's current stock
        (putting the wrong amount back, then drawing the corrected amount fresh) — and updates this week's day total
        too, if the entry falls in the current week.
    </p>
    {% if request.args.get('error') %}<div class="alert alert-danger py-2">{{ request.args.get('error') }}</div>{% endif %}
    {% if request.args.get('success') %}<div class="alert alert-success py-2">{{ request.args.get('success') }}</div>{% endif %}

    <input type="text" id="logSearchInput" class="form-control mb-3" style="max-width: 400px;" placeholder="Search by item name..." onkeyup="filterLogRows()">

    <div class="table-responsive">
        <table class="table table-sm table-bordered table-striped bg-white" id="consumptionLogTable">
            <thead class="table-dark">
                <tr><th>Date</th><th>Day</th><th>Item Name</th><th>Department</th><th>Qty Consumed</th><th>Drawn From Batch(es)</th><th>Actions</th></tr>
            </thead>
            <tbody>
                {% for entry in entries %}
                <tr data-item="{{ entry['Item Name']|lower }}">
                    <td>{{ entry['Date'] }}</td>
                    <td>{{ entry['Day'] }}</td>
                    <td>{{ entry['Item Name'] }}</td>
                    <td>{{ entry['Department'] }}</td>
                    <td class="fw-bold">{{ entry['Qty Consumed'] }}</td>
                    <td class="small text-muted">{{ entry['Batch No.'] or '-' }}</td>
                    <td>
                        <button class="btn btn-outline-primary btn-sm py-0 px-1 me-1" data-item-name="{{ entry['Item Name'] }}" onclick="editLogEntry({{ entry['_index'] }}, this.dataset.itemName, {{ entry['Qty Consumed'] }})">Edit</button>
                        <form action="/consumption_log/delete" method="POST" class="d-inline" onsubmit="return confirm('Delete this consumption entry? This will put the quantity back into stock.');">
                            <input type="hidden" name="index" value="{{ entry['_index'] }}">
                            <button type="submit" class="btn btn-outline-danger btn-sm py-0 px-1">Delete</button>
                        </form>
                    </td>
                </tr>
                {% endfor %}
                {% if not entries %}
                <tr><td colspan="7" class="text-center text-muted py-3">No consumption entries recorded yet.</td></tr>
                {% endif %}
            </tbody>
        </table>
    </div>
</div>

<!-- Edit Log Entry Modal -->
<div class="modal fade" id="editLogModal" tabindex="-1">
    <div class="modal-dialog">
        <form action="/consumption_log/edit" method="POST" class="modal-content">
            <div class="modal-header bg-primary text-white">
                <h5 class="modal-title">✏️ Correct Consumption Entry</h5>
                <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" name="index" id="editLogIndex">
                <div class="mb-3">
                    <label class="form-label fw-bold">Item</label>
                    <input type="text" id="editLogItemDisplay" class="form-control bg-light" readonly>
                </div>
                <div class="mb-3">
                    <label class="form-label fw-bold">Corrected Quantity</label>
                    <input type="number" step="any" name="qty_consumed" id="editLogQty" class="form-control" min="0" required>
                </div>
            </div>
            <div class="modal-footer">
                <button type="submit" class="btn btn-primary">Save Correction</button>
            </div>
        </form>
    </div>
</div>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
<script>
    function filterLogRows() {
        let term = document.getElementById("logSearchInput").value.toLowerCase();
        document.querySelectorAll('#consumptionLogTable tbody tr').forEach(function(tr) {
            let itemName = tr.getAttribute('data-item') || '';
            tr.style.display = itemName.includes(term) ? '' : 'none';
        });
    }
    function editLogEntry(index, itemName, currentQty) {
        document.getElementById("editLogIndex").value = index;
        document.getElementById("editLogItemDisplay").value = itemName;
        document.getElementById("editLogQty").value = currentQty;
        new bootstrap.Modal(document.getElementById("editLogModal")).show();
    }
</script>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

@app.route('/consumption_log')
def consumption_log_view():
    logs = load_consumption_log()
    # Tag each entry with its real position in the underlying list before
    # sorting/slicing for display, so edit/delete always target the
    # correct record regardless of display order.
    for i, entry in enumerate(logs):
        entry['_index'] = i
    logs.sort(key=lambda e: str(e.get('Date', '')), reverse=True)
    return render_template_string(CONSUMPTION_LOG_TEMPLATE, entries=logs[:200])

@app.route('/consumption_log/edit', methods=['POST'])
@serialized_write
def consumption_log_edit():
    idx = request.form.get('index')
    try:
        idx = int(idx)
    except (TypeError, ValueError):
        return redirect(url_for('consumption_log_view', error="Could not save — invalid entry."))

    logs = load_consumption_log()
    if not (0 <= idx < len(logs)):
        return redirect(url_for('consumption_log_view', error="Could not save — entry may have already changed."))

    qty_ok, new_qty_str = parse_nonneg_number(request.form.get('qty_consumed', ''), allow_blank=False)
    if not qty_ok:
        return redirect(url_for('consumption_log_view', error="Correction not saved — quantity must be a number 0 or greater."))
    new_qty = float(new_qty_str)

    entry = logs[idx]
    item_name = entry.get('Item Name', '')
    try:
        old_qty = float(entry.get('Qty Consumed', 0) or 0)
    except (ValueError, TypeError):
        old_qty = 0.0

    # Put the originally-drawn amount back into whichever batches it came
    # from, then draw the corrected amount fresh via FEFO — simpler and
    # more robust than trying to patch the old attribution in place.
    batches = load_batches()
    for batch_no, qty in parse_batch_note(entry.get('Batch No.', '')):
        restore_consumed_qty(batches, item_name, batch_no, qty)

    batch_note = ""
    if new_qty > 0:
        used, shortfall = deduct_stock_fefo(item_name, batches, new_qty)
        if used:
            batch_note = ", ".join(f"{b}:{q:g}" for b, q in used)
        if shortfall > 0:
            batch_note += (", " if batch_note else "") + f"[{shortfall:g} short of recorded batch stock]"

    data = load_data()
    recompute_item_from_batches(item_name, data, batches)

    # If this entry falls within the current active week, keep that
    # week's day total in sync with the correction too.
    day_name = entry.get('Day')
    current_monday = (datetime.now() - timedelta(days=datetime.now().weekday())).strftime('%Y-%m-%d')
    current_saturday = (datetime.now() - timedelta(days=datetime.now().weekday()) + timedelta(days=5)).strftime('%Y-%m-%d')
    entry_date = str(entry.get('Date', ''))
    if day_name in DAYS_LIST and current_monday <= entry_date <= current_saturday:
        for row in data:
            if row.get('Item Name') == item_name:
                try:
                    current_day_val = float(row.get(day_name, 0) or 0)
                except (ValueError, TypeError):
                    current_day_val = 0.0
                row[day_name] = str(max(0.0, current_day_val + (new_qty - old_qty)))
                break

    save_data(data)
    save_batches(batches)

    entry['Qty Consumed'] = new_qty
    entry['Batch No.'] = batch_note
    logs[idx] = entry
    save_consumption_log(logs)
    log_audit("Correct Consumption Entry", item_name, f"{old_qty:g} -> {new_qty:g} on {entry_date}")
    return redirect(url_for('consumption_log_view', success=f"Entry for {item_name} corrected."))

@app.route('/consumption_log/delete', methods=['POST'])
@serialized_write
def consumption_log_delete():
    idx = request.form.get('index')
    try:
        idx = int(idx)
    except (TypeError, ValueError):
        return redirect(url_for('consumption_log_view', error="Could not delete — invalid entry."))

    logs = load_consumption_log()
    if not (0 <= idx < len(logs)):
        return redirect(url_for('consumption_log_view', error="Could not delete — entry may have already changed."))

    entry = logs[idx]
    item_name = entry.get('Item Name', '')
    try:
        old_qty = float(entry.get('Qty Consumed', 0) or 0)
    except (ValueError, TypeError):
        old_qty = 0.0

    batches = load_batches()
    for batch_no, qty in parse_batch_note(entry.get('Batch No.', '')):
        restore_consumed_qty(batches, item_name, batch_no, qty)

    data = load_data()
    recompute_item_from_batches(item_name, data, batches)

    day_name = entry.get('Day')
    current_monday = (datetime.now() - timedelta(days=datetime.now().weekday())).strftime('%Y-%m-%d')
    current_saturday = (datetime.now() - timedelta(days=datetime.now().weekday()) + timedelta(days=5)).strftime('%Y-%m-%d')
    entry_date = str(entry.get('Date', ''))
    if day_name in DAYS_LIST and current_monday <= entry_date <= current_saturday:
        for row in data:
            if row.get('Item Name') == item_name:
                try:
                    current_day_val = float(row.get(day_name, 0) or 0)
                except (ValueError, TypeError):
                    current_day_val = 0.0
                row[day_name] = str(max(0.0, current_day_val - old_qty))
                break

    save_data(data)
    save_batches(batches)

    logs.pop(idx)
    save_consumption_log(logs)
    log_audit("Delete Consumption Entry", item_name, f"Removed {old_qty:g} logged on {entry_date}")
    return redirect(url_for('consumption_log_view', success=f"Entry for {item_name} deleted and stock restored."))

TREND_CHART_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Consumption Trend Chart - Pathology Reagent Tracker</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js"></script>
    <style>
        body { background-color: #f4f6f9; }
        #itemChecklist { max-height: 260px; overflow-y: auto; }
        #chartContainer { width: 100%; background: white; border-radius: 6px; padding: 20px; }
        #chartContainer canvas { max-width: 100%; }
        body.dark-mode #chartContainer { background: #23262e; }
    </style>
    <style>""" + POLISH_CSS + DARK_MODE_CSS + """</style>
</head>
<body>
<div class="container-fluid py-4">
    <a href="/" class="btn btn-sm btn-outline-secondary mb-3">&larr; Back to Tracker</a>
    <h4 class="mb-3">📈 Consumption Trend Chart</h4>

    <div class="row g-3 mb-3">
        <div class="col-lg-3">
            <div class="card">
                <div class="card-body">
                    <label class="form-label fw-bold">Items / Reagents</label>
                    <input type="text" id="itemSearchBox" class="form-control form-control-sm mb-2" placeholder="Search items..." onkeyup="filterItemChecklist()">
                    <div id="itemChecklist" class="border rounded p-2">
                        {% for item in items %}
                        <div class="form-check item-check-row">
                            <input class="form-check-input trend-item-check" type="checkbox" value="{{ item }}" id="trendItem_{{ loop.index }}">
                            <label class="form-check-label small" for="trendItem_{{ loop.index }}">{{ item }}</label>
                        </div>
                        {% endfor %}
                    </div>
                </div>
            </div>
        </div>
        <div class="col-lg-9">
            <div class="card">
                <div class="card-body">
                    <div class="row g-3">
                        <div class="col-md-4">
                            <label class="form-label fw-bold d-block">Chart Type</label>
                            <div class="btn-group" role="group">
                                <input type="radio" class="btn-check" name="chartType" id="chartTypeBar" value="bar" checked onchange="renderChart()">
                                <label class="btn btn-outline-primary btn-sm" for="chartTypeBar">Bar Chart</label>
                                <input type="radio" class="btn-check" name="chartType" id="chartTypeLine" value="line" onchange="renderChart()">
                                <label class="btn btn-outline-primary btn-sm" for="chartTypeLine">Line Chart</label>
                            </div>
                        </div>
                        <div class="col-md-4">
                            <label class="form-label fw-bold d-block">Time Range</label>
                            <select id="granularitySelect" class="form-select form-select-sm" onchange="toggleCustomRange()">
                                <option value="daily">Daily (last 30 days)</option>
                                <option value="weekly">Weekly (last 12 weeks)</option>
                                <option value="monthly">Monthly (last 12 months)</option>
                                <option value="custom">Custom Range</option>
                            </select>
                        </div>
                        <div class="col-md-4" id="customRangeInputs" style="display: none;">
                            <label class="form-label fw-bold d-block">Custom Dates</label>
                            <div class="d-flex gap-1">
                                <input type="date" id="trendStartDate" class="form-control form-control-sm">
                                <input type="date" id="trendEndDate" class="form-control form-control-sm">
                            </div>
                        </div>
                    </div>
                    <div class="mt-3">
                        <button class="btn btn-primary btn-sm" onclick="renderChart()">📊 Generate Chart</button>
                        <button class="btn btn-outline-danger btn-sm" onclick="exportChartPdf()">📥 Export as PDF</button>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <div id="chartMessage" class="alert alert-info" style="display: none;"></div>

    <div id="chartContainer" style="display: none;">
        <h5 class="text-center" id="chartTitleDisplay">Consumption Trend</h5>
        <div style="position: relative; height: 380px; width: 100%;">
            <canvas id="trendCanvas"></canvas>
        </div>
    </div>
</div>

<script>
    let trendChart = null;

    function filterItemChecklist() {
        let term = document.getElementById("itemSearchBox").value.toLowerCase();
        document.querySelectorAll('.item-check-row').forEach(function(row) {
            let label = row.querySelector('label').textContent.toLowerCase();
            row.style.display = label.includes(term) ? '' : 'none';
        });
    }

    function toggleCustomRange() {
        let isCustom = document.getElementById("granularitySelect").value === 'custom';
        document.getElementById("customRangeInputs").style.display = isCustom ? 'block' : 'none';
    }

    function renderChart() {
        let selectedItems = [...document.querySelectorAll('.trend-item-check:checked')].map(cb => cb.value);
        let msgBox = document.getElementById("chartMessage");
        let chartBox = document.getElementById("chartContainer");

        if (selectedItems.length === 0) {
            msgBox.textContent = "Select at least one item to see its consumption trend.";
            msgBox.style.display = 'block';
            chartBox.style.display = 'none';
            return;
        }

        let granularity = document.getElementById("granularitySelect").value;
        let params = new URLSearchParams();
        selectedItems.forEach(i => params.append('items', i));
        params.append('granularity', granularity);
        if (granularity === 'custom') {
            let startDate = document.getElementById("trendStartDate").value;
            let endDate = document.getElementById("trendEndDate").value;
            if (!startDate || !endDate) {
                msgBox.textContent = "Select both a start and end date for a custom range.";
                msgBox.style.display = 'block';
                chartBox.style.display = 'none';
                return;
            }
            params.append('start_date', startDate);
            params.append('end_date', endDate);
        }

        msgBox.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span>Loading chart data...';
        msgBox.style.display = 'block';
        chartBox.style.display = 'none';

        fetch('/consumption_trend_data?' + params.toString())
            .then(res => res.json())
            .then(data => {
                if (data.error) {
                    msgBox.textContent = data.error;
                    msgBox.style.display = 'block';
                    chartBox.style.display = 'none';
                    return;
                }
                msgBox.style.display = 'none';
                chartBox.style.display = 'block';
                drawChart(data);
            });
    }

    function drawChart(data) {
        let chartType = document.querySelector('input[name="chartType"]:checked').value;
        let ctx = document.getElementById("trendCanvas").getContext('2d');
        if (trendChart) { trendChart.destroy(); }

        let palette = ['#0f6d5c', '#e74c3c', '#2980b9', '#f39c12', '#8e44ad', '#16a085', '#c0392b', '#d35400'];
        let datasets = data.datasets.map((ds, i) => ({
            label: ds.label,
            data: ds.data,
            backgroundColor: chartType === 'bar' ? palette[i % palette.length] : 'transparent',
            borderColor: palette[i % palette.length],
            borderWidth: 2,
            fill: false,
            tension: 0.25,
        }));

        document.getElementById("chartTitleDisplay").textContent =
            "Consumption Trend — " + document.getElementById("granularitySelect").selectedOptions[0].textContent;

        trendChart = new Chart(ctx, {
            type: chartType,
            data: { labels: data.labels, datasets: datasets },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { labels: { font: { weight: 'bold' } } },
                    datalabels: {
                        color: chartType === 'bar' ? '#ffffff' : '#1a1a1a',
                        font: { weight: 'bold', size: 12 },
                        anchor: chartType === 'bar' ? 'end' : 'end',
                        align: chartType === 'bar' ? 'start' : 'top',
                        formatter: function(value) {
                            if (!value || value <= 0) return '';
                            // Show whole numbers cleanly (5, not 5.0); keep real fractions (2.5)
                            return Number.isInteger(value) ? value : parseFloat(value.toFixed(2));
                        }
                    }
                },
                scales: {
                    x: { ticks: { font: { weight: 'bold' } } },
                    y: { beginAtZero: true, ticks: { font: { weight: 'bold' }, precision: 0 } }
                }
            },
            plugins: [ChartDataLabels]
        });
    }

    function exportChartPdf() {
        if (!trendChart) {
            alert("Generate a chart first before exporting.");
            return;
        }
        let imgData = trendChart.toBase64Image('image/png', 1.0);
        let { jsPDF } = window.jspdf;
        let pdf = new jsPDF('landscape', 'pt', 'a4');
        let pageWidth = pdf.internal.pageSize.getWidth();
        let pageHeight = pdf.internal.pageSize.getHeight();

        pdf.setFontSize(16);
        pdf.text("Pathology Department - Consumption Trend Chart", pageWidth / 2, 30, { align: 'center' });
        pdf.setFontSize(10);
        pdf.text(document.getElementById("chartTitleDisplay").textContent + "  |  Generated: " + new Date().toLocaleString(), pageWidth / 2, 48, { align: 'center' });

        let imgWidth = pageWidth - 60;
        let imgHeight = imgWidth * (trendChart.height / trendChart.width);
        if (imgHeight > pageHeight - 90) {
            imgHeight = pageHeight - 90;
            imgWidth = imgHeight * (trendChart.width / trendChart.height);
        }
        let x = (pageWidth - imgWidth) / 2;
        pdf.addImage(imgData, 'PNG', x, 65, imgWidth, imgHeight);
        pdf.save('consumption_trend_' + new Date().toISOString().slice(0,10) + '.pdf');
    }

    toggleCustomRange();
</script>
</body>
</html>
""" + DARK_MODE_RESTORE_SCRIPT

@app.route('/consumption_trend')
def consumption_trend_page():
    items = sorted(set(i.get('Item Name', '') for i in load_data() if i.get('Item Name') and not i.get('Hidden')))
    return render_template_string(TREND_CHART_TEMPLATE, items=items)

@app.route('/consumption_trend_data')
def consumption_trend_data():
    selected_items = request.args.getlist('items')
    granularity = request.args.get('granularity', 'daily')
    custom_start = request.args.get('start_date', '')
    custom_end = request.args.get('end_date', '')

    if not selected_items:
        return jsonify({"error": "Select at least one item."}), 400

    today = datetime.now().date()
    bucket_mode = 'day'

    if granularity == 'daily':
        range_start = today - timedelta(days=29)
        range_end = today
        bucket_mode = 'day'
    elif granularity == 'weekly':
        this_monday = today - timedelta(days=today.weekday())
        range_start = this_monday - timedelta(weeks=11)
        range_end = today
        bucket_mode = 'week'
    elif granularity == 'monthly':
        year = today.year
        month = today.month - 11
        while month <= 0:
            month += 12
            year -= 1
        range_start = datetime(year, month, 1).date()
        range_end = today
        bucket_mode = 'month'
    elif granularity == 'custom':
        if not custom_start or not custom_end:
            return jsonify({"error": "Select both a start and end date for the custom range."}), 400
        try:
            range_start = datetime.strptime(custom_start, '%Y-%m-%d').date()
            range_end = datetime.strptime(custom_end, '%Y-%m-%d').date()
        except ValueError:
            return jsonify({"error": "Invalid date format."}), 400
        if range_start > range_end:
            return jsonify({"error": "Start date must be on or before the end date."}), 400
        bucket_mode = 'day' if (range_end - range_start).days <= 60 else 'week'
    else:
        return jsonify({"error": "Invalid time range option."}), 400

    # Build ordered bucket labels aligned to the chosen granularity
    buckets = []
    if bucket_mode == 'day':
        d = range_start
        while d <= range_end:
            buckets.append({"label": d.strftime('%d %b'), "start": d, "end": d})
            d += timedelta(days=1)
    elif bucket_mode == 'week':
        aligned_start = range_start - timedelta(days=range_start.weekday())
        d = aligned_start
        while d <= range_end:
            week_end = d + timedelta(days=6)
            buckets.append({"label": d.strftime('%d %b'), "start": d, "end": week_end})
            d += timedelta(days=7)
    elif bucket_mode == 'month':
        d = range_start.replace(day=1)
        while d <= range_end:
            next_month = datetime(d.year + (1 if d.month == 12 else 0), 1 if d.month == 12 else d.month + 1, 1).date()
            buckets.append({"label": d.strftime('%b %Y'), "start": d, "end": next_month - timedelta(days=1)})
            d = next_month

    if not buckets:
        return jsonify({"error": "No date range to display."}), 400

    bucket_start_date = buckets[0]["start"]
    item_set = set(selected_items)
    per_item = {item: [0.0] * len(buckets) for item in selected_items}

    for log in load_consumption_log():
        item_name = log.get('Item Name')
        if item_name not in item_set:
            continue
        log_date_str = str(log.get('Date', '')).split('T')[0]
        if not log_date_str:
            continue
        try:
            log_date = datetime.strptime(log_date_str, '%Y-%m-%d').date()
        except ValueError:
            continue
        if log_date < bucket_start_date or log_date > buckets[-1]["end"]:
            continue
        try:
            qty = float(log.get('Qty Consumed', 0) or 0)
        except (ValueError, TypeError):
            qty = 0.0

        if bucket_mode == 'day':
            idx = (log_date - bucket_start_date).days
        elif bucket_mode == 'week':
            idx = (log_date - bucket_start_date).days // 7
        else:  # month
            idx = (log_date.year - bucket_start_date.year) * 12 + (log_date.month - bucket_start_date.month)

        if 0 <= idx < len(buckets):
            per_item[item_name][idx] += qty

    return jsonify({
        "labels": [b["label"] for b in buckets],
        "datasets": [{"label": item, "data": per_item[item]} for item in selected_items],
        "bucket_mode": bucket_mode
    })

@app.route('/week_view')
def week_view():
    history = load_history()
    week_starts = sorted(set(str(h.get('Week_Start', '')) for h in history if h.get('Week_Start')), reverse=True)

    available_weeks = []
    for ws in week_starts:
        try:
            start_date = datetime.strptime(ws, '%Y-%m-%d')
            end_date = start_date + timedelta(days=5)
            label = f"{format_date_with_suffix(start_date)} to {format_date_with_suffix(end_date)}"
        except Exception:
            label = ws
        available_weeks.append({"start": ws, "label": label})

    selected_week = request.args.get('week', week_starts[0] if week_starts else None)
    rows = [h for h in history if str(h.get('Week_Start', '')) == selected_week] if selected_week else []
    rows.sort(key=lambda r: (str(r.get('Department', '')), str(r.get('Item Name', ''))))

    return render_template_string(WEEK_VIEW_TEMPLATE, available_weeks=available_weeks, selected_week=selected_week, rows=rows)

@app.route('/manage_inventory')
def manage_inventory():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage inventory."))
    items = load_data()
    items.sort(key=lambda i: (bool(i.get('Hidden')), str(i.get('Item Name', '')).lower()))
    return render_template_string(MANAGE_INVENTORY_TEMPLATE, items=items)

INVENTORY_LIST_COLUMNS = ["Department", "Item Name", "Batch No.", "Qty in Batch", "Total Qty", "Expiry", "Status"]

def compute_inventory_list_rows():
    items = load_data()
    items.sort(key=lambda i: (bool(i.get('Hidden')), str(i.get('Item Name', '')).lower()))
    batches = load_batches()
    rows = []
    for item in items:
        item_name = str(item.get('Item Name', ''))
        dept = str(item.get('Department', ''))
        status = "Hidden" if item.get('Hidden') else "Active"
        total_qty = item.get('Total Qty')
        total_qty_str = str(total_qty) if total_qty not in ('', None) else '-'

        item_batches = [b for b in batches if b.get('Item Name') == item_name and to_number(b.get('Qty Remaining', 0)) > 0]
        item_batches.sort(key=_batch_sort_key)

        if not item_batches:
            # No batch records — keep a single summary row so the item
            # still appears (with its own expiry, if any).
            rows.append([
                dept, item_name, '-', '-', total_qty_str,
                str(item.get('Expiry Date', '') or '-'), status,
            ])
        else:
            # One row per batch, each with its own batch no., quantity,
            # and expiry. Total Qty (the item's combined total) is
            # repeated on each of the item's rows for reference.
            for b in item_batches:
                qty_remaining = to_number(b.get('Qty Remaining', 0))
                rows.append([
                    dept, item_name,
                    b.get('Batch No.', '') or '(no batch no.)',
                    f"{qty_remaining:g}",
                    total_qty_str,
                    b.get('Expiry Date', '') or '-',
                    status,
                ])
    return rows

BATCH_BREAKDOWN_COLUMNS = ["Department", "Item Name", "Batch No.", "Expiry Date", "Qty Remaining", "Item Total Qty"]

def compute_batch_breakdown_rows(departments=None):
    items = [i for i in load_data() if not i.get('Hidden')]
    items.sort(key=lambda i: str(i.get('Item Name', '')).lower())
    batches = load_batches()

    rows = []
    for item in items:
        dept = str(item.get('Department', ''))
        if departments and dept.strip().upper() not in departments:
            continue
        item_name = item.get('Item Name', '')
        total_qty = item.get('Total Qty')
        total_qty_str = str(total_qty) if total_qty not in ('', None) else '-'

        item_batches = [b for b in batches if b.get('Item Name') == item_name and to_number(b.get('Qty Remaining', 0)) > 0]
        item_batches.sort(key=_batch_sort_key)

        if not item_batches:
            rows.append([dept, item_name, '-', '-', '-', total_qty_str])
        else:
            for b in item_batches:
                qty_remaining = to_number(b.get('Qty Remaining', 0))
                rows.append([
                    dept, item_name,
                    b.get('Batch No.', '') or '(no batch no.)',
                    b.get('Expiry Date', '') or '-',
                    f"{qty_remaining:g}",
                    total_qty_str,
                ])
    return rows

@app.route('/export/inventory_list')
def export_inventory_list():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage inventory."))
    rows = compute_inventory_list_rows()
    log_audit("Generate Inventory List (PDF)")
    distinct_items = len({(r[0], r[1]) for r in rows})
    meta_line = f"<b>Generated:</b> {datetime.now().strftime('%d %b %Y %H:%M')} &nbsp;|&nbsp; <b>Total Items:</b> {distinct_items} &nbsp;|&nbsp; <b>Rows (incl. per-batch):</b> {len(rows)}"
    return build_pdf_response(
        "Pathology Department - Full Inventory List", meta_line, INVENTORY_LIST_COLUMNS, rows,
        [70, 150, 90, 55, 55, 65, 45], f"inventory_list_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    )

@app.route('/export/inventory_list_excel')
def export_inventory_list_excel():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage inventory."))
    rows = compute_inventory_list_rows()
    log_audit("Generate Inventory List (Excel)")
    return build_excel_response(INVENTORY_LIST_COLUMNS, rows, f"inventory_list_{datetime.now().strftime('%Y-%m-%d')}.xlsx")

@app.route('/batch_breakdown/preview', methods=['POST'])
def batch_breakdown_preview():
    departments = [d.strip().upper() for d in request.form.getlist('departments') if d.strip()]
    rows = compute_batch_breakdown_rows(departments or None)
    meta_line = f"<b>Generated:</b> {datetime.now().strftime('%d %b %Y %H:%M')}"
    if departments:
        meta_line += f" &nbsp;|&nbsp; <b>Dept:</b> {', '.join(departments)}"
    hidden_fields = {'departments': request.form.getlist('departments')}
    return render_template_string(
        RESULTS_TEMPLATE, title="Batch-wise Stock Report",
        meta_line=meta_line, columns=BATCH_BREAKDOWN_COLUMNS, rows=rows, hidden_fields=hidden_fields,
        pdf_action=url_for('export_batch_breakdown'), excel_action=url_for('export_batch_breakdown_excel')
    )

@app.route('/export/batch_breakdown', methods=['POST'])
def export_batch_breakdown():
    departments = [d.strip().upper() for d in request.form.getlist('departments') if d.strip()]
    rows = compute_batch_breakdown_rows(departments or None)
    log_audit("Generate Batch-wise Stock Report (PDF)")
    meta_line = f"Generated: {datetime.now().strftime('%d %b %Y %H:%M')}"
    if departments:
        meta_line += f" | Dept: {', '.join(departments)}"
    return build_pdf_response(
        "Pathology Department - Batch-wise Stock Report", meta_line, BATCH_BREAKDOWN_COLUMNS, rows,
        [65, 155, 75, 65, 65, 60], f"batch_breakdown_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    )

@app.route('/export/batch_breakdown_excel', methods=['POST'])
def export_batch_breakdown_excel():
    departments = [d.strip().upper() for d in request.form.getlist('departments') if d.strip()]
    rows = compute_batch_breakdown_rows(departments or None)
    log_audit("Generate Batch-wise Stock Report (Excel)")
    return build_excel_response(BATCH_BREAKDOWN_COLUMNS, rows, f"batch_breakdown_{datetime.now().strftime('%Y-%m-%d')}.xlsx")

@app.route('/manage_inventory/confirm', methods=['POST'])
def manage_inventory_confirm():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage inventory."))
    action = request.form.get('action')
    item_names = request.form.getlist('item_names')
    if action not in ('delete', 'hide', 'unhide') or not item_names:
        return redirect(url_for('manage_inventory', error="Select at least one item and an action."))
    return render_template_string(MANAGE_INVENTORY_CONFIRM_TEMPLATE, action=action, item_names=item_names)

@app.route('/manage_inventory/execute', methods=['POST'])
@serialized_write
def manage_inventory_execute():
    if not session.get('is_admin'):
        return redirect(url_for('index', error="Only admin accounts can manage inventory."))
    action = request.form.get('action')
    item_names = request.form.getlist('item_names')

    if action == 'delete' and request.form.get('confirm_text', '').strip().upper() != 'DELETE':
        return redirect(url_for('manage_inventory', error="Deletion cancelled — confirmation text did not match."))
    if action not in ('delete', 'hide', 'unhide') or not item_names:
        return redirect(url_for('manage_inventory', error="Nothing was changed — no valid items or action selected."))

    data = load_data()
    name_set = set(item_names)

    if action == 'delete':
        new_data = [row for row in data if row.get('Item Name') not in name_set]
        removed = len(data) - len(new_data)
        save_data(new_data)

        # A permanently-deleted item's batch and receipt records must be
        # removed too. If they were left behind, they'd sit orphaned under
        # the old name — and if an item with the same name were ever added
        # again later, recompute_item_from_batches would silently pull that
        # old stock back in, resurrecting quantities that were meant to be
        # gone. Consumption-log and audit history are intentionally kept as
        # a permanent record of what happened.
        batches = load_batches()
        new_batches = [b for b in batches if b.get('Item Name') not in name_set]
        if len(new_batches) != len(batches):
            save_batches(new_batches)
        receipts = load_receipts()
        new_receipts = [r for r in receipts if r.get('Item Name') not in name_set]
        if len(new_receipts) != len(receipts):
            save_receipts(new_receipts)

        for name in item_names:
            log_audit("Delete Item", name)
        return redirect(url_for('manage_inventory', success=f"Deleted {removed} item(s)."))
    else:
        hide_value = (action == 'hide')
        changed = 0
        for row in data:
            if row.get('Item Name') in name_set:
                row['Hidden'] = hide_value
                changed += 1
        save_data(data)
        for name in item_names:
            log_audit("Mark Not In Use" if hide_value else "Restore Item (Mark In Use)", name)
        verb = "marked Not In Use" if hide_value else "restored"
        return redirect(url_for('manage_inventory', success=f"{changed} item(s) {verb}."))

@app.route('/add_item', methods=['POST'])
@serialized_write
def add_item():
    dept_select = request.form.get('department_select')
    dept_new = request.form.get('department_new', '').strip()
    department = dept_new.upper() if dept_select == 'NEW' and dept_new else dept_select

    type_select = request.form.get('type_select')
    type_new = request.form.get('type_new', '').strip()
    item_type = type_new.upper() if type_select == 'NEW' and type_new else type_select

    item_name = request.form.get('item_name', '').strip()
    ledger_no = request.form.get('ledger_no', '')
    register_no = request.form.get('register_no', '')
    batch_no = sanitize_batch_no(request.form.get('batch_no', ''))
    min_qty = request.form.get('min_qty', '10')
    total_qty = request.form.get('total_qty', '0')
    expiry_date = request.form.get('expiry_date', '')

    min_ok, min_qty = parse_nonneg_number(min_qty)
    qty_ok, total_qty = parse_nonneg_number(total_qty)
    if not item_name or not min_ok or not qty_ok:
        return redirect(url_for('index', error="Could not add item — please check that quantities are valid numbers (0 or more)."))

    data = load_data()
    for row in data:
        if row.get('Item Name').lower() == item_name.lower():
            return redirect(url_for('index', error=f"An item named '{item_name}' already exists."))

    current_date = datetime.now()
    current_monday = current_date - timedelta(days=current_date.weekday())
    
    new_row = {
        "Department": department,
        "Type": item_type,
        "Item Name": item_name,
        "Ledger No.": ledger_no,
        "Total Qty": total_qty,
        "Register No.": register_no,
        "Min Qty": min_qty,
        "Expiry Date": expiry_date,
        "Batch No.": batch_no,
        "Hidden": False,
        "Monday": "", "Tuesday": "", "Wednesday": "", "Thursday": "", "Friday": "", "Saturday": "",
        "Last_Reset_Week": current_monday.strftime("%Y-%m-%d"),
        "Balance": ""
    }
    data.append(new_row)

    # An item's Total Qty is normally derived entirely from its batch
    # records (see recompute_item_from_batches) — any starting quantity
    # entered here needs its own batch record too, or the very next
    # consumption/receipt activity for this item would recompute Total
    # Qty from batches alone, find none backing this starting amount,
    # and silently zero it out.
    qty_num = float(total_qty) if total_qty else 0.0
    if qty_num > 0:
        batches = load_batches()
        batches.append({
            "Item Name": item_name, "Batch No.": batch_no, "Received Date": current_date.strftime("%Y-%m-%d"),
            "Expiry Date": expiry_date, "Ref No": "(initial stock at item creation)",
            "Qty Received": qty_num, "Qty Remaining": qty_num,
        })
        recompute_item_from_batches(item_name, data, batches)
        save_batches(batches)

    save_data(data)
    log_audit("Add Item", item_name, f"Total Qty: {total_qty}, Min Qty: {min_qty}")
    return redirect(url_for('index'))

@app.route('/update_ledger', methods=['POST'])
@serialized_write
def update_ledger():
    item_name = request.form.get('item_name')
    ledger_no = request.form.get('ledger_no')
    data = load_data()
    for row in data:
        if row.get('Item Name') == item_name:
            row['Ledger No.'] = ledger_no
            break
    save_data(data)
    return redirect(url_for('index'))

@app.route('/update_register', methods=['POST'])
@serialized_write
def update_register():
    item_name = request.form.get('item_name')
    register_no = request.form.get('register_no')
    data = load_data()
    for row in data:
        if row.get('Item Name') == item_name:
            row['Register No.'] = register_no
            break
    save_data(data)
    return redirect(url_for('index'))

@app.route('/add_stock_receipt', methods=['POST'])
@serialized_write
def add_stock_receipt():
    item_name = request.form.get('item_name')
    entry_type = request.form.get('entry_type')
    ref_no = request.form.get('ref_no')
    receipt_date = request.form.get('receipt_date')
    expiry_date = request.form.get('expiry_date')
    batch_no = sanitize_batch_no(request.form.get('batch_no', ''))

    known_items = {i.get('Item Name') for i in load_data()}
    if item_name not in known_items:
        return redirect(url_for('index', error=f"Stock not added — '{item_name}' doesn't match any item on record. Check for a typo, or add it as a new item first."))

    qty_ok, qty_added_str = parse_nonneg_number(request.form.get('qty_added', '0'), allow_blank=False)
    if not qty_ok:
        return redirect(url_for('index', error="Stock not added — quantity must be a number 0 or greater."))
    qty_added = float(qty_added_str)

    # Every stock receipt creates its own batch record, tracked
    # separately even if this item already has stock from other batches.
    # Total Qty / Expiry Date / Batch No. on the item row are then
    # recalculated from all of its batches combined.
    batches = load_batches()
    batches.append({
        "Item Name": item_name,
        "Batch No.": batch_no,
        "Received Date": receipt_date,
        "Expiry Date": expiry_date,
        "Ref No": ref_no,
        "Qty Received": qty_added,
        "Qty Remaining": qty_added,
    })

    data = load_data()
    recompute_item_from_batches(item_name, data, batches)
    save_data(data)
    save_batches(batches)

    receipts = load_receipts()
    receipts.append({
        "Date": receipt_date,
        "Item Name": item_name,
        "Type": entry_type,
        "Ref No": ref_no,
        "Batch No": batch_no,
        "Qty Added": qty_added,
        "Expiry Date": expiry_date
    })
    save_receipts(receipts)
    new_index = len(receipts) - 1
    log_audit("Add Stock Receipt", item_name, f"{entry_type} #{ref_no}, Batch: {batch_no or 'N/A'}, Qty: {qty_added}, Date: {receipt_date}")
    return redirect(url_for('index', stock_saved='1', stock_index=new_index))

@app.route('/add_stock_receipt_bulk', methods=['POST'])
@serialized_write
def add_stock_receipt_bulk():
    receipt_date = request.form.get('receipt_date', '').strip()
    entry_type = request.form.get('entry_type', '').strip()
    ref_no = request.form.get('ref_no', '').strip()

    if not receipt_date or not ref_no:
        return redirect(url_for('index', error="Bulk entry not saved — date and Ref/Challan No. are required."))

    item_names = request.form.getlist('item_name[]')
    batch_nos = request.form.getlist('batch_no[]')
    qtys = request.form.getlist('qty_added[]')
    expiry_dates = request.form.getlist('expiry_date[]')
    known_items = {i.get('Item Name') for i in load_data()}

    # Validate every filled-in row before saving anything, so a mistake
    # partway down the list doesn't leave a half-saved delivery behind.
    rows_to_save = []
    for i in range(len(item_names)):
        item_name = item_names[i].strip() if i < len(item_names) else ''
        if not item_name:
            continue  # a blank row (operator added more rows than needed) is fine, just skip it
        if item_name not in known_items:
            return redirect(url_for('index', error=f"Bulk entry not saved — '{item_name}' doesn't match any item on record. Check for a typo, or add it as a new item first."))
        batch_no = sanitize_batch_no(batch_nos[i]) if i < len(batch_nos) else ''
        expiry_date = expiry_dates[i].strip() if i < len(expiry_dates) else ''
        qty_raw = qtys[i].strip() if i < len(qtys) else ''

        qty_ok, qty_str = parse_nonneg_number(qty_raw, allow_blank=False)
        if not qty_ok:
            return redirect(url_for('index', error=f"Bulk entry not saved — '{item_name}' needs a valid quantity (0 or more)."))
        rows_to_save.append({
            "item_name": item_name, "batch_no": batch_no,
            "expiry_date": expiry_date, "qty_added": float(qty_str)
        })

    if not rows_to_save:
        return redirect(url_for('index', error="Bulk entry not saved — add at least one item."))

    data = load_data()
    batches = load_batches()
    receipts = load_receipts()
    saved_item_names = []

    for row in rows_to_save:
        batches.append({
            "Item Name": row["item_name"], "Batch No.": row["batch_no"], "Received Date": receipt_date,
            "Expiry Date": row["expiry_date"], "Ref No": ref_no, "Qty Received": row["qty_added"], "Qty Remaining": row["qty_added"],
        })
        recompute_item_from_batches(row["item_name"], data, batches)
        receipts.append({
            "Date": receipt_date, "Item Name": row["item_name"], "Type": entry_type, "Ref No": ref_no,
            "Batch No": row["batch_no"], "Qty Added": row["qty_added"], "Expiry Date": row["expiry_date"]
        })
        saved_item_names.append(row["item_name"])

    save_data(data)
    save_batches(batches)
    save_receipts(receipts)
    log_audit("Bulk Add Stock Receipt", details=f"{entry_type} #{ref_no}, {len(rows_to_save)} item(s): {', '.join(saved_item_names)}, Date: {receipt_date}")

    bulk_start_index = len(receipts) - len(rows_to_save)
    return redirect(url_for('index', bulk_saved='1', bulk_start_index=bulk_start_index, bulk_count=len(rows_to_save)))

@app.route('/add_consumption', methods=['POST'])
@serialized_write
def add_consumption():
    item_name = request.form.get('item_name')
    day = request.form.get('day_of_week')
    qty = request.form.get('qty_consumed')
    preferred_batch = request.form.get('manual_batch', '').strip() or None

    qty_ok, qty = parse_nonneg_number(qty, allow_blank=False)
    if not qty_ok or day not in DAYS_LIST:
        search_term = request.form.get('search_term', '').strip()
        return redirect(url_for('index', error="Consumption not saved — quantity must be a number 0 or greater.", search=search_term or None))
    additional_qty = float(qty) if qty else 0.0

    data = load_data()
    item_dept = ""
    item_ledger = ""
    item_register = ""
    old_qty = 0.0
    for row in data:
        if row.get('Item Name') == item_name:
            try:
                old_qty = float(row.get(day, 0) or 0)
            except (ValueError, TypeError):
                old_qty = 0.0
            # The amount submitted is ADDED on top of whatever's already
            # logged for this day, not a replacement — so logging
            # consumption for the same item twice in one day accumulates
            # correctly instead of the second entry overwriting the first.
            new_qty = old_qty + additional_qty
            row[day] = str(new_qty)
            item_dept = row.get('Department', '')
            item_ledger = row.get('Ledger No.', '')
            item_register = row.get('Register No.', '')
            break

    batch_note = ""
    if additional_qty > 0:
        batches = load_batches()
        used, shortfall = deduct_stock_fefo(item_name, batches, additional_qty, preferred_batch_no=preferred_batch)
        recompute_item_from_batches(item_name, data, batches)
        save_batches(batches)
        if used:
            batch_note = ", ".join(f"{b}:{q:g}" for b, q in used)
        if shortfall > 0:
            batch_note += (", " if batch_note else "") + f"[{shortfall:g} short of recorded batch stock]"

    save_data(data)
    log_audit("Log Consumption", item_name, f"+{additional_qty:g} on {day}" + (f" (from batch: {batch_note})" if batch_note else "") + (f" [operator chose batch {preferred_batch}]" if preferred_batch else ""))

    current_date = datetime.now()
    current_monday = current_date - timedelta(days=current_date.weekday())
    day_indices = {"Monday": 0, "Tuesday": 1, "Wednesday": 2, "Thursday": 3, "Friday": 4, "Saturday": 5}
    target_date = current_monday + timedelta(days=day_indices.get(day, 0))

    consumption_logs = load_consumption_log()
    consumption_logs.append({
        "Date": target_date.strftime("%Y-%m-%d"),
        "Department": item_dept,
        "Item Name": item_name,
        "Ledger No.": item_ledger,
        "Register No.": item_register,
        "Qty Consumed": additional_qty,
        "Day": day,
        "Batch No.": batch_note
    })
    save_consumption_log(consumption_logs)

    search_term = request.form.get('search_term', '').strip()
    if search_term:
        return redirect(url_for('index', search=search_term, saved=item_name))
    return redirect(url_for('index'))

@app.route('/edit_item', methods=['POST'])
@serialized_write
def edit_item():
    orig_name = request.form.get('original_item_name')
    total_qty = request.form.get('total_qty')
    min_qty = request.form.get('min_qty')

    qty_ok, total_qty = parse_nonneg_number(total_qty)
    min_ok, min_qty = parse_nonneg_number(min_qty)
    if not qty_ok or not min_ok:
        return redirect(url_for('index', error="Changes not saved — quantities must be numbers 0 or greater."))

    data = load_data()
    new_name = request.form.get('item_name')
    for row in data:
        if row.get('Item Name') == orig_name:
            row['Department'] = request.form.get('department')
            row['Type'] = request.form.get('type')
            row['Item Name'] = new_name
            row['Ledger No.'] = request.form.get('ledger_no')
            row['Min Qty'] = min_qty
            row['Register No.'] = request.form.get('register_no')
            break

    # Total Qty, Expiry Date, and Batch No. are derived from actual batch
    # records (see recompute_item_from_batches) — they can't just be
    # overwritten here, or the very next consumption/receipt for this
    # item would recalculate them from batches alone and silently revert
    # whatever was typed in this form. If the item has no batch yet, a
    # typed starting quantity gets one created for it (same as when
    # adding a new item); if batches already exist, the real batch data
    # wins and this form's quantity/expiry/batch fields are ignored.
    batches = load_batches()

    # If the item was renamed, its existing batches (and receipt history,
    # for an accurate audit trail) need to move to the new name first —
    # otherwise they'd be silently orphaned under the old name, and the
    # renamed item would look like it has zero stock even though the
    # real batches still exist, just invisibly tagged with the old name.
    if new_name and new_name != orig_name:
        for b in batches:
            if b.get('Item Name') == orig_name:
                b['Item Name'] = new_name
        receipts = load_receipts()
        receipts_changed = False
        for r in receipts:
            if r.get('Item Name') == orig_name:
                r['Item Name'] = new_name
                receipts_changed = True
        if receipts_changed:
            save_receipts(receipts)

    has_active_batch = any(
        b.get('Item Name') == new_name and to_number(b.get('Qty Remaining', 0)) > 0
        for b in batches
    )
    qty_num = float(total_qty) if total_qty else 0.0
    if not has_active_batch and qty_num > 0:
        batches.append({
            "Item Name": new_name, "Batch No.": sanitize_batch_no(request.form.get('batch_no', '')),
            "Received Date": datetime.now().strftime("%Y-%m-%d"),
            "Expiry Date": request.form.get('expiry_date', ''),
            "Ref No": "(starting stock set via item edit)",
            "Qty Received": qty_num, "Qty Remaining": qty_num,
        })
    recompute_item_from_batches(new_name, data, batches)
    save_batches(batches)

    save_data(data)
    log_audit("Edit Item", orig_name, f"Total Qty: {total_qty}, Min Qty: {min_qty}")
    return redirect(url_for('index'))

def parse_and_compute_consumption_report(form):
    report_period = form.get('report_period')
    today = datetime.now().date()

    if report_period == 'today':
        start_date = today
        end_date = today
    elif report_period == 'current_week':
        start_date = today - timedelta(days=today.weekday())
        end_date = start_date + timedelta(days=6)
    elif report_period == 'previous_week':
        this_monday = today - timedelta(days=today.weekday())
        start_date = this_monday - timedelta(days=7)
        end_date = this_monday - timedelta(days=1)
    elif report_period == 'current_month':
        start_date = today.replace(day=1)
        end_date = today
    elif report_period == 'previous_month':
        first_of_this_month = today.replace(day=1)
        end_date = first_of_this_month - timedelta(days=1)
        start_date = end_date.replace(day=1)
    elif report_period == 'custom':
        start_raw = form.get('start_date', '')
        end_raw = form.get('end_date', '')
        if not start_raw or not end_raw:
            return "Select both a start and end date for the custom range.", None, None
        try:
            start_date = datetime.strptime(start_raw, '%Y-%m-%d').date()
            end_date = datetime.strptime(end_raw, '%Y-%m-%d').date()
        except ValueError:
            return "Invalid date format for the custom range.", None, None
        if start_date > end_date:
            return "Start date must be on or before the end date.", None, None
    else:
        start_date = today
        end_date = today

    selected_departments = [d.strip().upper() for d in form.getlist('departments') if d.strip()]

    logs = load_consumption_log()
    aggregated = {}
    for log in logs:
        log_date_str = log.get("Date")
        if not log_date_str:
            continue
        try:
            log_date = datetime.strptime(str(log_date_str).split('T')[0], '%Y-%m-%d').date()
        except Exception:
            continue
        if selected_departments and str(log.get("Department", "")).strip().upper() not in selected_departments:
            continue
        if start_date <= log_date <= end_date:
            item_name = log.get("Item Name", "Unknown")
            if item_name not in aggregated:
                aggregated[item_name] = {
                    "Department": log.get("Department", ""),
                    "Ledger No.": log.get("Ledger No.", "N/A"),
                    "Register No.": log.get("Register No.", "N/A"),
                    "Total Qty": 0.0,
                    "Batches": set(),
                }
            aggregated[item_name]["Total Qty"] += float(log.get("Qty Consumed", 0) or 0)
            batch_field = str(log.get("Batch No.", "") or "")
            for part in batch_field.split(","):
                batch_id = part.split(":")[0].strip()
                if batch_id and not batch_id.startswith("["):
                    aggregated[item_name]["Batches"].add(batch_id)

    rows = []
    items_by_name = {i.get('Item Name', ''): i for i in load_data()}
    for item, info in sorted(aggregated.items()):
        batches_str = ", ".join(sorted(info["Batches"])) if info["Batches"] else "-"
        item_row = items_by_name.get(item, {})
        current_batch = str(item_row.get('Batch No.', '') or '-')
        expiry = str(item_row.get('Expiry Date', '') or '-')
        rows.append([
            str(info['Department']), str(item), str(info['Ledger No.']), str(info['Register No.']),
            current_batch, expiry, str(round(info['Total Qty'], 2)), batches_str
        ])

    period_label = f"{start_date.strftime('%d %b %Y')} to {end_date.strftime('%d %b %Y')}"
    if selected_departments:
        period_label += f" | Dept: {', '.join(selected_departments)}"
    return None, rows, period_label

CONSUMPTION_REPORT_COLUMNS = ["Department", "Item Name", "Ledger No.", "Register No.", "Batch No.", "Expiry", "Total Consumed", "Batch(es) Consumed"]

@app.route('/consumption_report/preview', methods=['POST'])
def consumption_report_preview():
    error, rows, period_label = parse_and_compute_consumption_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    hidden_fields = {
        'report_period': [request.form.get('report_period', '')],
        'start_date': [request.form.get('start_date', '')],
        'end_date': [request.form.get('end_date', '')],
        'departments': request.form.getlist('departments'),
    }
    return render_template_string(
        RESULTS_TEMPLATE, title="Reagent Consumption Report", meta_line=f"Report Duration: {period_label}",
        columns=CONSUMPTION_REPORT_COLUMNS, rows=rows, hidden_fields=hidden_fields,
        pdf_action=url_for('generate_consumption_pdf'), excel_action=url_for('generate_consumption_excel')
    )

@app.route('/generate_consumption_pdf', methods=['POST'])
def generate_consumption_pdf():
    error, rows, period_label = parse_and_compute_consumption_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    log_audit("Generate Consumption Report (PDF)", details=f"Period: {period_label}")
    meta_line = f"<b>Report Duration:</b> {period_label}"
    return build_pdf_response(
        "Pathology Department - Reagent Consumption Report", meta_line, CONSUMPTION_REPORT_COLUMNS, rows,
        [70, 90, 42, 42, 33, 33, 50, 75], f"consumption_report_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    )

@app.route('/generate_consumption_excel', methods=['POST'])
def generate_consumption_excel():
    error, rows, period_label = parse_and_compute_consumption_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    log_audit("Generate Consumption Report (Excel)", details=f"Period: {period_label}")
    return build_excel_response(CONSUMPTION_REPORT_COLUMNS, rows, f"consumption_report_{datetime.now().strftime('%Y-%m-%d')}.xlsx")

@app.route('/get_receipts_json')
def get_receipts_json():
    return jsonify(load_receipts())

@app.route('/edit_batch', methods=['POST'])
@serialized_write
def edit_batch():
    try:
        idx = int(request.form.get('batch_index', ''))
    except (TypeError, ValueError):
        return jsonify({"error": "Invalid batch reference."}), 400

    batches = load_batches()
    if not (0 <= idx < len(batches)):
        return jsonify({"error": "That batch may have already changed — refresh and try again."}), 400

    batch = batches[idx]
    item_name = batch.get("Item Name", "")
    old_batch_no = batch.get("Batch No.", "")
    old_expiry = batch.get("Expiry Date", "")

    new_batch_no = sanitize_batch_no(request.form.get('batch_no', ''))
    new_expiry = request.form.get('expiry_date', '').strip()

    batch["Batch No."] = new_batch_no
    batch["Expiry Date"] = new_expiry

    # Optional quantity correction. Blank means "leave the quantity
    # alone" so an ordinary batch-no/expiry edit never touches stock.
    qty_detail = ""
    qty_changed = False
    qty_raw = request.form.get('qty_remaining', '')
    if str(qty_raw).strip() != "":
        qty_ok, qty_str = parse_nonneg_number(qty_raw, allow_blank=False)
        if not qty_ok:
            return jsonify({"error": "Quantity must be a number 0 or greater."}), 400
        new_remaining = float(qty_str)
        old_remaining = to_number(batch.get("Qty Remaining", 0))
        old_received = to_number(batch.get("Qty Received", 0))

        # Shift Qty Received by the same amount as Qty Remaining. This
        # keeps "how much was already consumed from this batch"
        # (Received - Remaining) unchanged, which the restore logic on
        # consumption edits/deletes relies on, and guarantees Remaining
        # never ends up above Received (which would let a later restore
        # inflate stock). Because old_received >= old_remaining, the new
        # received can never go negative.
        delta = new_remaining - old_remaining
        new_received = max(0.0, old_received + delta)

        if abs(delta) > 1e-9:
            qty_changed = True
            batch["Qty Remaining"] = new_remaining
            batch["Qty Received"] = new_received
            qty_detail = f", Qty Remaining: {old_remaining:g}->{new_remaining:g} (Qty Received {old_received:g}->{new_received:g})"

    data = load_data()
    recompute_item_from_batches(item_name, data, batches)
    save_data(data)
    save_batches(batches)
    log_audit("Edit Batch Details", item_name, f"Batch No: '{old_batch_no}'->'{new_batch_no}', Expiry: '{old_expiry}'->'{new_expiry}'{qty_detail}")
    return jsonify({"status": "success", "qty_changed": qty_changed})

@app.route('/item_batches_json')
def item_batches_json():
    item_name = request.args.get('item_name', '')
    all_batches = load_batches()
    batches = [dict(b, _index=i) for i, b in enumerate(all_batches) if b.get('Item Name') == item_name]
    batches.sort(key=_batch_sort_key)
    return jsonify(batches)

@app.route('/receipts_ref_options')
def receipts_ref_options():
    start_date = request.args.get('start_date', '').strip()
    end_date = request.args.get('end_date', '').strip()
    entry_type = request.args.get('entry_type', '').strip().upper()

    grouped = {}
    for r in load_receipts():
        r_date = str(r.get('Date', '')).split('T')[0]
        if start_date and r_date < start_date:
            continue
        if end_date and r_date > end_date:
            continue
        if entry_type and str(r.get('Type', '')).strip().upper() != entry_type:
            continue
        ref_no = str(r.get('Ref No', '')).strip()
        if not ref_no:
            continue
        if ref_no not in grouped:
            grouped[ref_no] = {"ref_no": ref_no, "item_count": 0, "date": r_date or "-"}
        grouped[ref_no]["item_count"] += 1

    options = sorted(grouped.values(), key=lambda o: o["date"], reverse=True)
    return jsonify(options)

@app.route('/delete_receipt', methods=['POST'])
@serialized_write
def delete_receipt():
    req = request.get_json()
    idx = req.get('index')
    receipts = load_receipts()
    warning = None
    if 0 <= idx < len(receipts):
        receipt = receipts[idx]
        item_name = receipt.get('Item Name', '')
        ref_no = receipt.get('Ref No', '')
        try:
            qty_added = to_number(receipt.get('Qty Added', 0))
        except (ValueError, TypeError):
            qty_added = 0.0

        batches = load_batches()
        batch_idx = find_matching_batch_index(batches, item_name, ref_no)
        if batch_idx is not None:
            batch = batches[batch_idx]
            already_consumed = to_number(batch.get("Qty Received", 0)) - to_number(batch.get("Qty Remaining", 0))
            if already_consumed > 0:
                # Some of this batch has already been consumed. There's no
                # single correct automatic answer here — recreating that
                # quantity as stock would be inventing phantom units if
                # the receipt truly never happened; leaving it as-is
                # under-counts if the consumption was real. Proceed (the
                # deletion is still the admin's call) but make the
                # consequence visible rather than resolving it silently.
                warning = (f"Note: {already_consumed:g} unit(s) of this batch had already been logged as "
                           f"consumed before this receipt was deleted. That consumption entry still exists "
                           f"in the Consumption Log — review it if the stock count needs reconciling.")
            restore_batch_qty(batches, batch_idx, qty_added)
            data = load_data()
            recompute_item_from_batches(item_name, data, batches)
            save_data(data)
            save_batches(batches)

        receipts.pop(idx)
        save_receipts(receipts)
        log_audit("Delete Stock Receipt", item_name, f"Ref: {ref_no}, Qty: {qty_added}" + (f" [WARNING: {warning}]" if warning else ""))
    return jsonify({"status": "success", "warning": warning})

@app.route('/edit_receipt', methods=['POST'])
@serialized_write
def edit_receipt():
    idx = request.form.get('index')
    try:
        idx = int(idx)
    except (TypeError, ValueError):
        return redirect(url_for('index', error="Could not edit receipt — invalid entry."))

    receipts = load_receipts()
    if not (0 <= idx < len(receipts)):
        return redirect(url_for('index', error="Could not edit receipt — it may have already been changed."))

    receipt = receipts[idx]
    item_name = receipt.get('Item Name', '')
    old_ref_no = receipt.get('Ref No', '')
    try:
        old_qty = to_number(receipt.get('Qty Added', 0))
    except (ValueError, TypeError):
        old_qty = 0.0

    new_date = request.form.get('receipt_date', receipt.get('Date', ''))
    new_expiry = request.form.get('expiry_date', receipt.get('Expiry Date', ''))
    new_batch_no = sanitize_batch_no(request.form.get('batch_no', ''))
    new_ref_no = request.form.get('ref_no', old_ref_no).strip()
    new_type = request.form.get('entry_type', receipt.get('Type', ''))

    qty_ok, new_qty_str = parse_nonneg_number(request.form.get('qty_added', ''), allow_blank=False)
    if not qty_ok:
        return redirect(url_for('index', error="Receipt not updated — quantity must be a number 0 or greater."))
    new_qty = float(new_qty_str)

    batches = load_batches()
    batch_idx = find_matching_batch_index(batches, item_name, old_ref_no)
    if batch_idx is not None:
        # Adjust the existing batch by the difference rather than
        # replacing it outright, so any stock already consumed from it
        # stays correctly accounted for.
        batch = batches[batch_idx]
        qty_delta = new_qty - old_qty
        batch["Qty Received"] = max(0.0, to_number(batch.get("Qty Received", 0)) + qty_delta)
        batch["Qty Remaining"] = max(0.0, to_number(batch.get("Qty Remaining", 0)) + qty_delta)
        batch["Batch No."] = new_batch_no
        batch["Expiry Date"] = new_expiry
        batch["Received Date"] = new_date
        batch["Ref No"] = new_ref_no
    else:
        # No linked batch found (e.g. very old data from before batch
        # tracking existed) — create one now so the correction is at
        # least reflected in current stock going forward.
        batches.append({
            "Item Name": item_name, "Batch No.": new_batch_no, "Received Date": new_date,
            "Expiry Date": new_expiry, "Ref No": new_ref_no, "Qty Received": new_qty, "Qty Remaining": new_qty,
        })

    data = load_data()
    recompute_item_from_batches(item_name, data, batches)
    save_data(data)
    save_batches(batches)

    receipts[idx] = {
        "Date": new_date, "Item Name": item_name, "Type": new_type, "Ref No": new_ref_no,
        "Batch No": new_batch_no, "Qty Added": new_qty, "Expiry Date": new_expiry,
    }
    save_receipts(receipts)
    log_audit("Edit Stock Receipt", item_name, f"Ref: {old_ref_no}->{new_ref_no}, Qty: {old_qty:g}->{new_qty:g}")
    return redirect(url_for('index', success=f"Receipt for {item_name} updated."))


def parse_and_compute_custom_report(form):
    """
    Validates the submitted filters and, if valid, computes the matching
    rows. Returns (error_message, None, None) on invalid input, or
    (None, rows, applied_label) on success. Shared by the preview, PDF,
    and Excel routes so all three always agree on what "matches".
    """
    filters_selected = form.getlist('filters')
    qty_threshold_raw = form.get('qty_threshold', '').strip()
    custom_start_raw = form.get('consumed_custom_start', '').strip()
    custom_end_raw = form.get('consumed_custom_end', '').strip()

    # If both custom-range dates are filled in, treat that as intent to
    # use the custom range even if the checkbox next to it wasn't
    # explicitly ticked — filling in dates is a clear enough signal on
    # its own, and requiring both steps was causing reports to silently
    # come back with no data when someone only did one of the two.
    if custom_start_raw and custom_end_raw and 'consumed_custom_range' not in filters_selected:
        filters_selected.append('consumed_custom_range')

    qty_threshold = None
    if 'less_than_qty' in filters_selected:
        ok, cleaned = parse_nonneg_number(qty_threshold_raw, allow_blank=False)
        if not ok:
            return "Enter a valid quantity (0 or more) for the 'Qty less than' filter.", None, None
        qty_threshold = float(cleaned)

    custom_start_str, custom_end_str = None, None
    if 'consumed_custom_range' in filters_selected:
        if not custom_start_raw or not custom_end_raw:
            return "Select both a start and end date for the custom consumption date range.", None, None
        if custom_start_raw > custom_end_raw:
            return "Custom range start date must be on or before the end date.", None, None
        custom_start_str, custom_end_str = custom_start_raw, custom_end_raw

    data = [item for item in load_data() if not item.get('Hidden')]
    selected_departments = [d.strip().upper() for d in form.getlist('departments') if d.strip()]
    if selected_departments:
        data = [item for item in data if str(item.get('Department', '')).strip().upper() in selected_departments]
    today = datetime.now().date()
    today_str = today.strftime('%Y-%m-%d')
    expiry_warn_str = (today + timedelta(days=30)).strftime('%Y-%m-%d')
    yesterday_str = (today - timedelta(days=1)).strftime('%Y-%m-%d')

    current_monday = today - timedelta(days=today.weekday())
    current_week_start_str = current_monday.strftime('%Y-%m-%d')
    prev_week_start_str = (current_monday - timedelta(days=7)).strftime('%Y-%m-%d')
    prev_week_end_str = (current_monday - timedelta(days=1)).strftime('%Y-%m-%d')

    current_month_start_str = today.replace(day=1).strftime('%Y-%m-%d')
    prev_month_end = today.replace(day=1) - timedelta(days=1)
    prev_month_start_str = prev_month_end.replace(day=1).strftime('%Y-%m-%d')
    prev_month_end_str = prev_month_end.strftime('%Y-%m-%d')

    needs_consumption = any(f in filters_selected for f in (
        'today', 'last_day', 'current_week', 'previous_week', 'current_month', 'previous_month', 'consumed_custom_range'
    ))
    consumed_today, consumed_last_day, consumed_current_week, consumed_previous_week = {}, {}, {}, {}
    consumed_current_month, consumed_previous_month, consumed_custom = {}, {}, {}
    if needs_consumption:
        for log in load_consumption_log():
            log_date = str(log.get('Date', '')).split('T')[0]
            if not log_date:
                continue
            item_name = log.get('Item Name', 'Unknown')
            try:
                qty = float(log.get('Qty Consumed', 0) or 0)
            except (ValueError, TypeError):
                qty = 0.0
            if log_date == today_str:
                consumed_today[item_name] = consumed_today.get(item_name, 0) + qty
            if log_date >= yesterday_str:
                consumed_last_day[item_name] = consumed_last_day.get(item_name, 0) + qty
            if log_date >= current_week_start_str:
                consumed_current_week[item_name] = consumed_current_week.get(item_name, 0) + qty
            if prev_week_start_str <= log_date <= prev_week_end_str:
                consumed_previous_week[item_name] = consumed_previous_week.get(item_name, 0) + qty
            if log_date >= current_month_start_str:
                consumed_current_month[item_name] = consumed_current_month.get(item_name, 0) + qty
            if prev_month_start_str <= log_date <= prev_month_end_str:
                consumed_previous_month[item_name] = consumed_previous_month.get(item_name, 0) + qty
            if custom_start_str and custom_start_str <= log_date <= custom_end_str:
                consumed_custom[item_name] = consumed_custom.get(item_name, 0) + qty

    consumption_count_filters = {
        'today': ("Consumed Today", consumed_today),
        'last_day': ("Consumed (Last 1 Day)", consumed_last_day),
        'current_week': ("Consumed (This Week)", consumed_current_week),
        'previous_week': ("Consumed (Last Week)", consumed_previous_week),
        'current_month': ("Consumed (This Month)", consumed_current_month),
        'previous_month': ("Consumed (Last Month)", consumed_previous_month),
        'consumed_custom_range': (f"Consumed ({custom_start_str} to {custom_end_str})" if custom_start_str else "Consumed (Custom Range)", consumed_custom),
    }
    single_count_filter = filters_selected[0] if len(filters_selected) == 1 and filters_selected[0] in consumption_count_filters else None

    rows = []
    for item in data:
        item_name = item.get('Item Name', '')
        min_qty = float(item['Min Qty']) if item.get('Min Qty') not in ('', None) else 0
        total_qty_raw = item.get('Total Qty')
        expiry = item.get('Expiry Date', '')
        try:
            total_qty_num = float(total_qty_raw) if total_qty_raw not in ('', None) else None
        except (ValueError, TypeError):
            total_qty_num = None

        matched_reasons = []
        if 'low_stock' in filters_selected and total_qty_num is not None and total_qty_num <= min_qty:
            matched_reasons.append("Low Stock")
        if 'expired' in filters_selected and expiry and expiry < today_str:
            matched_reasons.append("Expired")
        if 'near_expiry' in filters_selected and expiry and today_str <= expiry <= expiry_warn_str:
            matched_reasons.append("Expiring Soon")
        if 'less_than_qty' in filters_selected and total_qty_num is not None and total_qty_num < qty_threshold:
            matched_reasons.append(f"Qty < {qty_threshold:g}")
        if 'today' in filters_selected and consumed_today.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed Today: {consumed_today[item_name]:g}")
        if 'last_day' in filters_selected and consumed_last_day.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed (last 1 day): {consumed_last_day[item_name]:g}")
        if 'current_week' in filters_selected and consumed_current_week.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed (this week): {consumed_current_week[item_name]:g}")
        if 'previous_week' in filters_selected and consumed_previous_week.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed (last week): {consumed_previous_week[item_name]:g}")
        if 'current_month' in filters_selected and consumed_current_month.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed (this month): {consumed_current_month[item_name]:g}")
        if 'previous_month' in filters_selected and consumed_previous_month.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed (last month): {consumed_previous_month[item_name]:g}")
        if 'consumed_custom_range' in filters_selected and consumed_custom.get(item_name, 0) > 0:
            matched_reasons.append(f"Consumed ({custom_start_str} to {custom_end_str}): {consumed_custom[item_name]:g}")

        if matched_reasons:
            last_cell = f"{consumption_count_filters[single_count_filter][1].get(item_name, 0):g}" if single_count_filter else " | ".join(matched_reasons)
            rows.append([
                str(item.get('Department', '')), item_name, str(item.get('Ledger No.', '')),
                str(item.get('Register No.', '')), str(item.get('Batch No.', '') or '-'),
                str(total_qty_raw if total_qty_raw not in ('', None) else '-'),
                str(item.get('Min Qty', '-')), str(expiry if expiry else '-'),
                last_cell,
            ])

    filter_labels = {
        'low_stock': "Low Stock", 'expired': "Expired", 'near_expiry': "Expiring Soon (30 days)",
        'today': "Consumed Today",
        'last_day': "Consumed (last 1 day)", 'current_week': "Consumed (this week)",
        'previous_week': "Consumed (last week)",
        'current_month': "Consumed (this month)", 'previous_month': "Consumed (last month)",
        'consumed_custom_range': f"Consumed ({custom_start_str} to {custom_end_str})" if custom_start_str else "Consumed (custom range)",
        'less_than_qty': f"Qty less than {qty_threshold:g}" if qty_threshold is not None else "Qty less than (n/a)",
    }
    applied = ", ".join(filter_labels[f] for f in filters_selected if f in filter_labels) or "None selected"
    if selected_departments:
        applied += f" | Dept: {', '.join(selected_departments)}"

    last_header = consumption_count_filters[single_count_filter][0] if single_count_filter else "Matched Criteria"
    columns = ["Department", "Item Name", "Ledger No.", "Register No.", "Batch No.", "Qty", "Min Qty", "Expiry", last_header]
    return None, rows, applied, columns, (single_count_filter is not None)

@app.route('/custom_report/preview', methods=['POST'])
def custom_report_preview():
    error, rows, applied, columns, bold_last = parse_and_compute_custom_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    hidden_fields = {
        'filters': request.form.getlist('filters'),
        'qty_threshold': [request.form.get('qty_threshold', '')],
        'consumed_custom_start': [request.form.get('consumed_custom_start', '')],
        'consumed_custom_end': [request.form.get('consumed_custom_end', '')],
        'departments': request.form.getlist('departments'),
    }
    return render_template_string(
        RESULTS_TEMPLATE, title="Custom Inventory Report", meta_line=f"Filters applied: {applied}",
        columns=columns, rows=rows, hidden_fields=hidden_fields, bold_last_column=bold_last,
        pdf_action=url_for('export_custom_report'), excel_action=url_for('export_custom_report_excel')
    )

@app.route('/export/custom_report', methods=['POST'])
def export_custom_report():
    error, rows, applied, columns, bold_last = parse_and_compute_custom_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    log_audit("Generate Custom Report (PDF)", details=f"Filters: {applied}")
    meta = f"<b>Generated:</b> {datetime.now().strftime('%d %b %Y %H:%M')} &nbsp;|&nbsp; <b>Filters:</b> {applied}"
    return build_pdf_response(
        "Pathology Department - Custom Inventory Report", meta, columns, rows,
        [70, 85, 42, 42, 33, 25, 30, 35, 110], f"custom_report_{datetime.now().strftime('%Y-%m-%d')}.pdf",
        bold_columns=[8] if bold_last else None
    )

@app.route('/export/custom_report_excel', methods=['POST'])
def export_custom_report_excel():
    error, rows, applied, columns, bold_last = parse_and_compute_custom_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    log_audit("Generate Custom Report (Excel)", details=f"Filters: {applied}")
    return build_excel_response(columns, rows, f"custom_report_{datetime.now().strftime('%Y-%m-%d')}.xlsx")

def parse_and_compute_receipts_report(form):
    start_date = form.get('start_date', '').strip()
    end_date = form.get('end_date', '').strip()
    ref_no_search = form.get('ref_no_search', '').strip().lower()
    entry_type_filter = form.get('entry_type_filter', '').strip().upper()
    if start_date and end_date and start_date > end_date:
        return "Start date must be on or before the end date.", None, None

    receipts = load_receipts()
    items_by_name = {i.get('Item Name', ''): i for i in load_data()}
    rows = []
    total_qty = 0.0
    for r in receipts:
        r_date = str(r.get('Date', '')).split('T')[0]
        if start_date and r_date < start_date:
            continue
        if end_date and r_date > end_date:
            continue
        if ref_no_search and ref_no_search not in str(r.get('Ref No', '')).lower():
            continue
        if entry_type_filter and str(r.get('Type', '')).strip().upper() != entry_type_filter:
            continue
        try:
            qty = to_number(r.get('Qty Added', 0))
        except (ValueError, TypeError):
            qty = 0.0
        total_qty += qty
        item_name = r.get('Item Name', '')
        ledger_no = str(items_by_name.get(item_name, {}).get('Ledger No.', '') or '-')
        rows.append([
            r_date if r_date else '-', str(item_name), ledger_no, str(r.get('Type', '')),
            str(r.get('Ref No', '')), str(r.get('Batch No', '') or '-'), f"{qty:g}", str(r.get('Expiry Date', '') or '-'),
        ])
    rows.sort(key=lambda row: row[0])
    period_label = f"{start_date or 'earliest'} to {end_date or 'latest'}"
    if entry_type_filter:
        period_label += f" | Type: {entry_type_filter}"
    if ref_no_search:
        period_label += f" | Ref No. contains: '{form.get('ref_no_search', '').strip()}'"
    return None, rows, (period_label, total_qty)

RECEIPTS_REPORT_COLUMNS = ["Date Received", "Item Name", "Ledger No.", "Type", "Indent/Challan No.", "Batch No.", "Qty Received", "Expiry Date"]

@app.route('/receipts_report/preview', methods=['POST'])
def receipts_report_preview():
    error, rows, meta = parse_and_compute_receipts_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    period_label, total_qty = meta
    hidden_fields = {
        'start_date': [request.form.get('start_date', '')],
        'end_date': [request.form.get('end_date', '')],
        'ref_no_search': [request.form.get('ref_no_search', '')],
        'entry_type_filter': [request.form.get('entry_type_filter', '')],
    }
    return render_template_string(
        RESULTS_TEMPLATE, title="Stock Received Report",
        meta_line=f"Period: {period_label} &middot; Total Qty Received: {total_qty:g}",
        columns=RECEIPTS_REPORT_COLUMNS, rows=rows, hidden_fields=hidden_fields,
        pdf_action=url_for('export_receipts_report'), excel_action=url_for('export_receipts_report_excel')
    )

@app.route('/export/receipts_report', methods=['POST'])
def export_receipts_report():
    error, rows, meta = parse_and_compute_receipts_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    period_label, total_qty = meta
    log_audit("Generate Stock Received Report (PDF)", details=f"Period: {period_label}")
    meta_line = f"<b>Generated:</b> {datetime.now().strftime('%d %b %Y %H:%M')} &nbsp;|&nbsp; <b>Period:</b> {period_label} &nbsp;|&nbsp; <b>Total Qty Received:</b> {total_qty:g}"
    return build_pdf_response(
        "Pathology Department - Stock Received Report", meta_line, RECEIPTS_REPORT_COLUMNS, rows,
        [55, 100, 40, 40, 60, 55, 45, 50], f"stock_received_report_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    )

@app.route('/export/receipts_report_excel', methods=['POST'])
def export_receipts_report_excel():
    error, rows, meta = parse_and_compute_receipts_report(request.form)
    if error:
        return redirect(url_for('index', error=error))
    period_label, total_qty = meta
    log_audit("Generate Stock Received Report (Excel)", details=f"Period: {period_label}")
    return build_excel_response(RECEIPTS_REPORT_COLUMNS, rows, f"stock_received_report_{datetime.now().strftime('%Y-%m-%d')}.xlsx")

def compute_alerts_report():
    data = [item for item in load_data() if not item.get('Hidden')]
    today_str = datetime.now().strftime('%Y-%m-%d')
    expiry_warn_str = (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d')

    rows = []
    for item in data:
        min_qty = float(item['Min Qty']) if item.get('Min Qty') not in ('', None) else 0
        total_qty = item.get('Total Qty')
        expiry = item.get('Expiry Date', '')
        status_parts = []
        try:
            if total_qty not in ('', None) and float(total_qty) <= min_qty:
                status_parts.append("LOW STOCK")
        except (ValueError, TypeError):
            pass
        if expiry:
            if expiry < today_str:
                status_parts.append("EXPIRED")
            elif expiry <= expiry_warn_str:
                status_parts.append("EXPIRING SOON")
        if status_parts:
            rows.append([
                str(item.get('Department', '')), str(item.get('Item Name', '')), str(item.get('Ledger No.', '')),
                str(item.get('Register No.', '')), str(item.get('Batch No.', '') or '-'),
                str(total_qty if total_qty not in ('', None) else '-'), str(item.get('Min Qty', '-')),
                str(expiry if expiry else '-'), ", ".join(status_parts),
            ])
    return rows

ALERTS_REPORT_COLUMNS = ["Department", "Item Name", "Ledger No.", "Register No.", "Batch No.", "Qty", "Min Qty", "Expiry", "Status"]

@app.route('/alerts/preview')
def alerts_preview():
    rows = compute_alerts_report()
    return render_template_string(
        RESULTS_TEMPLATE, title="Low Stock & Expiry Alerts", meta_line="Items currently needing attention",
        columns=ALERTS_REPORT_COLUMNS, rows=rows, hidden_fields={},
        pdf_action=url_for('export_alerts'), excel_action=url_for('export_alerts_excel')
    )

@app.route('/export/alerts')
def export_alerts():
    rows = compute_alerts_report()
    today_str = datetime.now().strftime('%Y-%m-%d')
    log_audit("Generate Alerts Report (PDF)")
    meta_line = f"<b>Generated:</b> {datetime.now().strftime('%d %b %Y %H:%M')}"
    return build_pdf_response(
        "Pathology Department - Low Stock & Expiry Alerts", meta_line, ALERTS_REPORT_COLUMNS, rows,
        [70, 90, 42, 42, 33, 30, 30, 35, 80], f"alerts_report_{today_str}.pdf"
    )

@app.route('/export/alerts_excel')
def export_alerts_excel():
    rows = compute_alerts_report()
    today_str = datetime.now().strftime('%Y-%m-%d')
    log_audit("Generate Alerts Report (Excel)")
    return build_excel_response(ALERTS_REPORT_COLUMNS, rows, f"alerts_report_{today_str}.xlsx")

@app.route('/export/daily')
def export_daily():
    data = load_data()
    df = pd.DataFrame(data)
    output = io.BytesIO()
    df.to_excel(output, index=False)
    output.seek(0)
    return send_file(output, download_name="daily_reagent_data.xlsx", as_attachment=True)

@app.route('/export/weekly')
def export_weekly():
    history = load_history()
    df = pd.DataFrame(history)
    output = io.BytesIO()
    df.to_excel(output, index=False)
    output.seek(0)
    return send_file(output, download_name="weekly_reagent_history.xlsx", as_attachment=True)

@app.route('/export/receipts')
def export_receipts():
    receipts = load_receipts()
    df = pd.DataFrame(receipts)
    output = io.BytesIO()
    df.to_excel(output, index=False)
    output.seek(0)
    return send_file(output, download_name="received_stock_ledger.xlsx", as_attachment=True)

@app.errorhandler(ExcelFileLockedError)
def handle_locked_file(e):
    return redirect(url_for('index', error=str(e)))

def _find_free_port(preferred, host="127.0.0.1"):
    """
    Tries `preferred` first (5000, so URLs stay predictable run to run),
    and only hunts for another free port if something else already has it
    — e.g. a previous copy of this app still running, or an unrelated
    service. Avoids the app silently failing to start with no explanation
    on a machine where port 5000 is already taken.
    """
    import socket
    candidates = [preferred] + list(range(preferred + 1, preferred + 21))
    for port in candidates:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind((host, port))
                return port
            except OSError:
                continue
    return preferred  # fall back and let app.run() raise a clear error

def _log(*args):
    """print() that's silent instead of crashing when there's no console
    to write to — the windowed/tray build has no stdout at all."""
    try:
        print(*args)
    except Exception:
        pass

def _make_tray_image():
    """Small in-memory tray icon (blue square with a white flask glyph) —
    no external image file needed, so the exe stays self-contained."""
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (64, 64), "#2563eb")
    d = ImageDraw.Draw(img)
    d.polygon([(26, 10), (38, 10), (38, 28), (50, 54), (14, 54), (26, 28)], fill="#ffffff")
    d.rectangle((24, 8, 40, 14), fill="#ffffff")
    return img

def _run_tray_icon(url):
    """
    Runs the app as a background tray icon instead of a console window —
    used for the windowed/no-console build so it can genuinely run in the
    background (nothing to accidentally close) while still giving the
    user a way to reopen the app or shut the server down.
    """
    import webbrowser
    import pystray

    def on_open(icon, item):
        webbrowser.open(url)

    def on_quit(icon, item):
        icon.stop()
        os._exit(0)  # daemon server thread has no clean shutdown hook

    menu = pystray.Menu(
        pystray.MenuItem("Open Pathology Reagent Tracker", on_open, default=True),
        pystray.MenuItem(url, None, enabled=False),
        pystray.MenuItem("Quit", on_quit),
    )
    icon = pystray.Icon("PathologyReagentTracker", _make_tray_image(), "Pathology Reagent Tracker", menu)
    icon.run()

if __name__ == '__main__':
    # debug=True exposes Werkzeug's interactive debugger to anyone on the
    # LAN who can trigger an error page, which allows arbitrary code
    # execution on this machine. Only turn it on temporarily while actively
    # developing, and never leave it on for normal day-to-day use.
    debug_mode = os.environ.get("REAGENT_APP_DEBUG", "0") == "1"
    port = _find_free_port(5000)
    local_url = f"http://127.0.0.1:{port}"

    # The windowed/no-console build has sys.stdout/stderr set to None (no
    # console to write to) — that's also the signal to run as a
    # background tray icon instead of blocking in a visible window.
    use_tray = getattr(sys, "frozen", False) and sys.stdout is None

    if not use_tray:
        _log("=" * 60)
        _log("Pathology Reagent Tracker is starting...")
        _log(f"   Open this address in your browser: {local_url}")
        _log("   (A browser tab will open automatically in a moment.)")
        _log("   Leave this window open while you use the app.")
        _log("   Close this window (or press CTRL+C) to stop the server.")
        _log("=" * 60)

    # Only auto-open a browser tab for the real launch, not for the
    # reloader's internal restart subprocess (which re-imports this
    # module with WERKZEUG_RUN_MAIN set) — otherwise a tab would pop
    # open on every debug-mode auto-reload too.
    if os.environ.get("WERKZEUG_RUN_MAIN") != "true":
        import threading
        import webbrowser
        threading.Timer(1.25, lambda: webbrowser.open(local_url)).start()

    if use_tray:
        import threading
        threading.Thread(
            target=lambda: app.run(host='0.0.0.0', port=port, debug=False, threaded=True, use_reloader=False),
            daemon=True,
        ).start()
        _run_tray_icon(local_url)
    else:
        app.run(host='0.0.0.0', port=port, debug=debug_mode, threaded=True)
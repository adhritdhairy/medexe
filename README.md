# Pathology Reagent Tracker

A Flask-based reagent & inventory tracker for a pathology lab — batch-level
(FEFO) stock tracking, receipts, consumption logging, reports, and
account-based access with admin/user roles.

## Just want to use the app? (no Python needed)

1. Go to the [**Releases**](../../releases/latest) page of this repo.
2. Download `PathologyReagentTracker.exe`.
3. Double-click it.

### "Windows protected your PC" warning

The first time you run it, Windows SmartScreen may show a blue
**"Windows protected your PC"** screen. This just means the app is new and
unsigned (a real code-signing certificate costs money) — it is **not** a
virus detection. To continue:

1. Click **More info**.
2. Click **Run anyway**.

This only appears once per version, on each machine.

That's it — no Python, no setup. The app starts a local server in the
background (you'll see a tray icon near the clock) and opens your browser
to the app automatically. Right-click the tray icon to reopen the app or
quit the server.

The `.exe` is rebuilt automatically by GitHub Actions every time `app.py`
changes on `main`, so the Releases page always has the current version.

### Auto-start on Windows login (optional)

To have the tracker start automatically every time you log in:

1. Press `Win + R`, type `shell:startup`, press Enter.
2. Create a shortcut to `PathologyReagentTracker.exe` inside that folder.

## Running from source (developers)

```bash
pip install -r requirements.txt
python app.py
```

This opens `http://127.0.0.1:5000` in your browser automatically.

### Building the EXE yourself

```bash
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name PathologyReagentTracker \
  --collect-all reportlab --collect-all openpyxl --collect-all pystray \
  --hidden-import=pandas --hidden-import=flask --hidden-import=werkzeug \
  --hidden-import=PIL._tkinter_finder app.py
```

The built `.exe` will be in `dist/`. Data (`reagent_data.db`) is created
next to wherever the `.exe` is run from, so keep them together.

## Default login

On first run, a default admin account is created automatically:

- Username: `admin`
- Password: `admin123`

**Change this password immediately** via Change Password (or create your own
account via Sign Up and delete the default one).

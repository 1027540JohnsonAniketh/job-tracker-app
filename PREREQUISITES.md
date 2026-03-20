# ✅ Prerequisites & Setup Guide

Everything you need to run the **Remote SWE Job Tracker** on any machine.

---

## 1 · System Requirements

| Requirement | Minimum | Recommended |
|---|---|---|
| **OS** | macOS 11, Windows 10, Ubuntu 20.04 | macOS 13+ / Windows 11 / Ubuntu 22.04 |
| **Python** | 3.9 | 3.11+ |
| **RAM** | 512 MB free | 1 GB+ |
| **Disk** | 300 MB free (for venv + deps) | 500 MB |
| **Internet** | Required (LinkedIn + Dice scraping) | Stable broadband |
| **Browser** | Any modern browser to open the UI | Chrome / Firefox (for auto-cookie detection) |

---

## 2 · Install Python

> Skip this step if `python3 --version` already shows **3.9 or higher**.

### macOS

```bash
# Option A — Homebrew (recommended)
/bin/bash -c "$(curl -fsSL https://brew.sh/install.sh)"
brew install python@3.11

# Option B — Official installer
# Download from https://www.python.org/downloads/macos/
```

Verify:
```bash
python3 --version   # should print Python 3.11.x (or higher)
```

---

### Windows

1. Download the installer from **https://www.python.org/downloads/windows/**
2. Run it — **check "Add Python to PATH"** on the first screen
3. Click **Install Now**

Verify (in Command Prompt or PowerShell):
```cmd
python --version    # should print Python 3.11.x (or higher)
```

---

### Linux (Ubuntu / Debian)

```bash
sudo apt update
sudo apt install python3.11 python3.11-venv python3-pip -y
```

Verify:
```bash
python3 --version
```

---

## 3 · LinkedIn Account (Required for LinkedIn scraping)

- You need a **LinkedIn account** that is **logged in** in your browser
- A **free LinkedIn account** is sufficient — no Premium required
- The app calls the same internal API that LinkedIn's own website uses
- Your session credentials **never leave your machine**

---

## 4 · Browser for Auto-Cookie Detection (Recommended)

The app can **automatically detect** your LinkedIn session from your local browser — no manual DevTools steps needed.

| Browser | Auto-detection | Notes |
|---|---|---|
| **Google Chrome** | ✅ Full support | macOS, Windows, Linux |
| **Brave** | ✅ Full support | Uses same engine as Chrome |
| **Chromium** | ✅ Full support | Open-source Chrome |
| **Firefox** | ✅ Full support | All platforms |
| **Safari** | ❌ Not supported | Manual entry required |
| **Edge** | ⚠️ Partial | Manual entry may be needed |

> **macOS note:** On first run, macOS will show a dialog:
> **"Terminal/Python wants to use your confidential information stored in 'Chrome Safe Storage' in your keychain."**
> Click **"Always Allow"** so auto-detection works on all future runs.

---

## 5 · Python Dependencies

All dependencies are **installed automatically** by `start.sh` / `start_windows.bat`.
You do **not** need to install these manually.

| Package | Version | Purpose |
|---|---|---|
| `fastapi` | ≥ 0.110 | Web server framework |
| `uvicorn` | ≥ 0.27 | ASGI server |
| `python-multipart` | ≥ 0.0.9 | File upload handling |
| `requests` | ≥ 2.31 | HTTP calls to LinkedIn / Dice |
| `PyMuPDF` | ≥ 1.23 | PDF resume parsing |
| `python-docx` | ≥ 1.1 | DOCX resume parsing |
| `openpyxl` | ≥ 3.1 | Excel report generation |
| `reportlab` | ≥ 4.1 | PDF report generation |
| `cryptography` | ≥ 41.0 | Chrome cookie decryption (AES-128-CBC) |
| `keyring` | ≥ 24.0 | macOS Keychain access fallback |

---

## 6 · Quick Start

### macOS / Linux
```bash
git clone <repo-url>
cd job-tracker-app
chmod +x start.sh
./start.sh
```

### Windows
```
1. Double-click  start_windows.bat
2. Wait for "Open your browser at: http://localhost:8888"
```

### Manual (any OS)
```bash
cd job-tracker-app
python3 -m venv .venv

# macOS / Linux
source .venv/bin/activate

# Windows
.venv\Scripts\activate.bat

pip install -r requirements.txt
python3 app.py
```

Then open **http://localhost:8888** in your browser.

---

## 7 · What Happens on First Run

```
./start.sh
    │
    ├─ Creates .venv/          (Python virtual environment)
    ├─ Installs all packages   (takes ~60 seconds on first run, ~5s after)
    ├─ Creates outputs/        (where Excel + PDF files are saved)
    └─ Starts server on :8888
           │
           └─ Browser page loads
                  │
                  ├─ Auto-detects LinkedIn cookies from Chrome/Firefox
                  │   └─ ✅ Fields filled automatically → just upload resume + click Search
                  │
                  └─ If not detected → enter CSRF Token + li_at manually (takes ~30 sec)
                      └─ Saved to localStorage → auto-filled on every future visit
```

---

## 8 · Troubleshooting

### `python3: command not found`
→ Install Python 3.9+ from https://python.org and make sure it's added to your PATH.

### `pip install` fails with permission error
```bash
# Use --user flag
pip install --user -r requirements.txt
```

### Port 8888 already in use
```bash
# macOS / Linux — find and kill whatever is using 8888
lsof -ti:8888 | xargs kill -9

# Then re-run start.sh
```

### LinkedIn returns 0 jobs / authentication error
- Make sure you are **logged in to LinkedIn** in your browser
- Your LinkedIn session may have expired → log in again on linkedin.com and reload the app
- Auto-detection will pick up the fresh session automatically

### macOS Keychain popup keeps appearing
- Click **"Always Allow"** (not just "Allow") in the dialog
- This grants permanent access so you won't be asked again

### Chrome auto-detection not working on macOS
- Make sure **Chrome is not open in Guest mode**
- Make sure you are logged into LinkedIn in a **regular Chrome profile** (not Incognito)
- As a fallback, use **Firefox** — its cookies are read without any system dialogs

### `ModuleNotFoundError` after updating
```bash
source .venv/bin/activate          # macOS / Linux
.venv\Scripts\activate.bat         # Windows
pip install -r requirements.txt    # re-install
```

### PDF resume not being parsed
- Make sure the PDF is not password-protected
- Text-based PDFs work best — scanned image PDFs may extract poorly
- As a fallback, export your resume as a `.docx` file

---

## 9 · File Structure Reference

```
job-tracker-app/
├── app.py                ← FastAPI backend — all scraping, scoring, report generation
├── index.html            ← Frontend UI (single-page app, served by app.py)
├── requirements.txt      ← All Python dependencies (auto-installed by start scripts)
├── start.sh              ← One-click launcher for macOS / Linux
├── start_windows.bat     ← One-click launcher for Windows
├── PREREQUISITES.md      ← This file
├── README.md             ← Feature overview and usage guide
└── outputs/              ← Auto-created; stores generated Excel + PDF files
```

---

## 10 · Privacy & Security

| What | Detail |
|---|---|
| **LinkedIn credentials** | Read from your local browser's cookie store. Never transmitted anywhere except linkedin.com. |
| **Resume content** | Processed in memory only. Never stored to disk or sent to any server. |
| **Generated reports** | Saved to `outputs/` on your local machine only. |
| **No external APIs** | The app calls LinkedIn's internal Voyager API and Dice's job API directly — no third-party services involved. |
| **Clear credentials** | Click the **"Clear saved"** button in the UI to wipe all saved tokens from localStorage at any time. |

---

## 11 · Optional Email Delivery (Excel by Email)

If you want the app to email Excel results automatically after each run, set these environment variables:

- `SMTP_HOST`
- `SMTP_PORT` (usually `587`)
- `SMTP_USERNAME`
- `SMTP_PASSWORD`
- `SMTP_FROM`
- `SMTP_USE_TLS` (`true` / `false`, default `true`)

Once configured, enter an email address in the UI field **“Email Results (optional)”**.

Tip for local setup: copy `.env.example` to `.env`, then fill the SMTP values.

---

## 12 · Deploying on Render

This repo includes a `render.yaml` file for one-click Render setup.

1. Push your code to GitHub
2. In Render, choose **New +** → **Blueprint** (or Web Service from repo)
3. Render will use:
   - Build command: `pip install -r requirements.txt`
   - Start command: `python app.py`
4. Recommended env vars on Render:
   - `ENABLE_LINKEDIN_PERSONAL=false`
   - `DEFAULT_PUBLIC_MODE=true`
   - Optional SMTP vars (section 11) for email sending

The app auto-reads Render’s `PORT` env variable, so no code changes are needed after deploy.

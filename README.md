# 🚀 Remote SWE Job Tracker App

A local web app that finds remote Senior Software Engineering jobs using **public job APIs** (Dice, Remotive, Arbeitnow) and optional **personal LinkedIn mode**, matches them against your resume, and exports a color-coded **Excel tracker** + **PDF report**.

---

## ✨ What it does

1. **Parses your resume** (PDF or DOCX) → extracts skills, seniority, experience
2. **Public mode (default):** fetches jobs from **Dice + Remotive + Arbeitnow** (suitable for hosted/web/mobile users)
3. **Personal mode (optional):** uses your local LinkedIn session for Voyager-based LinkedIn scraping
4. **Scores each job** against your resume skills (1–5 stars)
5. **Detects H1B sponsorship** from job descriptions + known sponsors list
6. **Exports** a fully color-coded Excel tracker (with Dashboard sheet) + a PDF report
7. **Optionally emails** the Excel tracker to a provided email address (SMTP-configured environments)

---

## 🚀 How to run

### macOS / Linux
```bash
cd job-tracker-app
chmod +x start.sh
./start.sh
```
Then open **http://localhost:8888** in your browser.

### Windows
Double-click `start_windows.bat`
Then open **http://localhost:8888**

### Manual
```bash
pip install -r requirements.txt
python3 app.py
```

---

## 📱 Public API (Web/iOS-friendly)

Use these endpoints for hosted/public clients:

1. `GET /api/providers` → returns provider metadata and recommended start endpoints
2. `POST /api/start-public` → starts a search with **public-safe providers only** (Dice/Remotive/Arbeitnow)
3. Poll `GET /api/status/{session_id}` until `done=true`
4. Read results from `GET /api/jobs/{session_id}`
5. Download files from:
   - `GET /api/download/excel/{session_id}`
   - `GET /api/download/pdf/{session_id}`

Minimal `start-public` example:

```bash
curl -X POST http://localhost:8888/api/start-public \
  -F "resume=@/path/to/resume.pdf" \
  -F "keywords=Senior Software Engineer" \
  -F "target_location=United States" \
  -F "email_to=you@example.com" \
  -F "include_dice=true" \
  -F "include_remotive=true" \
  -F "include_arbeitnow=true" \
  -F "dice_pages=3" \
  -F "remotive_pages=2" \
  -F "arbeitnow_pages=2"
```

Email delivery requires SMTP env vars:

- `SMTP_HOST`
- `SMTP_PORT` (default `587`)
- `SMTP_USERNAME`
- `SMTP_PASSWORD`
- `SMTP_FROM`
- `SMTP_USE_TLS` (default `true`)

For local runs, you can copy `.env.example` to `.env` and fill in SMTP credentials.

---

## ☁️ Deploy to Render

1. Push this repo to GitHub.
2. In Render, create a new **Web Service** from the repo.
3. Render can auto-read `render.yaml` (recommended), or set manually:
   - Build command: `pip install -r requirements.txt`
   - Start command: `python app.py`
4. Add environment variables:
   - `ENABLE_LINKEDIN_PERSONAL=false` (recommended for hosted/public app)
   - `DEFAULT_PUBLIC_MODE=true`
   - Optional SMTP variables above for emailed Excel reports
5. Deploy and open your Render URL.

Notes:
- The app now respects Render’s `PORT` env var automatically.
- Personal LinkedIn scraping is intended for local/personal use only; keep it disabled on hosted deployments.

---

## 🔐 Personal LinkedIn Mode (optional, local-only)

The app can use your LinkedIn session token in **personal mode**. This is local-only and not required for public mode.

1. Open **LinkedIn.com** in your browser (make sure you're logged in)
2. Open DevTools → **Console** (press `F12` or `⌘⌥J` on Mac)
3. Paste this and press Enter:
   ```js
   document.cookie.split(';').find(c=>c.includes('JSESSIONID'))?.split('=').slice(1).join('=')
   ```
4. Copy the output (e.g. `ajax:1234567890123456789`) → paste as **CSRF Token** in the app
5. In DevTools → **Application** → **Cookies** → `linkedin.com` → copy the value of `li_at` → paste as **li_at Cookie**

---

## 📁 Project Structure

```
job-tracker-app/
├── app.py              ← FastAPI backend (all logic)
├── index.html          ← Frontend UI (served by the app)
├── requirements.txt    ← Python dependencies
├── start.sh            ← Mac/Linux launcher
├── start_windows.bat   ← Windows launcher
├── outputs/            ← Generated Excel + PDF files (auto-created)
└── README.md
```

---

## 🛠 Key settings (Advanced Options in the UI)

| Setting | Default | Description |
|---|---|---|
| App Mode | Public | Public mode uses allowed APIs; Personal mode enables LinkedIn |
| LinkedIn pages | 8 | Personal mode only |
| Dice pages | 3 | Dice fetch depth |
| Remotive scan depth | 2 | Result cap multiplier for Remotive feed |
| Arbeitnow pages | 2 | Number of Arbeitnow pages to fetch |
| Keywords | Senior Software Engineer | Customize for your target role |

---

## 📊 Excel output columns

`#` · `Company` · `Role` · `Source` · `Location` · `Salary Range` · `Tech Stack` · `Match ⭐` · `Sponsorship` · `Why Apply` · `Apply Link` · `Status` · `Priority` · `Date Posted`

Plus a **Dashboard** sheet with KPIs, top 5-star matches, and your detected resume skills.

---

## 🔒 Privacy

- Public mode requires no LinkedIn credentials
- Personal mode LinkedIn credentials are used **only for this local session**
- Nothing is stored to disk or sent anywhere except linkedin.com
- All output files are saved locally in the `outputs/` folder

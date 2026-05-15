# PDF Suite — Unlock & Convert

A Mac desktop app that:
- **Unlocks** password-protected bank statement PDFs using passwords stored in a Google Sheet
- **Converts** unlocked PDFs into structured Excel files
- **Pushes** transaction data automatically to a Google Sheet

---

## What it looks like

Two modes selectable in the app:

| Mode | What it does |
|---|---|
| 🔓 Unlock PDFs | Scans a folder for locked PDFs, fetches passwords from your Google Sheet, saves unlocked copies |
| 📊 Convert to Excel | Scans for unlocked PDFs, extracts transaction table, saves `.xlsx` + appends to Google Sheet |

---

## Prerequisites

- Mac with **Python 3.8+**
- A **Google account**
- A **Google Cloud project** (free)

---

## Setup — Step by Step

### 1. Clone the repo

```bash
git clone https://github.com/YOUR_USERNAME/pdf-suite.git
cd pdf-suite
```

### 2. Install Python libraries

```bash
pip3 install pikepdf pdfplumber pandas openpyxl pillow gspread google-auth-oauthlib
```

### 3. Set up your Google Sheets

You need two Google Sheets:

**Sheet A — Password sheet** (maps PDF filename → password)

| Column A (Filename) | Column B (Password) |
|---|---|
| BankStatement_Jan | yourpassword123 |
| CreditCard_Feb | anotherpassword |

**Sheet B — Output sheet** (where transaction data gets written)

Create a blank Google Sheet. Columns will be created automatically on first run.

Copy the Sheet IDs from the URLs:
```
https://docs.google.com/spreadsheets/d/SHEET_ID_IS_HERE/edit
```

### 4. Create config.json

Copy the example config and fill in your Sheet IDs:

```bash
cp config.example.json config.json
```

Edit `config.json`:
```json
{
  "password_sheet_id": "your_password_sheet_id",
  "output_sheet_id":   "your_output_sheet_id"
}
```

### 5. Set up Google Cloud credentials

1. Go to [console.cloud.google.com](https://console.cloud.google.com)
2. Create a new project
3. Go to **APIs & Services → Enable APIs** → enable **Google Sheets API**
4. Go to **APIs & Services → Credentials → Create Credentials → OAuth client ID**
5. Application type: **Desktop app** → Create → **Download JSON**
6. Rename the downloaded file to `credentials.json` and place it in the project folder

Then go to **APIs & Services → OAuth consent screen → Audience → Test users** and add your Gmail address.

### 6. Run the app

```bash
python3 pdf_unlocker.py
```

On first run, your browser will open asking you to sign in with Google and approve access. This happens only once — a token is saved locally after that.

---

## Build a standalone .app (optional)

To create a double-clickable Mac app (no Terminal needed):

```bash
pip3 install pyinstaller
pyinstaller --onedir --windowed --name "PDF Suite" -y pdf_unlocker.py
cp credentials.json "dist/PDF Suite.app/Contents/MacOS/"
xattr -rd com.apple.quarantine "dist/PDF Suite.app"
```

Then drag `dist/PDF Suite.app` to your Applications folder.

---

## Files in this repo

| File | Purpose |
|---|---|
| `pdf_unlocker.py` | The entire app — UI, unlock logic, PDF extraction, Google Sheets |
| `config.example.json` | Template for your Sheet IDs — copy to `config.json` and fill in |
| `build_app.sh` | Script to build the standalone `.app` |
| `README.md` | This guide |

**Not included (you create these yourself):**

| File | Purpose |
|---|---|
| `config.json` | Your personal Sheet IDs |
| `credentials.json` | Downloaded from Google Cloud Console |

---

## How the Google Sheet password lookup works

The app fetches your password sheet as CSV and matches the PDF filename (without extension) to Column A. Example: a file named `BankStatement_Jan.pdf` looks for a row where Column A = `BankStatement_Jan` and uses Column B as the password.

---

## Troubleshooting

**`credentials.json not found`**
→ Make sure the file is in the same folder as `pdf_unlocker.py`

**`Error 403: access_denied`**
→ Go to Google Cloud Console → OAuth consent screen → Audience → add your Gmail as a test user

**`No transaction table found`**
→ The PDF may have a different table format. Currently optimised for Indian bank statements with standard transaction table layouts.

**Token expired**
→ Delete `~/.pdfsuite_token.json` and run again to re-authenticate

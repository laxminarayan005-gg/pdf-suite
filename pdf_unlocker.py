"""
PDF Suite — Unlock & Convert
Batch PDF password removal + PDF → Excel conversion in one app.
"""

import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext
import pikepdf
import pdfplumber
import pandas as pd
import os
import urllib.request
import csv
import io
import threading
import re
import sys
import json
from pathlib import Path
from datetime import datetime

# ─── Constants ────────────────────────────────────────────────────────────────

def _load_config():
    config_path = Path(__file__).parent / "config.json"
    if not config_path.exists():
        raise FileNotFoundError(
            "config.json not found. Copy config.example.json → config.json "
            "and fill in your Google Sheet IDs."
        )
    return json.loads(config_path.read_text())

try:
    _cfg = _load_config()
    _PASSWORD_SHEET_ID = _cfg["password_sheet_id"]
    _OUTPUT_SHEET_ID   = _cfg["output_sheet_id"]
except Exception as _e:
    _PASSWORD_SHEET_ID = ""
    _OUTPUT_SHEET_ID   = ""

SHEET_CSV_URL = (
    f"https://docs.google.com/spreadsheets/d/{_PASSWORD_SHEET_ID}/export?format=csv"
)

DATE_RE            = re.compile(r'^\d{2}/\d{2}/\d{4}$')
NUM_RE             = re.compile(r'^\d[\d,]*\.\d{2}$')
STOP_SECTION_WORDS = {"summary", "relationship", "nominee"}
HEADER_MARKERS     = {"txn", "narration", "withdrawals", "deposits", "closing"}

C = {
    "bg":         "#EFF6FF",   # light blue (blue-50)
    "header_bg":  "#1E3A5F",   # deep navy
    "header_fg":  "#F9FAFB",
    "sub_fg":     "#93C5FD",   # soft blue subtitle
    "label_fg":   "#1E3A5F",   # navy labels
    "unlock":     "#7F1D1D",   # deep crimson
    "unlock_h":   "#991B1B",   # hover
    "excel":      "#14532D",   # deep forest green
    "excel_h":    "#166534",   # hover
    "inact_bg":   "#DBEAFE",   # blue-100
    "inact_fg":   "#2563EB",   # blue-600
    "inact_h":    "#BFDBFE",   # blue-200
    "log_bg":     "#0F172A",   # slate-900
    "log_fg":     "#E2E8F0",
    "entry_bg":   "#FFFFFF",
    "entry_fg":   "#1E3A5F",
    "border":     "#93C5FD",   # blue-300
}

# ─── Icon — merged PDF + Excel theme ──────────────────────────────────────────

def make_icon(root):
    try:
        from PIL import Image, ImageDraw, ImageFont, ImageTk

        S     = 128
        img   = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        d     = ImageDraw.Draw(img)
        RED   = "#7F1D1D"
        GREEN = "#14532D"
        WHITE = "#FFFFFF"
        PAD   = 4    # inset so antialiased edge looks clean

        # ── Circle: left half red, right half green ───────────────────────────
        box = [PAD, PAD, S - PAD, S - PAD]
        d.pieslice(box, start=90,  end=270, fill=RED)    # left semicircle
        d.pieslice(box, start=270, end=90,  fill=GREEN)  # right semicircle

        # Thin white dividing line down the centre
        mid = S // 2
        d.line([mid, PAD + 2, mid, S - PAD - 2], fill="#FFFFFF60", width=2)

        # Subtle outer ring
        d.ellipse([PAD, PAD, S - PAD, S - PAD],
                  outline="#FFFFFF25", width=2)

        # ── Fonts ─────────────────────────────────────────────────────────────
        try:
            f_icon = ImageFont.truetype("/System/Library/Fonts/Helvetica.ttc", 11)
            f_lbl  = ImageFont.truetype("/System/Library/Fonts/Helvetica.ttc", 12)
        except Exception:
            f_icon = f_lbl = ImageFont.load_default()

        # ── LEFT (red) — open padlock ─────────────────────────────────────────
        lx = mid // 2   # centre of left half = 32

        # Shackle arc (open — tilted right)
        d.arc([lx - 11, 22, lx + 11, 46], start=210, end=360,
              fill=WHITE, width=4)

        # Lock body
        d.rounded_rectangle([lx - 13, 44, lx + 13, 64],
                            radius=3, fill=WHITE)

        # Keyhole
        d.ellipse([lx - 4, 50, lx + 4, 58], fill=RED)
        d.rectangle([lx - 2, 55, lx + 2, 62], fill=RED)

        # Label
        d.text((lx, 72), "PDF", fill="#FFCCCC", font=f_lbl, anchor="mm")

        # ── RIGHT (green) — spreadsheet grid ─────────────────────────────────
        rx = mid + mid // 2   # centre of right half = 96

        gx0, gy0, gx1, gy1 = rx - 22, 20, rx + 22, 66
        # Border
        d.rounded_rectangle([gx0, gy0, gx1, gy1],
                            radius=3, outline=WHITE, width=2)
        # Header row
        d.rounded_rectangle([gx0 + 2, gy0 + 2, gx1 - 2, gy0 + 13],
                            radius=2, fill="#1E7A43")
        # 2 column dividers
        cw = (gx1 - gx0) // 3
        for i in (1, 2):
            d.line([gx0 + i * cw, gy0 + 2, gx0 + i * cw, gy1 - 2],
                   fill=WHITE, width=1)
        # 3 row dividers
        rh = (gy1 - gy0 - 15) // 3
        for i in range(1, 4):
            d.line([gx0 + 2, gy0 + 15 + i * rh, gx1 - 2, gy0 + 15 + i * rh],
                   fill=WHITE, width=1)

        # Label
        d.text((rx, 72), "XLS", fill="#CCFFDD", font=f_lbl, anchor="mm")

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        photo = ImageTk.PhotoImage(Image.open(buf))
        root.iconphoto(True, photo)
        root._icon = photo
    except Exception:
        pass

# ─── Unlock logic ─────────────────────────────────────────────────────────────

def fetch_passwords():
    with urllib.request.urlopen(SHEET_CSV_URL, timeout=10) as r:
        content = r.read().decode("utf-8")
    reader = csv.reader(io.StringIO(content))
    next(reader, None)
    return {
        row[0].strip().lower(): row[1].strip()
        for row in reader if len(row) >= 2 and row[0].strip()
    }


def is_locked(path):
    try:
        with pikepdf.open(path):
            return False
    except pikepdf.PasswordError:
        return True
    except Exception:
        return False


def run_unlock(folder, log, done):
    pdfs   = [f for f in os.listdir(folder) if f.lower().endswith(".pdf")]
    locked = [f for f in pdfs if is_locked(os.path.join(folder, f))]

    if not locked:
        log("No locked PDFs found in folder.", "orange"); done(); return

    log(f"Found {len(locked)} locked PDF(s). Fetching passwords from Google Sheet…")
    try:
        pwd_map = fetch_passwords()
        log(f"Loaded {len(pwd_map)} entries from sheet.", "green")
    except Exception as e:
        log(f"Failed to fetch sheet: {e}", "red"); done(); return

    ok = fail = 0
    for fname in sorted(locked):
        stem     = os.path.splitext(fname)[0].lower()
        src      = os.path.join(folder, fname)
        out_name = os.path.splitext(fname)[0] + "_unlocked.pdf"
        dst      = os.path.join(folder, out_name)
        pwd      = pwd_map.get(stem, "")
        try:
            with pikepdf.open(src, password=pwd) as pdf:
                pdf.save(dst)
            log(f"✔  {fname}  →  {out_name}", "green"); ok += 1
        except pikepdf.PasswordError:
            log(f"✘  {fname}  →  wrong/missing password", "red"); fail += 1
        except Exception as e:
            log(f"✘  {fname}  →  {e}", "red"); fail += 1

    log(f"\nDone — {ok} unlocked, {fail} failed.")
    done()

# ─── PDF → Excel logic ────────────────────────────────────────────────────────

def _group_lines(words, y_tol=3):
    if not words:
        return []
    lines, cur, cur_top = [], [], words[0]["top"]
    for w in words:
        if abs(w["top"] - cur_top) <= y_tol:
            cur.append(w)
        else:
            lines.append(sorted(cur, key=lambda x: x["x0"]))
            cur, cur_top = [w], w["top"]
    lines.append(sorted(cur, key=lambda x: x["x0"]))
    return lines


def _find_header(lines):
    for i, line in enumerate(lines):
        tokens = {w["text"].lower() for w in line}
        if HEADER_MARKERS.issubset(tokens) or (
            "narration" in tokens and ("txn" in tokens or "date" in tokens)
        ):
            bounds = {}
            for w in line:
                t = w["text"].lower()
                if t in ("txn", "date"):
                    bounds["date"] = min(bounds.get("date", w["x0"]), w["x0"])
                elif t == "narration":
                    bounds["narration"] = w["x0"]
                elif "withdrawal" in t:
                    bounds["withdrawals"] = w["x0"]
                elif "deposit" in t:
                    bounds["deposits"] = w["x0"]
                elif "closing" in t or (t == "balance" and "deposits" in bounds):
                    bounds["balance"] = w["x0"]
            if len(bounds) >= 4:
                return i, bounds
    return None, None


def _assign_col(x0, bounds):
    if x0 >= bounds.get("balance",     999): return "balance"
    if x0 >= bounds.get("deposits",    999): return "deposits"
    if x0 >= bounds.get("withdrawals", 999): return "withdrawals"
    return "narration"


def _place(w, cur, bounds):
    text = w["text"].strip()
    if not text:
        return
    col = _assign_col(w["x0"], bounds)
    if col == "balance"     and NUM_RE.match(text): cur["balance"]     = text
    elif col == "deposits"  and NUM_RE.match(text): cur["deposits"]    = text
    elif col == "withdrawals" and NUM_RE.match(text): cur["withdrawals"] = text
    else:
        if not DATE_RE.match(text) or w["x0"] > bounds.get("narration", 100):
            cur["narration"].append(text)


def _parse_lines(lines, header_idx, bounds):
    txns, cur = [], None
    for line in lines[header_idx + 1:]:
        if not line:
            continue
        if {w["text"].lower() for w in line} & STOP_SECTION_WORDS:
            break
        first = line[0]["text"].strip()
        in_date_col = line[0]["x0"] < (bounds.get("date", 55) + 40)
        if DATE_RE.match(first) and in_date_col:
            if cur: txns.append(cur)
            cur = {"date": first, "narration": [], "withdrawals": "", "deposits": "", "balance": ""}
            for w in line[1:]: _place(w, cur, bounds)
        elif cur:
            for w in line: _place(w, cur, bounds)
    if cur: txns.append(cur)
    return [{"Txn Date": t["date"], "Narration": " ".join(t["narration"]),
             "Withdrawals": t["withdrawals"], "Deposits": t["deposits"],
             "Closing Balance": t["balance"]} for t in txns]


def extract_transactions(pdf_path):
    all_rows, bounds, found = [], None, False
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=2, y_tolerance=2)
            lines = _group_lines(words)
            if not found:
                idx, b = _find_header(lines)
                if idx is not None:
                    bounds, found = b, True
                    all_rows.extend(_parse_lines(lines, idx, bounds))
            else:
                idx, b = _find_header(lines)
                start, bnd = (idx, b) if idx is not None else (-1, bounds)
                all_rows.extend(_parse_lines(lines, start, bnd))

    if not all_rows:
        raise ValueError("No transaction table found in this PDF.")

    df = pd.DataFrame(all_rows)
    for col in ["Withdrawals", "Deposits", "Closing Balance"]:
        df[col] = pd.to_numeric(
            df[col].str.replace(",", "", regex=False).replace("", None),
            errors="coerce"
        )
    df["Amount"] = df["Deposits"].fillna(0) - df["Withdrawals"].fillna(0)
    return df[["Txn Date", "Narration", "Amount", "Closing Balance"]]


def save_excel(df, pdf_path):
    out = os.path.join(
        os.path.dirname(pdf_path),
        os.path.splitext(os.path.basename(pdf_path))[0] + ".xlsx"
    )
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Transactions")
        ws = writer.sheets["Transactions"]
        from openpyxl.styles import Font, PatternFill, Alignment

        hfill = PatternFill("solid", fgColor="1A5C38")
        hfont = Font(color="FFFFFF", bold=True)
        afill = PatternFill("solid", fgColor="F0FDF4")

        for cell in ws[1]:
            cell.fill = hfill; cell.font = hfont
            cell.alignment = Alignment(horizontal="center")

        amt_col = next((c.column for c in ws[1] if c.value == "Amount"), None)
        for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
            if i % 2 == 0:
                for cell in row: cell.fill = afill
            if amt_col:
                c = ws.cell(row=i, column=amt_col)
                if isinstance(c.value, (int, float)):
                    c.number_format = '#,##0.00;[Red]-#,##0.00'
                    c.font = Font(color="1A7A3E", bold=True) if c.value >= 0 \
                             else Font(color="C0392B", bold=True)

        for col in ws.columns:
            w = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(w + 4, 80)
    return out


# ─── Google Sheets append ─────────────────────────────────────────────────────

OUTPUT_SHEET_ID = _OUTPUT_SHEET_ID
GSHEET_SCOPES   = ["https://www.googleapis.com/auth/spreadsheets"]
TOKEN_PATH      = Path.home() / ".pdfsuite_token.json"

def _find_credentials():
    """Search common locations for credentials.json."""
    candidates = [
        Path(__file__).parent / "credentials.json",                          # VS Code / terminal
        Path(sys.executable).parent / "credentials.json",                    # .app bundle MacOS/
        Path(os.environ.get("RESOURCEPATH", "")) / "credentials.json",      # PyInstaller resources
        Path.home() / ".pdfsuite" / "credentials.json",                     # user home fallback
    ]
    for p in candidates:
        if p.exists():
            return p
    # Return default path for error message
    return Path(__file__).parent / "credentials.json"

CREDS_PATH = _find_credentials()

GSHEET_HEADERS  = ["Imported At", "Folder Name", "File Name",
                   "Txn Date", "Narration", "Amount", "Closing Balance"]


def _get_gsheet_creds():
    """Return valid Google OAuth2 credentials, triggering browser auth if needed."""
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import Request

    creds = None
    if TOKEN_PATH.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN_PATH), GSHEET_SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not CREDS_PATH.exists():
                raise FileNotFoundError(
                    "credentials.json not found.\n"
                    "Download it from Google Cloud Console → APIs & Services → "
                    "Credentials → OAuth 2.0 Client (Desktop) and place it in:\n"
                    f"{APP_DIR}"
                )
            flow = InstalledAppFlow.from_client_secrets_file(
                str(CREDS_PATH), GSHEET_SCOPES
            )
            creds = flow.run_local_server(port=0)
        TOKEN_PATH.write_text(creds.to_json())
    return creds


def append_to_gsheet(all_rows, log):
    """Append all collected rows in a single API call to avoid position conflicts."""
    try:
        import gspread
        creds  = _get_gsheet_creds()
        client = gspread.authorize(creds)
        ws     = client.open_by_key(OUTPUT_SHEET_ID).sheet1

        # Write header once if sheet is completely empty
        if not ws.row_values(1):
            ws.append_row(GSHEET_HEADERS, value_input_option="USER_ENTERED")

        ws.append_rows(all_rows, value_input_option="USER_ENTERED")
        log(f"↳ {len(all_rows)} rows appended to Google Sheet", "green")

    except FileNotFoundError as e:
        log(f"↳ Google Sheet skipped — {e}", "orange")
    except Exception as e:
        log(f"↳ Google Sheet error: {e}", "orange")


def run_convert(folder, log, done):
    pdfs     = [f for f in os.listdir(folder) if f.lower().endswith(".pdf")]
    unlocked = [f for f in pdfs if not is_locked(os.path.join(folder, f))]

    if not unlocked:
        log("No unlocked PDFs found in folder.", "orange"); done(); return

    log(f"Found {len(unlocked)} unlocked PDF(s). Converting…\n")
    folder_name  = os.path.basename(folder.rstrip("/\\"))
    ok = fail    = 0
    all_gsheet_rows = []
    imported_at  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    for fname in sorted(unlocked):
        path = os.path.join(folder, fname)
        try:
            df   = extract_transactions(path)
            out  = save_excel(df, path)
            stem = os.path.splitext(fname)[0]
            log(f"✔  {fname}  →  {os.path.basename(out)}  ({len(df)} rows)", "green")

            for _, row in df.iterrows():
                all_gsheet_rows.append([
                    imported_at,
                    folder_name,
                    stem,
                    str(row["Txn Date"]),
                    str(row["Narration"]),
                    float(row["Amount"])          if pd.notna(row["Amount"])          else "",
                    float(row["Closing Balance"]) if pd.notna(row["Closing Balance"]) else "",
                ])
            ok += 1
        except Exception as e:
            log(f"✘  {fname}  →  {e}", "red"); fail += 1

    log(f"\nDone — {ok} converted, {fail} failed.")

    if all_gsheet_rows:
        log(f"Pushing {len(all_gsheet_rows)} rows to Google Sheet…")
        append_to_gsheet(all_gsheet_rows, log)

    done()

# ─── Clickable Frame (replaces tk.Button — respects bg on macOS) ──────────────

class ClickFrame(tk.Frame):
    """A tk.Frame that behaves like a button, honouring bg on all platforms."""
    def __init__(self, parent, bg, hover_bg, command, **kwargs):
        super().__init__(parent, bg=bg, cursor="hand2", **kwargs)
        self._bg       = bg
        self._hover_bg = hover_bg
        self._cmd      = command
        self._labels   = []
        self.bind("<Button-1>",  self._click)
        self.bind("<Enter>",     self._enter)
        self.bind("<Leave>",     self._leave)

    def add_label(self, text, font, fg, pady=0):
        lbl = tk.Label(self, text=text, font=font, fg=fg,
                       bg=self._bg, cursor="hand2")
        lbl.pack(pady=pady)
        lbl.bind("<Button-1>", self._click)
        lbl.bind("<Enter>",    self._enter)
        lbl.bind("<Leave>",    self._leave)
        self._labels.append(lbl)
        return lbl

    def set_bg(self, bg, hover_bg=None):
        self._bg       = bg
        self._hover_bg = hover_bg or bg
        self.config(bg=bg)
        for lbl in self._labels:
            lbl.config(bg=bg)

    def set_fg(self, fg):
        for lbl in self._labels:
            lbl.config(fg=fg)

    def _click(self, _=None):
        if self._cmd:
            self._cmd()

    def _enter(self, _=None):
        self.config(bg=self._hover_bg)
        for lbl in self._labels:
            lbl.config(bg=self._hover_bg)

    def _leave(self, _=None):
        self.config(bg=self._bg)
        for lbl in self._labels:
            lbl.config(bg=self._bg)


# ─── UI ───────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF Suite")
        self.geometry("640x580")
        self.resizable(False, False)
        self.configure(bg=C["bg"])
        make_icon(self)

        self.folder_var = tk.StringVar()
        self.mode       = "unlock"
        self._running   = False
        self._anim_id   = None

        self._build()

    # ── Build ─────────────────────────────────────────────────────────────────

    def _build(self):
        # Header
        hdr = tk.Frame(self, bg=C["header_bg"], height=62)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="PDF Suite", bg=C["header_bg"], fg=C["header_fg"],
                 font=("Helvetica", 17, "bold")).pack(side="left", padx=20, pady=16)
        tk.Label(hdr, text="Unlock  ·  Convert to Excel",
                 bg=C["header_bg"], fg=C["sub_fg"],
                 font=("Helvetica", 10)).pack(side="left", pady=22)

        body = tk.Frame(self, bg=C["bg"], padx=22, pady=16)
        body.pack(fill="both", expand=True)

        # ── Folder selector ───────────────────────────────────────────────────
        tk.Label(body, text="PDF Folder", bg=C["bg"], fg=C["label_fg"],
                 font=("Helvetica", 10, "bold")).pack(anchor="w")

        fr = tk.Frame(body, bg=C["bg"])
        fr.pack(fill="x", pady=(5, 16))

        self.folder_entry = tk.Entry(
            fr, textvariable=self.folder_var,
            font=("Helvetica", 11),
            bg=C["entry_bg"], fg=C["entry_fg"],
            insertbackground=C["entry_fg"],
            relief="flat", bd=0, highlightthickness=1,
            highlightbackground=C["border"], highlightcolor=C["label_fg"]
        )
        self.folder_entry.pack(side="left", fill="x", expand=True, ipady=7)

        browse_btn = ClickFrame(fr, bg=C["inact_bg"], hover_bg=C["inact_h"],
                                command=self._browse)
        browse_btn.add_label("Browse", ("Helvetica", 10), C["label_fg"],
                             pady=7)
        browse_btn.pack(side="left", padx=(8, 0), ipadx=14)

        # ── Mode cards ────────────────────────────────────────────────────────
        tk.Label(body, text="Select Mode", bg=C["bg"], fg=C["label_fg"],
                 font=("Helvetica", 10, "bold")).pack(anchor="w")

        cards = tk.Frame(body, bg=C["bg"])
        cards.pack(fill="x", pady=(5, 14))

        self.card_unlock = self._make_card(
            cards, "🔓", "Unlock PDFs",
            "Finds locked PDFs · removes passwords via Google Sheet",
            lambda: self._set_mode("unlock")
        )
        self.card_unlock.pack(side="left", fill="both", expand=True, padx=(0, 6))

        self.card_excel = self._make_card(
            cards, "📊", "Convert to Excel",
            "Finds unlocked PDFs · extracts transactions to .xlsx",
            lambda: self._set_mode("excel")
        )
        self.card_excel.pack(side="left", fill="both", expand=True, padx=(6, 0))

        self._refresh_cards()

        # ── Run button (ClickFrame so colour works on macOS) ──────────────────
        self.run_btn = ClickFrame(body, bg=C["unlock"],
                                  hover_bg=C["unlock_h"], command=self._run)
        self.run_btn_lbl = self.run_btn.add_label(
            "", ("Helvetica", 13, "bold"), "white", pady=13
        )
        self.run_btn.pack(fill="x", pady=(0, 10))
        self._refresh_run_btn()

        # ── Progress bar ──────────────────────────────────────────────────────
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("S.Horizontal.TProgressbar",
                        troughcolor=C["inact_bg"], background=C["unlock"],
                        darkcolor=C["unlock"], lightcolor=C["unlock"],
                        bordercolor=C["inact_bg"], thickness=6)
        self.progress = ttk.Progressbar(body, mode="indeterminate",
                                        style="S.Horizontal.TProgressbar")
        self.progress.pack(fill="x", pady=(0, 4))

        self.status_lbl = tk.Label(body, text="", bg=C["bg"],
                                   fg=C["sub_fg"], font=("Helvetica", 9))
        self.status_lbl.pack(anchor="w", pady=(0, 8))

        # ── Log ───────────────────────────────────────────────────────────────
        tk.Label(body, text="Log", bg=C["bg"], fg=C["label_fg"],
                 font=("Helvetica", 10, "bold")).pack(anchor="w")
        self.log_box = scrolledtext.ScrolledText(
            body, height=9, state="disabled",
            font=("Courier", 10), bg=C["log_bg"], fg=C["log_fg"],
            relief="flat", bd=0, insertbackground="white"
        )
        self.log_box.pack(fill="both", expand=True)
        self.log_box.tag_config("green",  foreground="#4ADE80")
        self.log_box.tag_config("red",    foreground="#F87171")
        self.log_box.tag_config("orange", foreground="#FBBF24")

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _make_card(self, parent, emoji, title, desc, cmd):
        card = ClickFrame(parent, bg=C["inact_bg"],
                          hover_bg=C["inact_h"], command=cmd)
        card.add_label(emoji, ("Helvetica", 24), C["label_fg"], pady=(14, 2))
        card.add_label(title, ("Helvetica", 11, "bold"), C["label_fg"])
        card.add_label(desc,  ("Helvetica", 8),  C["sub_fg"],  pady=(3, 14))
        return card

    def _refresh_cards(self):
        u_active = self.mode == "unlock"
        self.card_unlock.set_bg(
            C["unlock"] if u_active else C["inact_bg"],
            C["unlock_h"] if u_active else C["inact_h"]
        )
        self.card_unlock.set_fg("white" if u_active else C["inact_fg"])

        x_active = not u_active
        self.card_excel.set_bg(
            C["excel"] if x_active else C["inact_bg"],
            C["excel_h"] if x_active else C["inact_h"]
        )
        self.card_excel.set_fg("white" if x_active else C["inact_fg"])

    def _refresh_run_btn(self):
        if self.mode == "unlock":
            self.run_btn.set_bg(C["unlock"], C["unlock_h"])
            self.run_btn_lbl.config(text="🔓   Unlock PDFs")
        else:
            self.run_btn.set_bg(C["excel"], C["excel_h"])
            self.run_btn_lbl.config(text="📊   Convert to Excel")
        self.run_btn._cmd = self._run

    # ── Interactions ──────────────────────────────────────────────────────────

    def _set_mode(self, mode):
        self.mode = mode
        self._refresh_cards()
        self._refresh_run_btn()

    def _browse(self):
        path = filedialog.askdirectory(title="Select PDF folder")
        if path:
            self.folder_var.set(path)

    def _log(self, msg, color=None):
        def _do():
            self.log_box.config(state="normal")
            self.log_box.insert("end", msg + "\n", color or "")
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        self.after(0, _do)

    def _clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    def _start_anim(self, base):
        self._running   = True
        self._anim_base = base
        self._anim_tick = 0
        self.progress.start(10)
        self._tick()

    def _tick(self):
        if not self._running:
            return
        dots = "." * (self._anim_tick % 4)
        self.status_lbl.config(text=self._anim_base + dots)
        self._anim_tick += 1
        self._anim_id = self.after(350, self._tick)

    def _stop_anim(self, msg):
        self._running = False
        if self._anim_id:
            self.after_cancel(self._anim_id)
        self.progress.stop()
        self.progress.config(mode="determinate")
        self.progress["value"] = 100
        self.status_lbl.config(text=f"✔  {msg}", fg="#166534")
        self._refresh_run_btn()

    def _run(self):
        folder = self.folder_var.get().strip()
        if not folder or not os.path.isdir(folder):
            self._log("⚠  Please select a valid folder first.", "orange")
            return

        self._clear_log()
        self.run_btn.set_bg(C["inact_bg"], C["inact_bg"])
        self.run_btn_lbl.config(text="Running…", fg=C["sub_fg"])
        self.run_btn._cmd = None
        self.progress.config(mode="indeterminate")

        if self.mode == "unlock":
            self._start_anim("Unlocking PDFs")
            threading.Thread(
                target=run_unlock,
                args=(folder, self._log,
                      lambda: self.after(0, lambda: self._stop_anim("Unlock complete"))),
                daemon=True
            ).start()
        else:
            self._start_anim("Converting to Excel")
            threading.Thread(
                target=run_convert,
                args=(folder, self._log,
                      lambda: self.after(0, lambda: self._stop_anim("Conversion complete"))),
                daemon=True
            ).start()


if __name__ == "__main__":
    App().mainloop()

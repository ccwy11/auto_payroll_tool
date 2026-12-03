# -*- coding: utf-8 -*-
"""
HK Payroll & Attendance Helper — Streamlit single-file app v3.0.0
Monthly flow:
  1. Attendance — xlsx FIRST: import the WeChat daily report; names not in the
     master are confirmed/created on the spot (no more silent skips); unpaired-punch
     days are highlighted for a manual fix; total daily hours rounded to nearest 15 min
  2. Channel sales (if needed for T-1 commission)
  3. Monthly Calculation → human-readable summary FIRST (proof-read with Grok)
  4. Save ledger → Audit / proof pack → Batch PDF payslips
Run:  streamlit run hk_payroll_app_v3_0.py
Data persisted in ./payroll_data/ (next to this script) as CSV files.

v3.3.0 (Google Sheets sync):
  - NEW: Monthly Summary page → "Google Sheets sync" box. One-click push of (a) the full
    monthly-summary ledger table and (b) the human-readable review block to a Google Sheet,
    so both can be read online from any device (phone included) instead of only on the laptop.
    Uses a Google service account (JSON pasted once, stored locally in payroll_data/) via
    gspread — run "pip install gspread google-auth" first, and share the sheet with the
    service-account email as Editor.

v3.3.1 (HTML report export):
  - NEW Monthly Summary → "🗂 Export HTML report": writes one styled payroll_YYYY-MM.html
    (summary table + human-readable block) into any folder the laptop already syncs
    (Google Drive / OneDrive / iCloud) — the sync client uploads it; readable in any phone
    browser, forwardable via WhatsApp/email. Also adds an in-browser download of the same HTML.
  - Google Sheets sync URL field no longer resets after saving settings.

v3.2.0 (exact payslip PDF + Gmail delivery):
  - Payslip PDF rebuilt to replicate the team's Excel-generated payslip EXACTLY: plain
    black-on-white grid tables with grey section bars (SEVENS header + shop address,
    Employee Information & Attendance, Earnings & Deductions with the MPF line listed under
    earnings and Gross / Total Deductions / Net Salary on the right, Note, Payment Record).
  - NEW: per-employee email on the master + one-button Gmail send on the Payslip Generator
    page (SMTP via smtp.gmail.com with a Gmail app password; sender credentials stored
    locally in payroll_data/gmail_config.json). Each employee receives their own PDF.
  - The restaurant's Chinese name removed from the UI.

v3.1.1 (payslip addon pages):
  - NEW sidebar pages (standalone audit / continuous-contract review tools — not part of the
    monthly flow): "📊 10. Data (addon)" — flat employee-month table (hours, every payslip
    line, note, payments, status, CSV export), and "🧾 11. Payslip Generator (addon)" — live
    preview of exactly what the PDF prints + single-PDF / batch-ZIP generation.
  - Saved-ledger payslips (Audit / Export pages) now print full name, job title and join date.

v3.1.0 (Excel-style payslip generator):
  - PDF payslips rebuilt to mirror the team's Batch_Payslip_Generator Excel: header with shop
    address, "PAYSLIP — Month Year", Employee Information & Attendance box (full name, job title,
    join date, Actual WK / Monthly WK / Extra-Absence H signed), two-column Earnings & Deductions
    with detailed labels ("Overtime 16 h × $70" …), Gross Salary / Total Deductions / Net Salary,
    auto Note in the team's style, and a Payment Record box (Paid Date / Amount Paid / Remark,
    Total paid / Outstanding) — partial payments supported.
  - NEW data stores: payments (per employee-month payment rows) and payslip_lines (custom
    earning/deduction lines + note override per employee-month) — managed on page 7, printed on
    that month's payslips; the payslip net adjusts automatically.
  - NEW master fields: full_name (legal name for payslips, falls back to short name) and job_title.
  - NEW: month status (In progress / Paid) maintained on the Monthly Summary page (Month_Log
    style); re-saving a calculation preserves the existing status.

v3.0.4 (auto-OT for hours beyond expected):
  - fixed_monthly / hybrid_prestart: when actual rounded hours exceed the month's expected
    hours, the EXCESS is now paid automatically as OT (excess × ot_rate if set, else hour
    value rate = basic ÷ expected hours) — on top of the full month basic. Requested after
    the October review showed e.g. Angie 263.5h vs 247.5 expected with no OT line.
  - The manual "OT hours" input (batch CSV / single mode) now means EXTRA OT on top of the
    auto-calculated excess. Hourly staff are unchanged (their rate already covers every hour).

v3.0.3 (commission lag fix):
  - Channel-sales commission lag corrected from T-2 to T-1: payroll for month M now pulls sales
    of month M-1 (October 2026 payroll uses September 2026 sales). Requested after the 10/26
    payroll run showed August where September was expected. All labels / info boxes / the
    Channel Sales "used for payroll of" hint updated accordingly. Per-employee manual sales
    override in the batch CSV still works when a one-off month needs something different.

v3.0.2 (manual update tab):
  - NEW: Attendance → "🔧 Update Records" tab — pick employee / month / record (flagged rows first,
    marked ⚠), edit Start / End / Break / Notes, Save replaces the record (Monthly Calculation picks
    it up on the next run); includes a Delete button and a direct hours field for monthly-total rows.
    Uses only selectbox + inputs, so it works on Streamlit versions WITHOUT st.data_editor.
  - The "All Records / Delete" tab now detects a missing st.data_editor (old Streamlit) and points to
    the new tab instead of crashing with AttributeError.

v3.0.1 (import fixes from first live test):
  - FIX: the inline create-employee form no longer crashes on rerun (Streamlit forbids value=
    on a keyed widget once the key exists) — defaults are applied via helpers instead.
  - NEW: package-appropriate defaults in the create form — hourly: hours/day 0, hourly rate 75,
    monthly basic 0 (fixed_monthly / hybrid_prestart: hours/day 8). Switching the package
    selector resets the fields to those defaults.
  - FIX: unpaired-punch review replaced with an explicit per-day fixer — pick the day, type the
    missing Start/End, "Save fix". The fix is remembered for the session, written on import as a
    REPLACEMENT row (noted "corrected after review (was: …)"), and the remaining days import as
    0h flagged for later correction in Manual Entry. (The old data_editor edits were lost on rerun.)

v3.0.0 (xlsx-first import rewrite):
  - NEW: WeChat import reads the 打卡详情 sheet (one row per punch) instead of the
    fixed-column 概况 sheet — any number of in/out segments per day, immune to column shifts.
  - NEW: names not in the employee master are NO LONGER skipped: the import asks you to
    map the name to a master entry (closest match suggested), create the employee inline
    (minimal fields, full details editable later in the master), or skip. Mappings are
    remembered in name_aliases.csv (blank master_name = skipped for the month); e.g.
    "puji" auto-resolves to "Pujiati" from the second import on.
  - NEW: punches are paired by TIME ORDER within each day (the 打卡类型 in/out label is
    unreliable — every lone punch is labelled 上班). An odd leftover punch flags the day
    (never auto-paired across days); you key in the missing punch and the day recomputes.
  - Unchanged: monthly calculation, MPF, channel-sales T-2, human summary, audit,
    proof pack, batch PDF payslips, history.

v2.5.4 (crash & correctness fixes):
  - FIX: Attendance monthly-totals paste no longer swallows skipped-line errors -
    errors are shown AND carried into the flash message, so nothing is lost on rerun.
  - FIX: pandas FutureWarning on concat with empty/all-NA frames (save_months,
    add_attendance, add_monthly_total_hours, save_channel_sales, log_history,
    employee form/CSV saves) via a shared concat_rows helper - future-proof for pandas 3.
  - FIX: payslip PDF no longer silently drops lines when a payslip overflows one page -
    it continues on page 2, so NET PAY is always printed.
  - FIX: MPF statutory min/max relevant income applied to the basic-salary MPF basis:
    employee contribution is 0 when monthly basic < HK$7,100; both sides are capped at
    5% x HK$30,000 (= HK$1,500) above the maximum relevant income level.

v2.5.2 (total-hours paste + batch PDF):
  - NEW: Attendance Manual Entry — paste monthly total hours for people without daily
    punches (Lisa / Willy / hourly staff). Format: Employee | YYYY-MM | total_hours
    Creates one synthetic attendance row for that month (replaces any existing total row).
  - NEW: Batch PDF payslips — simple clean English 1-page layout from saved ledger
    (or live calc). Download as ZIP of individual PDFs. Works for whole month or one person.
  - PDF uses the same numbers as the human summary / ledger (no re-calculation drift).

v2.5.1 (human-readable summary + Audit + Grok proof pack):
  - Human-readable multi-line component summary shown first after calculation.
  - Audit view + Grok proof pack (attendance + human + JSON).

v2.4.x: team filter, channel sales T-2, open-name subsidy/deduction, full-month basic
  + shortfall carry, continuous-contract helper.
"""

import io
import json
import math
import os
import re
import calendar
import zipfile
import difflib
import textwrap
from collections import defaultdict
from datetime import datetime, date, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.colors import HexColor, black, white
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False


# --- old-Streamlit compatibility (v2.4.1) -------------------------------------
# st.rerun() only exists on Streamlit >= 1.19. Older stacks (e.g. anaconda + Python 3.7)
# have st.experimental_rerun() instead; on very old versions neither exists, so we fall
# back to a no-op (page still loads; flash messages appear on the next interaction).
if not hasattr(st, "rerun"):
    st.rerun = getattr(st, "experimental_rerun", None) or (lambda: None)
# -------------------------------------------------------------------------------

_SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = str(_SCRIPT_DIR / "payroll_data")
os.makedirs(DATA_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# HK General Holidays (defaults — verify against gazette each year; editable in app)
# NB: once holidays.json exists it overrides these defaults (use "Load defaults" to add).
# ---------------------------------------------------------------------------
DEFAULT_HOLIDAYS = {
    2025: ["2025-01-01", "2025-01-29", "2025-01-30", "2025-01-31", "2025-04-04",
           "2025-04-18", "2025-04-19", "2025-04-21", "2025-05-01", "2025-05-05",
           "2025-05-31", "2025-07-01", "2025-10-01", "2025-10-07", "2025-10-29",
           "2025-12-25", "2025-12-26"],
    2026: ["2026-01-01", "2026-02-17", "2026-02-18", "2026-02-19", "2026-04-03",
           "2026-04-04", "2026-04-06", "2026-04-07", "2026-05-01", "2026-05-25",
           "2026-06-19", "2026-07-01", "2026-09-26", "2026-10-01", "2026-10-19",
           "2026-12-25", "2026-12-26"],
}


def load_holidays():
    path = os.path.join(DATA_DIR, "holidays.json")
    try:
        with open(path) as f:
            return set(json.load(f))
    except (OSError, ValueError):
        return {d for ds in DEFAULT_HOLIDAYS.values() for d in ds}


def save_holidays(h):
    path = os.path.join(DATA_DIR, "holidays.json")
    with open(path + ".tmp", "w") as f:
        json.dump(sorted(h), f)
    os.replace(path + ".tmp", path)


HOLIDAYS = load_holidays()

# MPF statutory monthly relevant-income thresholds (applied to the basic-salary
# MPF basis this app uses).
MPF_MIN_RELEVANT_INCOME = 7100.0   # below this, the EMPLOYEE contribution is waived
MPF_MAX_RELEVANT_INCOME = 30000.0  # above this, BOTH contributions are capped
# Payslip header address per team (the team on the employee master decides the shop)
TEAM_ADDRESSES = {
    "sevens": "Shop B, Basehall 03, LG/F, 1 Connaught Pl, Central",
    "kuro kare": "Kuro Kare — full address here",
    "meat devil klb": "MEAT DEVIL KLB — full address here",
}
DEFAULT_SHOP_ADDRESS = TEAM_ADDRESSES["sevens"]


def shop_address_for(team):
    t = str(team or "").strip().lower()
    for key, addr in TEAM_ADDRESSES.items():
        if key in t:
            return addr
    return DEFAULT_SHOP_ADDRESS
# ---------------------------------------------------------------------------
# Column definitions
# ---------------------------------------------------------------------------
NUMERIC_EMP_COLS = ["basic_monthly", "hourly_rate", "hours_per_day", "travel_subsidy",
                    "subsidy_amount", "deduction_amount",
                    "ot_rate", "comm_sevens_pct", "comm_meatdevil_pct", "comm_patty_pct",
                    "mpf_employee_pct", "mpf_employer_pct", "outstanding_hours"]
BOOL_EMP_COLS = ["probation", "mpf_started"]
EMP_COLS = [
    "name", "full_name", "job_title", "email", "payment_method", "team", "join_date", "entry_start", "entry_end", "change_reason",
    "package_type", "basic_monthly", "hourly_rate",
    "hours_per_day", "work_pattern", "travel_subsidy",
    "subsidy_name", "subsidy_amount", "deduction_name", "deduction_amount",
    "ot_rate",
    "comm_sevens_pct", "comm_meatdevil_pct", "comm_patty_pct",
    "probation", "shortfall_rule",
    "mpf_employee_pct", "mpf_employer_pct", "mpf_started", "mpf_start_date", "mpf_enrollment_note",
    "outstanding_hours", "notes",
]
ATT_COLS = ["employee", "date", "start", "end", "break_hours",
            "raw_hours", "rounded_hours", "notes"]
HISTORY_COLS = ["timestamp", "employee", "action", "field", "old_value", "new_value", "note"]
INPUT_COLS = ["name", "year", "month",
              "ot_hours", "shortfall_hours", "other_adjustment",
              "extra_subsidy_name", "extra_subsidy_amount",
              "extra_deduction_name", "extra_deduction_amount"]
SALES_COLS = ["year", "month", "sevens_sales", "meatdevil_sales", "patty_sales"]
SUMMARY_COLS = ["year", "month", "employee", "package_type",
                "expected_hours", "actual_hours", "shortfall",
                "outstanding_before", "shortfall_deducted_hours", "outstanding_after",
                "basic_pay", "hourly_pay", "ot_pay",
                "comm_sevens", "comm_meatdevil", "comm_patty", "comm_total", "sales_month",
                "travel", "shortfall_deduction", "other_adjustment",
                "subsidy_name", "subsidy_amount", "extra_subsidy_name", "extra_subsidy_amount",
                "deduction_name", "deduction_amount", "extra_deduction_name", "extra_deduction_amount",
                "total_before_mpf",
                "mpf_employee", "mpf_employer", "total_after_mpf", "status", "saved_at"]
MONEY_COLS = ["basic_pay", "hourly_pay", "ot_pay", "comm_sevens", "comm_meatdevil",
              "comm_patty", "comm_total", "travel", "shortfall_deduction",
              "other_adjustment", "subsidy_amount", "extra_subsidy_amount",
              "deduction_amount", "extra_deduction_amount",
              "total_before_mpf", "mpf_employee", "mpf_employer",
              "total_after_mpf"]
HOUR_COLS = ["expected_hours", "actual_hours", "shortfall", "outstanding_before",
             "shortfall_deducted_hours", "outstanding_after"]
NUM_COLS = (set(NUMERIC_EMP_COLS) | set(MONEY_COLS) | set(HOUR_COLS)
            | {"year", "month", "break_hours", "raw_hours", "rounded_hours", "amount"})

# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def safe_float(val, default=0.0):
    try:
        if val is None or pd.isna(val):
            return default
        return float(val)
    except (TypeError, ValueError):
        return default


def truthy(v):
    return str(v).strip().lower() in ("true", "1", "1.0", "yes", "y", "t")


def hkd(x):
    return f"{safe_float(x):,.2f}"


def round15(h):
    if h is None or pd.isna(h):
        return 0.0
    return math.floor(h * 4 + 0.5) / 4


def norm_date(v):
    """'' for blank; ISO string for valid; ValueError if unparseable.
    ISO input is trusted; anything else (e.g. 1/8/2026 from Excel) is read day-first."""
    s = str(v).strip()
    if s in ("", "nan", "None", "NaT"):
        return ""
    try:
        if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", s):
            return pd.to_datetime(s[:10]).date().isoformat()
        return pd.to_datetime(s, dayfirst=True).date().isoformat()
    except Exception:
        raise ValueError(f"bad date '{s}'")


def to_date(s, fallback=None):
    try:
        return datetime.strptime(str(s)[:10], "%Y-%m-%d").date()
    except ValueError:
        return fallback or date.today()


def read_csv_upload(f):
    """Read an uploaded CSV as all-strings; tries UTF-8 (Excel BOM ok), then Big5/GBK."""
    raw = f.getvalue()
    for enc in ("utf-8-sig", "cp950", "gbk"):
        try:
            df = pd.read_csv(io.BytesIO(raw), dtype=str, keep_default_na=False, encoding=enc)
            df.columns = [str(c).strip() for c in df.columns]
            return df
        except UnicodeDecodeError:
            continue
    raise ValueError("Could not decode the CSV — save it as UTF-8 CSV and retry.")


def show_df(df, **kw):
    """Safe dataframe display — never pass pandas Styler (segfault risk on macOS)."""
    try:
        # Styler objects crash some Streamlit + pyarrow stacks with SIGSEGV
        if hasattr(df, "data"):
            df = df.data
        if hasattr(df, "style") and type(df).__name__ == "Styler":
            df = df.data
        # import check for Styler class
        try:
            from pandas.io.formats.style import Styler
            if isinstance(df, Styler):
                df = df.data
        except Exception:
            pass
        if not isinstance(df, pd.DataFrame):
            df = pd.DataFrame(df)
        df = df.copy()
        # drop kwargs Streamlit may not support
        safe_kw = {k: v for k, v in kw.items() if k in ("column_config", "hide_index", "height", "use_container_width", "width")}
        try:
            st.dataframe(df, use_container_width=True, hide_index=True, **{k: v for k, v in safe_kw.items() if k != "use_container_width"})
        except TypeError:
            try:
                st.dataframe(df, hide_index=True)
            except TypeError:
                st.dataframe(df)
        except Exception:
            # last resort: plain markdown table (never crash the process)
            try:
                st.table(df)
            except Exception:
                st.code(df.to_string(index=False))
    except Exception as ex:
        st.warning(f"Could not render table: {ex}")


def flash(msg, kind="success"):
    st.session_state["_flash"] = (kind, msg)


# ---------------------------------------------------------------------------
# Persistence
# ---------------------------------------------------------------------------
def load_df(name, cols):
    """Load a CSV with predictable types: text -> str ('' when blank), numbers -> float,
    flags -> bool. Missing columns are added with defaults."""
    path = os.path.join(DATA_DIR, f"{name}.csv")
    try:
        df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    except (FileNotFoundError, pd.errors.EmptyDataError):
        return pd.DataFrame(columns=cols)
    for c in cols:
        if c not in df.columns:
            if c in ("mpf_employee_pct", "mpf_employer_pct"):
                df[c] = "5.0"
            elif c in NUM_COLS:
                df[c] = "0"
            else:
                df[c] = ""
    df = df[cols].copy()
    for c in cols:
        if c in NUM_COLS:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
        elif c in BOOL_EMP_COLS:
            df[c] = df[c].map(truthy)
    for c in ("year", "month"):
        if c in cols:
            df[c] = df[c].astype(int)
    return df.reset_index(drop=True)


def save_df(df, name):
    path = os.path.join(DATA_DIR, f"{name}.csv")
    df.to_csv(path + ".tmp", index=False, encoding="utf-8")
    os.replace(path + ".tmp", path)  # atomic: never leaves a half-written file


def concat_rows(a, b):
    """pd.concat that never triggers the empty/all-NA FutureWarning (pandas >= 2.1)
    and is faster for the common append-one-row case."""
    if a is None or len(a) == 0:
        return b.reset_index(drop=True)
    if b is None or len(b) == 0:
        return a.reset_index(drop=True)
    return pd.concat([a, b], ignore_index=True)


def log_history(employee, action, field, old_value, new_value, note=""):
    hist = load_df("employee_history", HISTORY_COLS)
    row = {"timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
           "employee": employee, "action": action, "field": field,
           "old_value": "" if old_value is None else str(old_value),
           "new_value": "" if new_value is None else str(new_value), "note": note}
    save_df(concat_rows(hist, pd.DataFrame([row])), "employee_history")


def backup_zip():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(Path(DATA_DIR).glob("*")):
            if f.suffix in (".csv", ".json"):
                z.write(f, f.name)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Calculation helpers
# ---------------------------------------------------------------------------
def workdays_in_month(year, month, pattern):
    full, half = 0, 0
    for d in range(1, calendar.monthrange(year, month)[1] + 1):
        dt = date(year, month, d)
        if dt.isoformat() in HOLIDAYS:
            continue
        wd = dt.weekday()
        if wd <= 4:
            full += 1
        elif wd == 5 and pattern == "5.5-day":
            half += 1
    return full, half


def expected_hours(year, month, hours_per_day, pattern):
    full, half = workdays_in_month(year, month, pattern)
    return round(full * hours_per_day + half * hours_per_day * 0.5, 2)


def parse_time(s):
    s = str(s).strip()
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p", "%I:%M%p"):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


def compute_raw_hours(start, end, brk):
    s, e = parse_time(start), parse_time(end)
    if not s or not e:
        return None
    sh = s.hour + s.minute / 60
    eh = e.hour + e.minute / 60
    if eh < sh:
        eh += 24
    return round(eh - sh - (brk or 0), 2)


def month_attendance(emp, year, month):
    att = load_df("attendance", ATT_COLS)
    if att.empty:
        return att
    d = pd.to_datetime(att["date"], errors="coerce")
    mask = (att["employee"].str.strip() == str(emp).strip()) & (d.dt.year == year) & (d.dt.month == month)
    return att[mask].copy()

def absent_workdays(ver, year, month):
    """Error-proof check: workdays the calendar expects (Mon-Fri full, Sat half for
    5.5-day, minus gazetted holidays) that have NO attendance record at all.
    Hourly staff are skipped. Returns [(iso_date, expected_hours), ...]."""
    hpd = safe_float(ver.get("hours_per_day"), 8)
    if ver.get("package_type") == "hourly" or hpd <= 0:
        return []
    pattern = ver.get("work_pattern") or "5-day"
    a = month_attendance(ver["name"], year, month)
    punched = {str(d)[:10] for d in a["date"]} if not a.empty else set()
    out = []
    for dd in range(1, calendar.monthrange(year, month)[1] + 1):
        dt = date(year, month, dd)
        if dt.isoformat() in HOLIDAYS:
            continue
        wd = dt.weekday()
        if wd <= 4:
            h = hpd
        elif wd == 5 and pattern == "5.5-day":
            h = hpd * 0.5
        else:
            continue
        if dt.isoformat() not in punched:
            out.append((dt.isoformat(), h))
    return out



def parse_wework_detail(uploaded_file, default_break=0.0):
    """Parse 企业微信 上下班打卡_日报 export (.xlsx) via the 打卡详情 sheet (one row per punch).

    Punches are paired by TIME ORDER within each day (the 打卡类型 in/out label is
    unreliable — lone punches are always labelled 上班). An odd leftover punch flags
    the day in `notes` ("unpaired punch ..."); it is NEVER auto-paired across days.
    Total daily hours (all segments minus default_break) are rounded to the nearest
    15 minutes. No names are skipped for being unknown — the caller resolves them.

    Returns (df, seen_names, skipped):
      df         - attendance rows (ATT_COLS)
      seen_names - {displayed name: set of accounts} for every name in the file
      skipped    - parse problem notes (unreadable date/time rows)"""
    xls = pd.ExcelFile(io.BytesIO(uploaded_file.getvalue()))
    if "打卡详情" not in xls.sheet_names:
        raise ValueError("Sheet '打卡详情' not found — export the WeChat report "
                         "with punch details (打卡详情) included.")
    raw = pd.read_excel(xls, sheet_name="打卡详情", header=None)
    hdr_i = None
    for i in range(min(10, len(raw))):
        if str(raw.iloc[i, 0]).strip() == "日期" and str(raw.iloc[i, 1]).strip() == "姓名":
            hdr_i = i
            break
    if hdr_i is None:
        raise ValueError("Could not find the 打卡详情 header row (日期 / 姓名).")
    hdr = [str(c).strip() for c in raw.iloc[hdr_i].tolist()]

    def col(name):
        return hdr.index(name) if name in hdr else None

    ci_date, ci_name, ci_time = col("日期"), col("姓名"), col("实际打卡时间")
    ci_acct = col("账号")
    if ci_date is None or ci_name is None or ci_time is None:
        raise ValueError("打卡详情 sheet is missing 日期 / 姓名 / 实际打卡时间 columns.")
    EMPTY = ("--", "nan", "", "None")
    groups = defaultdict(list)   # (name, date) -> [(minutes, account)]
    seen, skipped = {}, []
    for _, r in raw.iloc[hdr_i + 1:].iterrows():
        name = str(r[ci_name]).strip()
        t = str(r[ci_time]).strip()
        if name in EMPTY or t in EMPTY:
            continue
        acct = str(r[ci_acct]).strip() if ci_acct is not None else ""
        seen.setdefault(name, set())
        if acct and acct not in EMPTY:
            seen[name].add(acct)
        try:
            d = norm_date(str(r[ci_date])[:10].replace("/", "-"))
        except ValueError:
            skipped.append(f"{name}: unreadable date '{r[ci_date]}'")
            continue
        m = re.match(r"^(\d{1,2}):(\d{2})", t)
        if not m:
            skipped.append(f"{name} {d}: unreadable time '{t}'")
            continue
        groups[(name, d)].append((int(m.group(1)) * 60 + int(m.group(2)), acct))
    rows = []
    for (name, d), ps in sorted(groups.items(), key=lambda kv: (kv[0][1], kv[0][0])):
        ps.sort()
        start = f"{ps[0][0] // 60:02d}:{ps[0][0] % 60:02d}"
        end = f"{ps[-1][0] // 60:02d}:{ps[-1][0] % 60:02d}"
        segments, i = [], 0
        while i + 1 < len(ps):
            segments.append((ps[i + 1][0] - ps[i][0]) / 60)
            i += 2
        note = ""
        if i < len(ps):
            note = (f"unpaired punch {ps[i][0] // 60:02d}:{ps[i][0] % 60:02d} "
                    f"({len(ps)} punches) – verify manually")
        total = sum(segments)
        raw_h = max(round(total - default_break, 2), 0.0) if default_break else round(total, 2)
        rows.append({"employee": name, "date": d, "start": start, "end": end,
                     "break_hours": default_break, "raw_hours": raw_h,
                     "rounded_hours": round15(raw_h),
                     "notes": note or (f"{len(segments)} segments" if len(segments) > 1 else "")})
    return pd.DataFrame(rows, columns=ATT_COLS), seen, skipped


# ---------------------------------------------------------------------------
# Name resolution (v3): CSV/xlsx names -> employee master, remembered across months
# name_aliases.csv columns: csv_name, master_name  (blank master_name = skipped)
# ---------------------------------------------------------------------------
ALIAS_COLS = ["csv_name", "master_name"]


def load_name_aliases():
    df = load_df("name_aliases", ALIAS_COLS)
    return df.drop_duplicates("csv_name", keep="last").reset_index(drop=True)


def save_name_aliases(df):
    save_df(df.drop_duplicates("csv_name", keep="last").reset_index(drop=True), "name_aliases")


def suggest_matches(name, master_names, top=3, cutoff=0.6):
    """Closest master names by similarity; the user always confirms — never auto-mapped."""
    scored = sorted(((difflib.SequenceMatcher(None, str(name).lower(), str(m).lower()).ratio(), m)
                     for m in master_names), reverse=True)
    return [m for r, m in scored if r >= cutoff][:top]


def add_attendance(new):
    """Add rows; an existing row for the same employee+date is REPLACED (never double-counted).
    Returns (added, replaced)."""
    att = load_df("attendance", ATT_COLS)
    new = new.drop_duplicates(["employee", "date"], keep="last")   # last line wins within a batch
    replaced = 0
    if not att.empty and not new.empty:
        keys = set(zip(new["employee"], new["date"]))
        dup = pd.Series([(e, d) in keys for e, d in zip(att["employee"], att["date"])],
                        index=att.index, dtype=bool)
        replaced = int(dup.sum())
        att = att[~dup]
    save_df(concat_rows(att, new), "attendance")
    return len(new), replaced


def hour_value_rate(e, exp):
    """Hourly value: explicit hourly_rate, else basic_monthly / expected hours."""
    r = safe_float(e["hourly_rate"])
    if r <= 0 and safe_float(e["basic_monthly"]) > 0 and exp > 0:
        r = safe_float(e["basic_monthly"]) / exp
    return r


def get_employee_version(emp, name, year, month):
    """Employee row (dict) effective for year-month: entry_start <= month end and
    (entry_end blank or >= month start); latest entry_start wins. Falls back to latest version."""
    if emp is None or emp.empty:
        return None
    rows = emp[emp["name"].astype(str).str.strip() == str(name).strip()].copy()
    if rows.empty:
        return None
    first = date(year, month, 1).isoformat()
    last = date(year, month, calendar.monthrange(year, month)[1]).isoformat()
    rows["_es"] = rows["entry_start"].astype(str).str[:10].replace("", "1900-01-01")
    rows["_ee"] = rows["entry_end"].astype(str).str[:10].replace("", "9999-12-31")
    active = rows[(rows["_es"] <= last) & (rows["_ee"] >= first)]
    chosen = (active if not active.empty else rows).sort_values("_es").iloc[-1]
    return chosen.drop(labels=["_es", "_ee"], errors="ignore").to_dict()


def current_version_idx(emp, name):
    """Index of the open version (blank entry_end); else the latest version."""
    rows = emp[emp["name"].astype(str).str.strip() == str(name).strip()]
    if rows.empty:
        return None
    open_rows = rows[rows["entry_end"].astype(str).str.strip() == ""]
    return (open_rows if not open_rows.empty else rows).sort_values("entry_start").index[-1]


def ledger_before(summ, ver, name, y, m):
    """Outstanding hours at the START of a month.
    Same month already saved -> its stored 'before' (so re-calc / re-save never double counts).
    Else the previous saved month's 'after'. Else the master's outstanding_hours (opening balance)."""
    if not summ.empty:
        rows = summ[summ["employee"] == name]
        if not rows.empty:
            k = rows["year"] * 12 + rows["month"]
            same = rows[k == y * 12 + m]
            if not same.empty:
                return safe_float(same.iloc[-1]["outstanding_before"])
            prior = k[k < y * 12 + m]
            if not prior.empty:
                return safe_float(rows.loc[prior.idxmax(), "outstanding_after"])
    return safe_float(ver.get("outstanding_hours"))


def shift_month(y, m, delta):
    """Shift a year-month by delta months (negative = earlier)."""
    k = y * 12 + (m - 1) + delta
    return k // 12, k % 12 + 1


def get_channel_sales(y, m):
    """Consolidated channel sales recorded for a year-month.
    Returns (sevens, meatdevil, patty, found)."""
    df = load_df("channel_sales", SALES_COLS)
    row = df[(df["year"] == y) & (df["month"] == m)]
    if row.empty:
        return 0.0, 0.0, 0.0, False
    r = row.iloc[-1]
    return (safe_float(r["sevens_sales"]), safe_float(r["meatdevil_sales"]),
            safe_float(r["patty_sales"]), True)


def save_channel_sales(y, m, sevens, meat, patty):
    """Upsert one consolidated channel-sales row for a year-month."""
    df = load_df("channel_sales", SALES_COLS)
    row = pd.DataFrame([{"year": y, "month": m, "sevens_sales": sevens,
                         "meatdevil_sales": meat, "patty_sales": patty}], columns=SALES_COLS)
    if df.empty:
        out = row
    else:
        hit = (df["year"] == y) & (df["month"] == m)
        out = concat_rows(df[~hit], row)
    save_df(out, "channel_sales")


def compute_monthly(e, y, m, sales_sevens=None, sales_meat=None, sales_patty=None,
                    ot_hours=0.0, shortfall_hours=0.0, other_adjust=0.0, outstanding_before=None,
                    extra_subsidy_name="", extra_subsidy_amount=0.0,
                    extra_deduction_name="", extra_deduction_amount=0.0):
    """Single source of truth for monthly pay. Returns (summary_dict, grok_payload_dict).
    Commission channel sales (v2.4.2, lag corrected to T-1 in v3.0.3): payroll month M
    auto-pulls consolidated channel sales of month M-1 from the Channel Sales tab.
    Pass explicit sales_* values
    to override per call (batch CSV sales columns still work as manual override).
    shortfall_hours handled like OT: explicit hours x rate, own payslip line.
    OT uses ot_rate when set (>0), otherwise hour_value_rate.
    Month shortfall is ALWAYS carried into outstanding hours (full month basic paid;
    the team prefers full payroll). It is deducted only via the manual shortfall_hours
    input, at hour value rate. All shortfall_rule values now behave the same
    (pay_full_recover_next_month / pay_actual / none = full pay + carry); the field is
    kept for record only.
    Open-name adjustments (v2.4): master subsidy_name/subsidy_amount and deduction_name/
    deduction_amount apply EVERY month; extra_subsidy_* / extra_deduction_* are one-off for
    the month being calculated. All four appear as their own payslip lines. MPF stays on basic, with the statutory HK$7,100 / HK$30,000 monthly relevant-income min/max applied to that basis.
    hybrid_prestart: pre-start hourly split is not auto-computed — use other_adjustment."""
    name = e["name"]
    exp = expected_hours(y, m, safe_float(e["hours_per_day"], 8), e["work_pattern"])
    a = month_attendance(name, y, m)
    actual = round(float(a["rounded_hours"].sum()), 2) if not a.empty else 0.0
    short = round(exp - actual, 2) if e["package_type"] in ("fixed_monthly", "hybrid_prestart") else 0.0
    short = max(short, 0.0)
    outstanding_before = (safe_float(e.get("outstanding_hours", 0)) if outstanding_before is None
                          else safe_float(outstanding_before))
    rate = hour_value_rate(e, exp)
    ot_rate = safe_float(e.get("ot_rate"))
    if ot_rate <= 0:
        ot_rate = rate

    # v3.0.4: auto-OT for salaried packages — hours worked beyond the month's expected
    # hours are paid at OT rate on top of the full month basic. The manual ot_hours input
    # is EXTRA OT on top of this auto amount. Hourly staff are paid per actual hour, so
    # their rate already covers every hour — no auto-OT for them.
    auto_ot = (round(max(actual - exp, 0), 2)
               if e["package_type"] in ("fixed_monthly", "hybrid_prestart") else 0.0)
    total_ot_hours = round(auto_ot + ot_hours, 2)

    # Channel sales for commission: T-1 rule (payroll month M uses sales of month M-1).
    sy, sm = shift_month(y, m, -1)
    auto_sales = sales_sevens is None or sales_meat is None or sales_patty is None
    if auto_sales:
        sales_sevens, sales_meat, sales_patty, sales_found = get_channel_sales(sy, sm)
        sales_source = (f"channel sales T-1 ({calendar.month_name[sm]} {sy})"
                        if sales_found
                        else f"NOT RECORDED ({calendar.month_name[sm]} {sy}) - commission 0")
    else:
        sales_found = True
        sales_source = "manual override (per-employee input)"

    basic_pay, hourly_pay = 0.0, 0.0
    if e["package_type"] == "hourly":
        hourly_pay = round(actual * safe_float(e["hourly_rate"]), 2)
    else:
        # FULL month basic, always - the month's shortfall is carried into outstanding
        # hours instead of being pro-rated off the basic (v2.3 rule; see docstring).
        basic_pay = safe_float(e["basic_monthly"])

    ot_pay = round(total_ot_hours * ot_rate, 2)
    travel = safe_float(e["travel_subsidy"])
    comm_sevens = round(sales_sevens * safe_float(e["comm_sevens_pct"]) / 100, 2)
    comm_meat = round(sales_meat * safe_float(e["comm_meatdevil_pct"]) / 100, 2)
    comm_patty = round(sales_patty * safe_float(e["comm_patty_pct"]) / 100, 2)
    comm_total = round(comm_sevens + comm_meat + comm_patty, 2)
    shortfall_deduction = round(shortfall_hours * rate, 2)
    subsidy_name = str(e.get("subsidy_name", "")).strip()
    subsidy_amt = safe_float(e.get("subsidy_amount"))
    deduction_name = str(e.get("deduction_name", "")).strip()
    deduction_amt = safe_float(e.get("deduction_amount"))
    ex_sub_name = str(extra_subsidy_name).strip()
    ex_sub_amt = safe_float(extra_subsidy_amount)
    ex_ded_name = str(extra_deduction_name).strip()
    ex_ded_amt = safe_float(extra_deduction_amount)
    subsidies_total = round(subsidy_amt + ex_sub_amt, 2)
    deductions_total = round(deduction_amt + ex_ded_amt, 2)

    total_before_mpf = round(basic_pay + hourly_pay + ot_pay + comm_total + travel
                             + subsidies_total + other_adjust
                             - shortfall_deduction - deductions_total, 2)

    mpf_emp_amt = mpf_er_amt = 0.0
    mpf_on = truthy(e.get("mpf_started"))
    if mpf_on:
        # Statutory min/max on monthly relevant income (basis = basic salary here):
        # employee contributes nothing below HK$7,100; both sides cap at HK$30,000.
        mpf_er_amt = round(min(basic_pay, MPF_MAX_RELEVANT_INCOME)
                           * safe_float(e["mpf_employer_pct"]) / 100, 2)
        mpf_emp_amt = (0.0 if basic_pay < MPF_MIN_RELEVANT_INCOME else
                       round(min(basic_pay, MPF_MAX_RELEVANT_INCOME)
                             * safe_float(e["mpf_employee_pct"]) / 100, 2))
    total_after_mpf = round(total_before_mpf - mpf_emp_amt, 2)
    carry = short   # v2.3: month's shortfall always carried into outstanding hours
    outstanding_after = round(max(outstanding_before + carry - shortfall_hours, 0), 2)

    summary = {"year": y, "month": m, "employee": name, "package_type": e["package_type"],
               "expected_hours": exp, "actual_hours": actual, "shortfall": short,
               "outstanding_before": outstanding_before,
               "shortfall_deducted_hours": shortfall_hours,
               "outstanding_after": outstanding_after,
               "basic_pay": basic_pay, "hourly_pay": hourly_pay, "ot_pay": ot_pay,
               "comm_sevens": comm_sevens, "comm_meatdevil": comm_meat, "comm_patty": comm_patty,
               "comm_total": comm_total, "sales_month": f"{sy}-{sm:02d}", "travel": travel,
               "shortfall_deduction": shortfall_deduction, "other_adjustment": other_adjust,
               "subsidy_name": subsidy_name, "subsidy_amount": subsidy_amt,
               "extra_subsidy_name": ex_sub_name, "extra_subsidy_amount": ex_sub_amt,
               "deduction_name": deduction_name, "deduction_amount": deduction_amt,
               "extra_deduction_name": ex_ded_name, "extra_deduction_amount": ex_ded_amt,
               "total_before_mpf": total_before_mpf,
               "mpf_employee": mpf_emp_amt, "mpf_employer": mpf_er_amt,
               "total_after_mpf": total_after_mpf,
               "status": "In progress",
               "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M")}

    hybrid_note = ""
    if e["package_type"] == "hybrid_prestart":
        hybrid_note = ("hybrid_prestart: full basic is paid; the month's shortfall is carried "
                       "into outstanding hours; put any pre-start hourly portion in "
                       "other_adjustment if needed.")

    payload = {"employee": name, "period": f"{calendar.month_name[m]} {y}", "year": y, "month": m,
               "package_type": e["package_type"],
               "full_name": (str(e.get("full_name", "")).strip() or name),
               "job_title": str(e.get("job_title", "")).strip(),
               "join_date": str(e.get("join_date", ""))[:10],
               "email": str(e.get("email", "")).strip(),
               "basic_monthly": safe_float(e["basic_monthly"]), "hourly_rate": safe_float(e["hourly_rate"]),
               "ot_rate": round(ot_rate, 2),
               "travel_subsidy": travel, "hour_value_rate": round(rate, 2),
               "work_pattern": e["work_pattern"], "hours_per_day": safe_float(e["hours_per_day"]),
               "expected_hours": exp, "actual_rounded_hours": actual, "shortfall_hours": short,
               "outstanding_hours_before": outstanding_before,
               "shortfall_deducted_hours": shortfall_hours,
               "outstanding_hours_after": outstanding_after,
               "commission": {"sevens_pct": safe_float(e["comm_sevens_pct"]),
                              "meatdevil_pct": safe_float(e["comm_meatdevil_pct"]),
                              "patty_pct": safe_float(e["comm_patty_pct"]),
                              "sevens_sales": sales_sevens, "meatdevil_sales": sales_meat,
                              "patty_sales": sales_patty},
               "sales_month_used": f"{calendar.month_name[sm]} {sy}",
               "sales_source": sales_source,
               "ot_hours": total_ot_hours,
               "auto_ot_hours": auto_ot,
               "calculation": {"basic_pay": basic_pay, "hourly_pay": hourly_pay, "ot_pay": ot_pay,
                               "comm_sevens": comm_sevens, "comm_meatdevil": comm_meat,
                               "comm_patty": comm_patty, "comm_total": comm_total,
                               "travel_subsidy": travel, "shortfall_deduction": shortfall_deduction,
                               "other_adjustment": other_adjust,
                               "subsidy_name": subsidy_name, "subsidy_amount": subsidy_amt,
                               "extra_subsidy_name": ex_sub_name, "extra_subsidy_amount": ex_sub_amt,
                               "deduction_name": deduction_name, "deduction_amount": deduction_amt,
                               "extra_deduction_name": ex_ded_name, "extra_deduction_amount": ex_ded_amt,
                               "subsidies_total": subsidies_total, "deductions_total": deductions_total,
                               "total_before_mpf": total_before_mpf,
                               "mpf_employee": mpf_emp_amt, "mpf_employer": mpf_er_amt,
                               "total_after_mpf": total_after_mpf},
               "probation": truthy(e["probation"]),
               "shortfall_rule": e["shortfall_rule"],
               "mpf": {"employee_pct": safe_float(e["mpf_employee_pct"]),
                       "employer_pct": safe_float(e["mpf_employer_pct"]),
                       "started": mpf_on, "basis": "basic salary only",
                       "min_income_waived": basic_pay < MPF_MIN_RELEVANT_INCOME,
                       "capped_at_max": basic_pay > MPF_MAX_RELEVANT_INCOME,
                       "start_date": str(e.get("mpf_start_date", "")),
                       "enrollment_note": str(e.get("mpf_enrollment_note", ""))},
               "notes": str(e.get("notes", "")),
               "hybrid_note": hybrid_note,
             "shop_address": shop_address_for(e.get("team", ""))}
    return summary, payload


def save_months(summaries):
    """Upsert ledger rows (employee+year+month) and, where the saved month is the employee's
    latest in the ledger, push outstanding_after to the master's current version."""
    summ = load_df("monthly_summary", SUMMARY_COLS)
    # v3.1.0: preserve the existing status (In progress / Paid) when a month is re-saved;
    # brand-new months (or legacy rows with a blank status) start as "In progress".
    if not summ.empty:
        status_map = {(r.employee, int(r.year), int(r.month)): str(r.status)
                      for r in summ.itertuples()}
        for s in summaries:
            prev = status_map.get((s["employee"], int(s["year"]), int(s["month"])), "")
            s["status"] = prev if prev.strip() else "In progress"
    new = pd.DataFrame(summaries)[SUMMARY_COLS].drop_duplicates(["employee", "year", "month"], keep="last")
    keys = set(zip(new["employee"], new["year"].astype(int), new["month"].astype(int)))
    old_hit = pd.Series([(r.employee, int(r.year), int(r.month)) in keys for r in summ.itertuples()],
                        index=summ.index, dtype=bool)
    summ = concat_rows(summ[~old_hit], new)
    save_df(summ, "monthly_summary")

    emp = load_df("employees", EMP_COLS)
    changed = False
    for s in new.to_dict("records"):
        rows = summ[summ["employee"] == s["employee"]]
        if s["year"] * 12 + s["month"] != (rows["year"] * 12 + rows["month"]).max():
            continue  # an older month re-saved: don't touch the current balance
        idx = current_version_idx(emp, s["employee"])
        if idx is None:
            continue
        old = safe_float(emp.loc[idx, "outstanding_hours"])
        if old != s["outstanding_after"]:
            emp.loc[idx, "outstanding_hours"] = s["outstanding_after"]
            changed = True
            log_history(s["employee"], "update", "outstanding_hours", old, s["outstanding_after"],
                        f"Saved month {int(s['year'])}-{int(s['month']):02d}: shortfall {s['shortfall']}, "
                        f"deducted {s['shortfall_deducted_hours']}h")
    if changed:
        save_df(emp, "employees")


def delete_months(keys):
    """Delete ledger rows [(employee, year, month)]. If the deleted month is the employee's latest,
    the master's outstanding balance is rolled back to that month's 'before'."""
    summ = load_df("monthly_summary", SUMMARY_COLS)
    emp = load_df("employees", EMP_COLS)
    for n, y, m in sorted(keys, key=lambda t: (t[1], t[2]), reverse=True):
        hit = summ[(summ["employee"] == n) & (summ["year"] == y) & (summ["month"] == m)]
        if hit.empty:
            continue
        k = summ["year"] * 12 + summ["month"]
        later = ((summ["employee"] == n) & (k > y * 12 + m)).any()
        if not later:
            idx = current_version_idx(emp, n)
            if idx is not None:
                ob = safe_float(hit.iloc[0]["outstanding_before"])
                log_history(n, "update", "outstanding_hours", emp.loc[idx, "outstanding_hours"], ob,
                            f"Ledger month {y}-{m:02d} deleted — balance rolled back")
                emp.loc[idx, "outstanding_hours"] = ob
        summ = summ.drop(hit.index)
    save_df(summ, "monthly_summary")
    save_df(emp, "employees")


def payslip_table(summary):
    rows = [("Basic salary", "basic_pay"), ("Hourly pay", "hourly_pay"),
            ("OT pay", "ot_pay"), ("Commission – SEVENS", "comm_sevens"),
            ("Commission – MEAT DEVIL", "comm_meatdevil"), ("Commission – PATTY", "comm_patty"),
            ("Travel subsidy", "travel"), ("Shortfall deduction", "shortfall_deduction"),
            ("Other adjustment", "other_adjustment")]
    if safe_float(summary.get("subsidy_amount")):
        rows.append((f"Subsidy – {summary.get('subsidy_name') or 'monthly'}", "subsidy_amount"))
    if safe_float(summary.get("extra_subsidy_amount")):
        rows.append((f"Extra subsidy – {summary.get('extra_subsidy_name') or 'this month'}", "extra_subsidy_amount"))
    if safe_float(summary.get("deduction_amount")):
        rows.append((f"Deduction – {summary.get('deduction_name') or 'monthly'}", "deduction_amount"))
    if safe_float(summary.get("extra_deduction_amount")):
        rows.append((f"Extra deduction – {summary.get('extra_deduction_name') or 'this month'}", "extra_deduction_amount"))
    rows += [("TOTAL before MPF", "total_before_mpf"),
            ("MPF employee (on basic)", "mpf_employee"), ("MPF employer (on basic)", "mpf_employer"),
            ("TOTAL after MPF", "total_after_mpf")]
    # Plain DataFrame only — never return Styler (causes Segmentation fault: 11 with st.dataframe)
    return pd.DataFrame({"Item": [r[0] for r in rows],
                         "Amount (HKD)": [hkd(summary[k]) for _, k in rows]})


def format_human_summary(payload, summary=None):
    """Multi-line component block matching the team's preferred review layout.
    Uses the same numbers as the ledger / JSON so it is safe for proof-reading."""
    s = summary or {}
    calc = payload.get("calculation", {}) if payload else {}
    name = (payload or {}).get("employee") or s.get("employee") or "?"
    pkg = (payload or {}).get("package_type") or s.get("package_type") or ""
    lines = []

    def money(v):
        return f"{safe_float(v):,.2f}"

    def add(comp, amt=None):
        if amt is None:
            lines.append(f"  {comp}")
        else:
            lines.append(f"  {comp:<44} {money(amt)}")

    # --- earnings lines (skip zeros) ---
    basic = safe_float(calc.get("basic_pay", s.get("basic_pay")))
    hourly = safe_float(calc.get("hourly_pay", s.get("hourly_pay")))
    ot_pay = safe_float(calc.get("ot_pay", s.get("ot_pay")))
    travel = safe_float(calc.get("travel_subsidy", s.get("travel")))
    comm_s = safe_float(calc.get("comm_sevens", s.get("comm_sevens")))
    comm_m = safe_float(calc.get("comm_meatdevil", s.get("comm_meatdevil")))
    comm_p = safe_float(calc.get("comm_patty", s.get("comm_patty")))
    comm_t = safe_float(calc.get("comm_total", s.get("comm_total")))
    short_ded = safe_float(calc.get("shortfall_deduction", s.get("shortfall_deduction")))
    other = safe_float(calc.get("other_adjustment", s.get("other_adjustment")))
    sub_amt = safe_float(calc.get("subsidy_amount", s.get("subsidy_amount")))
    ex_sub = safe_float(calc.get("extra_subsidy_amount", s.get("extra_subsidy_amount")))
    ded_amt = safe_float(calc.get("deduction_amount", s.get("deduction_amount")))
    ex_ded = safe_float(calc.get("extra_deduction_amount", s.get("extra_deduction_amount")))
    gross = safe_float(calc.get("total_before_mpf", s.get("total_before_mpf")))
    mpf_e = safe_float(calc.get("mpf_employee", s.get("mpf_employee")))
    net = safe_float(calc.get("total_after_mpf", s.get("total_after_mpf")))

    ot_h = safe_float((payload or {}).get("ot_hours"))
    ot_rate = safe_float((payload or {}).get("ot_rate"))
    act_h = safe_float((payload or {}).get("actual_rounded_hours", s.get("actual_hours")))
    exp_h = safe_float((payload or {}).get("expected_hours", s.get("expected_hours")))
    hr = safe_float((payload or {}).get("hourly_rate"))
    short_h = safe_float((payload or {}).get("shortfall_hours", s.get("shortfall")))

    if pkg == "hourly" or (hourly > 0 and basic <= 0):
        rate_txt = f" × ${hr:g}" if hr else ""
        add(f"{act_h:g} h{rate_txt} = {money(hourly)}", None)
    else:
        if basic > 0:
            note = ""
            if short_h > 0:
                note = f"  (full month; shortfall {short_h:g}h carried)"
            elif act_h and exp_h:
                note = f"  ({act_h:g} h / {exp_h:g} expected)"
            add(f"Basic {money(basic)}{note}", None)
        if hourly > 0:
            add(f"Hourly {act_h:g} h × ${hr:g} = {money(hourly)}", None)

    if ot_pay > 0:
        add(f"OT {ot_h:g} h × ${ot_rate:g} = {money(ot_pay)}", None)
    if travel > 0:
        add(f"Travel subsidy +{money(travel)}", None)

    # open-name monthly + extra subsidies
    sub_name = (calc.get("subsidy_name") or s.get("subsidy_name") or "").strip()
    if sub_amt > 0:
        add(f"{sub_name or 'Subsidy'} +{money(sub_amt)}", None)
    ex_sub_name = (calc.get("extra_subsidy_name") or s.get("extra_subsidy_name") or "").strip()
    if ex_sub > 0:
        add(f"{ex_sub_name or 'Extra subsidy'} +{money(ex_sub)}", None)

    # commission breakdown
    if comm_t > 0:
        parts = []
        if comm_s > 0:
            parts.append("SEVENS")
        if comm_m > 0:
            parts.append("MEAT DEVIL")
        if comm_p > 0:
            parts.append("PATTY")
        label = " + ".join(parts) if parts else "all channel"
        add(f"Bonus ({label}) +{money(comm_t)}", None)

    if other != 0:
        sign = "+" if other > 0 else ""
        add(f"Other adjustment {sign}{money(other)}", None)
    if short_ded > 0:
        add(f"Shortfall deduction −{money(short_ded)}", None)

    ded_name = (calc.get("deduction_name") or s.get("deduction_name") or "").strip()
    if ded_amt > 0:
        add(f"{ded_name or 'Deduction'} −{money(ded_amt)}", None)
    ex_ded_name = (calc.get("extra_deduction_name") or s.get("extra_deduction_name") or "").strip()
    if ex_ded > 0:
        add(f"{ex_ded_name or 'Extra deduction'} −{money(ex_ded)}", None)

    # totals
    if mpf_e > 0:
        add("Gross", gross)
        pct = safe_float((payload or {}).get("mpf", {}).get("employee_pct"), 5)
        add(f"MPF {pct:g}% of basic (−{money(mpf_e)})", None)
        add("Net", net)
    else:
        add("Total", gross if gross else net)

    # header line
    header = f"{name}"
    body = "\n".join(lines)
    return f"{header}\n{body}"


def format_team_human_summaries(payloads, summaries=None):
    """Concatenate human blocks for a whole batch, separated by blank lines."""
    out = []
    summ_by_name = {}
    if summaries:
        for s in summaries:
            summ_by_name[s.get("employee")] = s
    for p in payloads:
        s = summ_by_name.get(p.get("employee"))
        out.append(format_human_summary(p, s))
    return "\n\n".join(out)


def format_attendance_proof(emp_name, year, month):
    """Raw + rounded attendance table text for Grok proof-reading."""
    a = month_attendance(emp_name, year, month)
    if a.empty:
        return f"{emp_name} — {calendar.month_name[month]} {year}\n  (no attendance records)\n"
    a = a.sort_values("date")
    lines = [f"{emp_name} — attendance {calendar.month_name[month]} {year}",
             f"{'Date':<12} {'Start':<8} {'End':<8} {'Break':>6} {'Raw':>7} {'Rounded':>8}  Notes"]
    for _, r in a.iterrows():
        lines.append(
            f"{str(r['date'])[:10]:<12} {str(r['start']):<8} {str(r['end']):<8} "
            f"{safe_float(r['break_hours']):6.2f} {safe_float(r['raw_hours']):7.2f} "
            f"{safe_float(r['rounded_hours']):8.2f}  {r.get('notes') or ''}"
        )
    total = safe_float(a["rounded_hours"].sum())
    lines.append(f"{'':>36} TOTAL rounded: {total:.2f} h")
    return "\n".join(lines)


def build_grok_proof_pack(payloads, summaries, year, month):
    """One text block: team human summary + per-person attendance + JSON payloads.
    Designed to paste into Grok for proof-reading before payslip generation."""
    parts = []
    parts.append(f"=== PAYROLL PROOF PACK — {calendar.month_name[month]} {year} ===\n")
    parts.append("--- HUMAN-READABLE SUMMARY (review this first) ---\n")
    parts.append(format_team_human_summaries(payloads, summaries))
    parts.append("\n\n--- ATTENDANCE (raw + rounded) ---\n")
    for p in payloads:
        parts.append(format_attendance_proof(p["employee"], year, month))
        parts.append("")
    parts.append("\n--- JSON PAYLOADS (for payslip generation) ---\n")
    for p in payloads:
        parts.append(json.dumps(p, indent=2, ensure_ascii=False))
        parts.append("")
    return "\n".join(parts)



def add_monthly_total_hours(employee, year, month, total_hours, note="monthly total"):
    """Create/replace one synthetic attendance row for the month (day 1) with given total hours.
    Used when there are no daily punches (Lisa / Willy / hourly staff).
    Only removes previous 'monthly total' rows for the same person+month; real daily punches stay."""
    total_hours = round15(safe_float(total_hours))
    d = f"{int(year)}-{int(month):02d}-01"
    ym = f"{int(year)}-{int(month):02d}"
    emp_name = str(employee).strip()
    row = pd.DataFrame([{
        "employee": emp_name,
        "date": d,
        "start": "00:00",
        "end": "00:00",
        "break_hours": 0.0,
        "raw_hours": total_hours,
        "rounded_hours": total_hours,
        "notes": note or "monthly total",
    }], columns=ATT_COLS)
    att = load_df("attendance", ATT_COLS)
    if not att.empty:
        syn = (
            (att["employee"].astype(str).str.strip() == emp_name)
            & (att["date"].astype(str).str[:7] == ym)
            & att["notes"].astype(str).str.contains("monthly total", case=False, na=False)
        )
        att = att[~syn]
    save_df(concat_rows(att, row), "attendance")
    return total_hours


# ---------------------------------------------------------------------------
# v3.1.0 — payslip extras: custom lines, note override, payment record
# ---------------------------------------------------------------------------
PAYS_COLS = ["employee", "year", "month", "paid_date", "amount", "remark"]
LINE_COLS = ["employee", "year", "month", "line_type", "label", "amount"]


def load_payments(employee=None, year=None, month=None):
    df = load_df("payments", PAYS_COLS)
    if employee is not None:
        df = df[(df["employee"] == employee) & (df["year"] == year) & (df["month"] == month)]
        df = df.sort_values(["paid_date"], kind="stable")   # index kept: valid for row deletion
    return df


def save_payments(df):
    save_df(df.reset_index(drop=True), "payments")


def total_paid(employee, year, month):
    p = load_payments(employee, year, month)
    return round(float(p["amount"].sum()), 2) if not p.empty else 0.0


def load_payslip_lines(employee=None, year=None, month=None):
    df = load_df("payslip_lines", LINE_COLS)
    if employee is not None:
        df = df[(df["employee"] == employee) & (df["year"] == year) & (df["month"] == month)]
    return df


def save_payslip_line(employee, year, month, line_type, label, amount):
    df = load_payslip_lines()
    if line_type == "note":   # one note per employee-month (upsert)
        df = df[~((df["employee"] == employee) & (df["year"] == int(year))
                  & (df["month"] == int(month)) & (df["line_type"] == "note"))]
    row = pd.DataFrame([{"employee": employee, "year": int(year), "month": int(month),
                         "line_type": line_type, "label": str(label).strip(),
                         "amount": safe_float(amount)}], columns=LINE_COLS)
    save_df(concat_rows(df, row), "payslip_lines")


def build_payslip_note(payload):
    """Auto note in the team's payslip style, e.g.
    'OT: 16 h × $72.73 (auto-calculated). Bonus: all-channel. MPF deducted at 5% of basic.'"""
    calc = (payload or {}).get("calculation", {})
    parts = []
    ot_h = safe_float((payload or {}).get("ot_hours"))
    auto_ot = safe_float((payload or {}).get("auto_ot_hours"))
    ot_rate = safe_float((payload or {}).get("ot_rate"))
    if ot_h > 0:
        t = f"OT: {ot_h:g} h × ${ot_rate:g}"
        if auto_ot > 0 and auto_ot < ot_h:
            t += f" (auto {auto_ot:g} h + extra {ot_h - auto_ot:g} h)"
        elif auto_ot > 0:
            t += " (auto-calculated)"
        parts.append(t + ".")
    comm = (payload or {}).get("commission", {})
    if safe_float(calc.get("comm_total")) > 0:
        chans = []
        for key, label in (("sevens_pct", "SEVENS"), ("meatdevil_pct", "MEAT DEVIL"),
                           ("patty_pct", "PATTY")):
            if safe_float(comm.get(key)) > 0:
                chans.append(f"{label} {safe_float(comm.get(key)):g}%")
        if len(chans) == 3:
            parts.append("Bonus: all-channel.")
        elif chans:
            parts.append("Bonus: " + " + ".join(chans) + " channel.")
        else:
            parts.append("Bonus applied.")
    if safe_float(calc.get("mpf_employee")) > 0:
        pct = safe_float((payload or {}).get("mpf", {}).get("employee_pct"), 5)
        parts.append(f"MPF deducted at {pct:g}% of basic.")
    short_h = safe_float((payload or {}).get("shortfall_hours"))
    if short_h > 0:
        parts.append(f"Shortfall {short_h:g} h deferred to outstanding hours.")
    if safe_float(calc.get("other_adjustment")):
        parts.append(f"Other adjustment {hkd(calc.get('other_adjustment'))}.")
    return " ".join(parts)


def _payslip_view(payload, summary=None, custom_lines=None):
    """Earnings / deductions line lists in the Excel-generator layout, custom lines merged.
    Returns dict(earnings=[(label, amt)...], deductions=[...], note_override=str)."""
    s = summary or {}
    calc = (payload or {}).get("calculation", {})

    def sf(k, default=0):
        return safe_float(calc.get(k, s.get(k, default)))

    pkg = (payload or {}).get("package_type") or s.get("package_type") or ""
    basic, hourly, ot_pay = sf("basic_pay"), sf("hourly_pay"), sf("ot_pay")
    travel = sf("travel_subsidy", sf("travel"))
    comm_t = sf("comm_total")
    short_ded = sf("shortfall_deduction")
    other = sf("other_adjustment")
    sub_amt = sf("subsidy_amount")
    ex_sub = sf("extra_subsidy_amount")
    ded_amt = sf("deduction_amount")
    ex_ded = sf("extra_deduction_amount")
    mpf_e = sf("mpf_employee")
    act_h = safe_float((payload or {}).get("actual_rounded_hours", s.get("actual_hours")))
    exp_h = safe_float((payload or {}).get("expected_hours", s.get("expected_hours")))
    ot_h = safe_float((payload or {}).get("ot_hours"))
    ot_rate = safe_float((payload or {}).get("ot_rate"))
    hr = safe_float((payload or {}).get("hourly_rate"))
    short_h = safe_float((payload or {}).get("shortfall_hours", s.get("shortfall")))

    earnings, deductions = [], []
    if pkg == "hourly" or (hourly > 0 and basic <= 0):
        earnings.append((f"Wages {act_h:g} h × ${hr:g}", hourly))
    else:
        if basic > 0:
            note = ""
            if short_h > 0:
                note = f" (full month; shortfall {short_h:g} h deferred)"
            elif act_h and exp_h:
                note = f" ({act_h:g} h / {exp_h:g} expected)"
            earnings.append((f"Basic salary{note}", basic))
        if hourly > 0:
            earnings.append((f"Hourly pay {act_h:g} h × ${hr:g}", hourly))
    if ot_pay > 0:
        earnings.append((f"Overtime {ot_h:g} h × ${ot_rate:g}", ot_pay))
    if travel > 0:
        earnings.append(("Travel subsidy", travel))
    if sub_amt > 0:
        earnings.append(((calc.get("subsidy_name") or s.get("subsidy_name") or "Subsidy").strip() or "Subsidy",
                         sub_amt))
    if ex_sub > 0:
        earnings.append(((calc.get("extra_subsidy_name") or s.get("extra_subsidy_name")
                          or "Extra subsidy").strip() or "Extra subsidy", ex_sub))
    if comm_t > 0:
        parts = []
        if sf("comm_sevens") > 0:
            parts.append("SEVENS")
        if sf("comm_meatdevil") > 0:
            parts.append("MEAT DEVIL")
        if sf("comm_patty") > 0:
            parts.append("PATTY")
        earnings.append(("Bonus (" + (" + ".join(parts) if parts else "all channel") + ")", comm_t))
    if other != 0:
        earnings.append(("Other adjustment", other))
    if short_ded > 0:
        deductions.append(("Shortfall deduction", short_ded))
    if ded_amt > 0:
        deductions.append(((calc.get("deduction_name") or s.get("deduction_name")
                            or "Deduction").strip() or "Deduction", ded_amt))
    if ex_ded > 0:
        deductions.append(((calc.get("extra_deduction_name") or s.get("extra_deduction_name")
                            or "Extra deduction").strip() or "Extra deduction", ex_ded))
    if mpf_e > 0:
        pct = safe_float((payload or {}).get("mpf", {}).get("employee_pct"), 5)
        deductions.append((f"MPF employee contribution ({pct:g}%)", mpf_e))

    note_override = ""
    if custom_lines is not None and not custom_lines.empty:
        for r in custom_lines.itertuples():
            if r.line_type == "note":
                note_override = str(r.label)
            elif r.line_type == "deduction":
                deductions.append((str(r.label), safe_float(r.amount)))
            else:
                earnings.append((str(r.label), safe_float(r.amount)))
    return {"earnings": earnings, "deductions": deductions, "note_override": note_override}


def _ledger_payloads(rows_df, emp):
    """Rebuild payslip payloads from saved ledger rows, enriched with full_name / job_title /
    join_date from the employee master. Shared by the audit-style addon pages (v3.1.1)."""
    out = []
    for _, r in rows_df.iterrows():
        nm = r["employee"]
        ver = get_employee_version(emp, nm, int(r["year"]), int(r["month"])) or {}
        out.append({
            "employee": nm,
            "period": f"{calendar.month_name[int(r['month'])]} {int(r['year'])}",
            "year": int(r["year"]), "month": int(r["month"]),
            "package_type": r.get("package_type") or ver.get("package_type", ""),
            "full_name": str(ver.get("full_name", "")).strip() or nm,
            "job_title": str(ver.get("job_title", "")).strip(),
            "join_date": str(ver.get("join_date", ""))[:10],
             "shop_address": shop_address_for(ver.get("team", "")),
            "email": str(ver.get("email", "")).strip(),
            "basic_monthly": safe_float(ver.get("basic_monthly")),
            "hourly_rate": safe_float(ver.get("hourly_rate")),
            "ot_rate": safe_float(ver.get("ot_rate")) or safe_float(ver.get("hourly_rate")),
            "ot_hours": (safe_float(r["ot_pay"]) / max(safe_float(ver.get("ot_rate") or ver.get("hourly_rate")), 1)
                         if safe_float(r["ot_pay"]) else 0.0),
            "expected_hours": safe_float(r["expected_hours"]),
            "actual_rounded_hours": safe_float(r["actual_hours"]),
            "shortfall_hours": safe_float(r["shortfall"]),
            "commission": {"sevens_pct": safe_float(ver.get("comm_sevens_pct")),
                           "meatdevil_pct": safe_float(ver.get("comm_meatdevil_pct")),
                           "patty_pct": safe_float(ver.get("comm_patty_pct"))},
            "mpf": {"employee_pct": safe_float(ver.get("mpf_employee_pct"), 5)},
            "calculation": {
                "basic_pay": safe_float(r["basic_pay"]),
                "hourly_pay": safe_float(r["hourly_pay"]),
                "ot_pay": safe_float(r["ot_pay"]),
                "comm_sevens": safe_float(r["comm_sevens"]),
                "comm_meatdevil": safe_float(r["comm_meatdevil"]),
                "comm_patty": safe_float(r["comm_patty"]),
                "comm_total": safe_float(r["comm_total"]),
                "travel_subsidy": safe_float(r["travel"]),
                "shortfall_deduction": safe_float(r["shortfall_deduction"]),
                "other_adjustment": safe_float(r["other_adjustment"]),
                "subsidy_name": r.get("subsidy_name", ""),
                "subsidy_amount": safe_float(r.get("subsidy_amount")),
                "extra_subsidy_name": r.get("extra_subsidy_name", ""),
                "extra_subsidy_amount": safe_float(r.get("extra_subsidy_amount")),
                "deduction_name": r.get("deduction_name", ""),
                "deduction_amount": safe_float(r.get("deduction_amount")),
                "extra_deduction_name": r.get("extra_deduction_name", ""),
                "extra_deduction_amount": safe_float(r.get("extra_deduction_amount")),
                "total_before_mpf": safe_float(r["total_before_mpf"]),
                "mpf_employee": safe_float(r["mpf_employee"]),
                "total_after_mpf": safe_float(r["total_after_mpf"]),
            },
        })
    return out


def generate_payslip_pdf(payload, summary=None, company_name="SEVENS"):
    """Payslip PDF replicating the team's Excel-generated payslip exactly (v3.2.0): plain
    black-on-white, grid tables with grey section bars — SEVENS header + shop address,
    "PAYSLIP — Month Year", Employee Information & Attendance, Earnings & Deductions
    (MPF line listed under the earnings column; right-hand Gross / Total Deductions /
    Net Salary), Note, and Payment Record (Paid Date / Amount Paid / Remark, Total paid /
    Outstanding). Custom payslip lines and note override merge in; custom lines change the
    payslip net on purpose (the ledger is untouched). Continues on a second page rather
    than dropping lines when space runs out."""
    if not HAS_REPORTLAB:
        raise RuntimeError("reportlab is not installed. pip install reportlab")
    emp_name = (payload or {}).get("employee") or (summary or {}).get("employee") or ""
    yy = int((payload or {}).get("year") or (summary or {}).get("year") or DEF_Y)
    mth = int((payload or {}).get("month") or (summary or {}).get("month") or DEF_M)
    custom = load_payslip_lines(emp_name, yy, mth)
    pays = load_payments(emp_name, yy, mth)
    view = _payslip_view(payload, summary, custom)
    earnings = list(view["earnings"])
    deductions = list(view["deductions"])
    # MPF is listed under the EARNINGS column (Excel style) and still counts in deductions
    mpf_lines = [x for x in deductions if x[0].startswith("MPF employee contribution")]
    other_ded = [x for x in deductions if not x[0].startswith("MPF employee contribution")]
    e_sum = round(sum(a for _, a in earnings), 2)
    d_sum = round(sum(a for _, a in deductions), 2)
    net_show = round(e_sum - d_sum, 2)

    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    W, H = A4
    margin = 18 * mm
    name = (payload or {}).get("full_name") or emp_name or "Employee"
    job = (payload or {}).get("job_title") or ""
    join = (payload or {}).get("join_date") or ""
    period = (payload or {}).get("period") or f"{calendar.month_name[mm]} {yy}"
    shop = (payload or {}).get("shop_address") or "Shop B, Basehall 03, LG/F, 1 Connaught Pl, Central"
    pkg = (payload or {}).get("package_type") or ""
    act_h = safe_float((payload or {}).get("actual_rounded_hours", (summary or {}).get("actual_hours")))
    exp_h = safe_float((payload or {}).get("expected_hours", (summary or {}).get("expected_hours")))

    BLACK = HexColor("#000000")
    GREY_BAR = HexColor("#EDEDED")
    GREY_TXT = HexColor("#666666")
    ROW_H = 6 * mm

    def footer(note=None):
        c.setStrokeColor(HexColor("#888888"))
        c.setLineWidth(0.4)
        c.line(margin, 16 * mm, W - margin, 16 * mm)
        c.setFont("Helvetica", 7)
        c.setFillColor(GREY_TXT)
        c.drawString(margin, 11 * mm, (note or "Generated by HK Payroll Helper")[:85])
        c.drawRightString(W - margin, 11 * mm, datetime.now().strftime("%Y-%m-%d %H:%M"))

    def new_page():
        footer(f"{name} — {period} — continued")
        c.showPage()
        return H - 22 * mm

    def section_bar(y, title):
        c.setFillColor(GREY_BAR)
        c.rect(margin, y - 1.5 * mm, W - 2 * margin, 6.5 * mm, fill=1, stroke=0)
        c.setFillColor(BLACK)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(margin + 2 * mm, y, title)
        return y - 8 * mm

    # ---- company header ----
    y = H - 16 * mm
    c.setFillColor(BLACK)
    c.setFont("Helvetica-Bold", 17)
    c.drawString(margin, y, company_name)
    y -= 6 * mm
    c.setFont("Helvetica", 9)
    c.drawString(margin, y, shop)
    y -= 9 * mm
    c.setFont("Helvetica-Bold", 13)
    c.drawString(margin, y, f"PAYSLIP — {period}")
    y -= 5 * mm

    # ---- employee information & attendance ----
    y = section_bar(y, "Employee Information & Attendance")
    if pkg == "hourly":
        mwk_txt, extra_txt = "—", "—"
    else:
        mwk_txt, extra_txt = f"{exp_h:g}", f"{act_h - exp_h:+.2f}"
    info_rows = [("Employee Name", name, "Actual WK (H)", f"{act_h:g}"),
                 ("Job Title", job or "—", "Monthly WK (H)", mwk_txt),
                 ("Join Date", join or "—", "Extra / Absence (H)", extra_txt)]
    iw = [32 * mm, 56 * mm, 42 * mm, 44 * mm]
    ix = [margin]
    for w_ in iw[:-1]:
        ix.append(ix[-1] + w_)
    tw = sum(iw)
    c.setStrokeColor(BLACK)
    c.setLineWidth(0.5)
    for i, (l1, v1, l2, v2) in enumerate(info_rows):
        ry = y - (i + 1) * ROW_H
        c.rect(margin, ry, tw, ROW_H, fill=0, stroke=1)
        for x_ in ix[1:]:
            c.line(x_, ry, x_, ry + ROW_H)
        c.setFillColor(BLACK)
        c.setFont("Helvetica", 8.5)
        c.drawString(ix[0] + 2 * mm, ry + 1.8 * mm, l1)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(ix[1] + 2 * mm, ry + 1.8 * mm, str(v1)[:32])
        c.setFont("Helvetica", 8.5)
        c.drawString(ix[2] + 2 * mm, ry + 1.8 * mm, l2)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(ix[3] + 2 * mm, ry + 1.8 * mm, str(v2)[:22])
    y -= 3 * ROW_H + 7 * mm

        # ---- earnings & deductions ----
    if y < 90 * mm:
        y = new_page()
    y = section_bar(y, "Earnings & Deductions")
    colw = [64 * mm, 24 * mm, 40 * mm, 24 * mm, 22 * mm]
    cx = [margin]
    for w_ in colw[:-1]:
        cx.append(cx[-1] + w_)
    ttw = sum(colw)
    left_rows = [("item", l, a) for l, a in earnings]
    left_rows.append(("gross", "Gross Salary", e_sum))
    left_rows += [("item", l, a) for l, a in mpf_lines]
    right_map = {}
    for j, (l, a) in enumerate(other_ded):
        right_map[j] = ("item", l, a)
    n_body = max(len(left_rows), len(other_ded) + 1)
    right_map[n_body - 1] = ("total", "Total Deductions", d_sum)
    n_rows = n_body + 1   # + net row
    c.setLineWidth(0.5)
    for i in range(n_rows):
        if y - ROW_H < 52 * mm and i < n_rows - 1:
            # real page break: finish this page, continue on a fresh one
            footer(f"{name} — {period} — continued")
            c.showPage()
            y = H - 22 * mm
            y = section_bar(y, "Earnings & Deductions (cont.)")
        ry = y - ROW_H
        c.setStrokeColor(BLACK)
        c.rect(margin, ry, ttw, ROW_H, fill=0, stroke=1)
        for x_ in cx[1:]:
            c.line(x_, ry, x_, ry + ROW_H)
        c.setFillColor(BLACK)
        if i < len(left_rows):
            kind, l, a = left_rows[i]
            bold = kind == "gross"
            c.setFont("Helvetica-Bold" if bold else "Helvetica", 9)
            c.drawString(cx[0] + 2 * mm, ry + 1.8 * mm, l[:48])
            c.drawRightString(cx[1] - 2 * mm, ry + 1.8 * mm, f"{a:,.2f}")
        if i in right_map:
            kind, l, a = right_map[i]
            bold = kind != "item"
            c.setFont("Helvetica-Bold" if bold else "Helvetica", 9)
            c.drawString(cx[2] + 2 * mm, ry + 1.8 * mm, l[:34])
            c.drawRightString(cx[3] - 2 * mm, ry + 1.8 * mm, f"{a:,.2f}")
        if i == n_rows - 1:   # net row: label sits in the deductions column
            c.setFont("Helvetica-Bold", 9.5)
            c.drawString(cx[2] + 2 * mm, ry + 1.8 * mm, "Net Salary")
            c.drawRightString(cx[3] - 2 * mm, ry + 1.8 * mm, f"{net_show:,.2f}")
        y -= ROW_H
    y -= 7 * mm

    # ---- note ----
    if y < 48 * mm:
        y = new_page()
    y = section_bar(y, "Note")
    note = view["note_override"] or build_payslip_note(payload)
    c.setFillColor(BLACK)
    c.setFont("Helvetica", 8.5)
    for ln in textwrap.wrap(note, 118) or [""]:
        if y < 40 * mm:
            y = new_page()
            c.setFont("Helvetica", 8.5)
        c.drawString(margin + 2 * mm, y, ln)
        y -= 4.2 * mm
    y -= 3 * mm

    # ---- payment record ----
    if y < 56 * mm:
        y = new_page()
    y = section_bar(y, "Payment Record")
    pw = [40 * mm, 42 * mm, 92 * mm]
    px = [margin]
    for w_ in pw[:-1]:
        px.append(px[-1] + w_)
    ptw = sum(pw)
    c.setStrokeColor(BLACK)
    c.setLineWidth(0.5)

    def pay_header(yy0):
        c.setFillColor(GREY_BAR)
        c.rect(margin, yy0 - ROW_H, ptw, ROW_H, fill=1, stroke=0)
        c.setFillColor(BLACK)
        c.setFont("Helvetica-Bold", 8.5)
        c.drawString(px[0] + 2 * mm, yy0 - ROW_H + 1.8 * mm, "Paid Date")
        c.drawString(px[1] + 2 * mm, yy0 - ROW_H + 1.8 * mm, "Amount Paid (HKD)")
        c.drawString(px[2] + 2 * mm, yy0 - ROW_H + 1.8 * mm, "Remark")

    pay_header(y)
    y -= ROW_H
    c.setFont("Helvetica", 9)
    paid_sum = 0.0
    if pays.empty:
        c.setFillColor(GREY_TXT)
        c.drawString(margin + 2 * mm, y - ROW_H + 1.8 * mm, "— no payments recorded —")
        c.setFillColor(BLACK)
        y -= ROW_H
    else:
        for r in pays.itertuples():
            if y - ROW_H < 42 * mm:
                y = new_page()
                pay_header(y + 0) 
                y -= ROW_H
                c.setFont("Helvetica", 9)
            c.rect(margin, y - ROW_H, ptw, ROW_H, fill=0, stroke=1)
            for x_ in px[1:]:
                c.line(x_, y - ROW_H, x_, y)
            c.drawString(px[0] + 2 * mm, y - ROW_H + 1.8 * mm, str(r.paid_date)[:12])
            c.drawRightString(px[1] - 2 * mm + 38 * mm, y - ROW_H + 1.8 * mm, f"{safe_float(r.amount):,.2f}")
            c.drawString(px[2] + 2 * mm, y - ROW_H + 1.8 * mm, str(r.remark)[:52])
            paid_sum += safe_float(r.amount)
            y -= ROW_H
    paid_sum = round(paid_sum, 2)
    outstanding = round(net_show - paid_sum, 2)
    y -= 1.5 * mm
    c.setFillColor(BLACK)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(margin + 2 * mm, y - 3 * mm, "Total paid")
    c.drawRightString(px[1] - 2 * mm + 38 * mm, y - 3 * mm, f"{paid_sum:,.2f}")
    c.drawString(px[2] + 2 * mm, y - 3 * mm, "Outstanding")
    c.drawRightString(W - margin - 2 * mm, y - 3 * mm, f"HK$ {outstanding:,.2f}")

    footer()
    c.showPage()
    c.save()
    return buf.getvalue()


# ---------------------------------------------------------------------------
# v3.2.0 — payslip email via Gmail (one button sends the month's payslips)
# ---------------------------------------------------------------------------
GMAIL_CONFIG_PATH = os.path.join(DATA_DIR, "gmail_config.json")


def load_gmail_config():
    try:
        with open(GMAIL_CONFIG_PATH) as f:
            cfg = json.load(f)
            return {"sender": str(cfg.get("sender", "")),
                    "app_password": str(cfg.get("app_password", ""))}
    except (OSError, ValueError):
        return {"sender": "", "app_password": ""}


def save_gmail_config(sender, app_password):
    tmp = GMAIL_CONFIG_PATH + ".tmp"
    with open(tmp, "w") as f:
        json.dump({"sender": sender.strip(), "app_password": app_password}, f)
    os.replace(tmp, GMAIL_CONFIG_PATH)


def send_payslips_via_gmail(payloads, summaries, company_name, sender, app_password):
    """Email one payslip PDF per employee to the address on their master record.
    Returns (sent [(name, address)], failed [(name, error)])."""
    import smtplib
    from email.message import EmailMessage
    summ_by = {}
    if summaries:
        for s in summaries:
            summ_by[s.get("employee")] = s
    emp = load_df("employees", EMP_COLS)
    sent, failed = [], []
    server = None
    try:
        server = smtplib.SMTP("smtp.gmail.com", 587, timeout=30)
        server.ehlo()
        server.starttls()
        server.login(sender, app_password)
        for p in payloads:
            name = p.get("employee") or ""
            try:
                rows = emp[emp["name"] == name]
                to = str(rows.iloc[-1]["email"]).strip() if not rows.empty else ""
                if not to or "@" not in to:
                    failed.append((name, "no email on the employee master"))
                    continue
                r = summ_by.get(name) or {}
                view = _payslip_view(p, r, load_payslip_lines(
                    name, int(p.get("year") or 0), int(p.get("month") or 0)))
                esum = round(sum(a for _, a in view["earnings"]), 2)
                dsum = round(sum(a for _, a in view["deductions"]), 2)
                net_show = round(esum - dsum, 2)
                msg = EmailMessage()
                msg["Subject"] = f"{company_name} — Payslip {p.get('period', '')}".replace("  ", " ").strip()
                msg["From"] = sender
                msg["To"] = to
                msg.set_content(
                    f"Hi {p.get('full_name') or name},\n\n"
                    f"Please find attached your payslip for {p.get('period', '')}.\n"
                    f"Net salary: HK$ {net_show:,.2f}\n\n"
                    f"{company_name}")
                pdf = generate_payslip_pdf(p, r, company_name=company_name)
                safe = re.sub(r"[^\w\-]+", "_", f"Payslip_{name}_{p.get('period', '')}")
                msg.add_attachment(pdf, maintype="application", subtype="pdf",
                                   filename=f"{safe}.pdf")
                server.send_message(msg)
                sent.append((name, to))
            except Exception as ex:
                failed.append((name, str(ex)[:140]))
    except Exception as ex:
        raise RuntimeError(f"Gmail connection failed: {ex}")
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass
    return sent, failed


# ---------------------------------------------------------------------------
# v3.3.0 — Google Sheets sync (read the ledger & human summary online)
# ---------------------------------------------------------------------------
try:
    import gspread
    HAS_GSHEET = True
except ImportError:
    HAS_GSHEET = False

GSHEETS_CONFIG_PATH = os.path.join(DATA_DIR, "gsheets_config.json")


def load_gsheets_config():
    try:
        with open(GSHEETS_CONFIG_PATH) as f:
            cfg = json.load(f)
            return {"spreadsheet_url": str(cfg.get("spreadsheet_url", ""))}
    except (OSError, ValueError):
        return {"spreadsheet_url": ""}


def save_gsheets_config(spreadsheet_url):
    tmp = GSHEETS_CONFIG_PATH + ".tmp"
    with open(tmp, "w") as f:
        json.dump({"spreadsheet_url": spreadsheet_url.strip()}, f)
    os.replace(tmp, GSHEETS_CONFIG_PATH)


def _gsheet_client():
    if not HAS_GSHEET:
        raise RuntimeError("gspread is not installed — run: pip install gspread google-auth")
    sa_path = os.path.join(DATA_DIR, "service_account.json")
    if not os.path.exists(sa_path):
        raise RuntimeError("service account JSON missing — paste it in the Google Sheets sync box first.")
    return gspread.service_account(filename=sa_path)


def _open_worksheet(tab):
    client = _gsheet_client()
    key = load_gsheets_config()["spreadsheet_url"].strip()
    if not key:
        raise RuntimeError("No spreadsheet URL/ID saved yet.")
    sh = client.open_by_url(key) if "/" in key else client.open_by_key(key)
    try:
        return sh.worksheet(tab)
    except gspread.WorksheetNotFound:
        return sh.add_worksheet(title=tab, rows=400, cols=60)


def _cell(v):
    if v is None or pd.isna(v):
        return ""
    if isinstance(v, float):
        return round(v, 2)
    return str(v)


def sync_summary_to_gsheet(summ_df):
    """Replace the 'Monthly Summary' tab with the full ledger table. Returns row count."""
    ws = _open_worksheet("Monthly Summary")
    ws.clear()
    values = [[_cell(v) for v in row] for row in summ_df.itertuples(index=False, name=None)]
    ws.update([list(summ_df.columns)] + values)
    return len(values)


def sync_human_to_gsheet(text, tab="Human Summary"):
    """Replace a tab with the human-readable block (one cell, so line breaks are preserved)."""
    ws = _open_worksheet(tab)
    ws.clear()
    ws.update_cell(1, 1, text)
    return len(text)


# ---------------------------------------------------------------------------
# v3.3.1 — Option B: one-file HTML report into a folder you already sync
# ---------------------------------------------------------------------------
SHARE_COLS = ["employee", "package_type", "expected_hours", "actual_hours", "shortfall",
              "basic_pay", "hourly_pay", "ot_pay", "comm_total", "travel",
              "total_before_mpf", "mpf_employee", "total_after_mpf", "status"]
SHARE_MONEY = {"expected_hours", "actual_hours", "shortfall", "basic_pay", "hourly_pay",
               "ot_pay", "comm_total", "travel", "total_before_mpf", "mpf_employee",
               "total_after_mpf"}
HTML_EXPORT_CONFIG_PATH = os.path.join(DATA_DIR, "html_export_config.json")


def load_html_export_config():
    try:
        with open(HTML_EXPORT_CONFIG_PATH) as f:
            return {"folder": str(json.load(f).get("folder", ""))}
    except (OSError, ValueError):
        return {"folder": ""}


def save_html_export_config(folder):
    tmp = HTML_EXPORT_CONFIG_PATH + ".tmp"
    with open(tmp, "w") as f:
        json.dump({"folder": folder.strip()}, f)
    os.replace(tmp, HTML_EXPORT_CONFIG_PATH)


def _share_table(rows_dicts):
    df = pd.DataFrame(rows_dicts)
    cols = [c for c in SHARE_COLS if c in df.columns]
    df = df[cols].copy()
    for c in df.columns:
        if c in SHARE_MONEY:
            df[c] = df[c].map(lambda v: f"{safe_float(v):,.2f}")
        else:
            df[c] = df[c].map(lambda v: str(v))
    return df


def build_html_report(summaries, payloads, year, month, company_name="SEVENS"):
    """One-file styled HTML report: summary table + human-readable blocks (v3.3.1)."""
    from html import escape
    human = escape(format_team_human_summaries(payloads, summaries))
    df = _share_table(summaries)
    head = "".join(f"<th>{escape(str(c))}</th>" for c in df.columns)
    rows_html = ""
    for _, r in df.iterrows():
        tds = "".join((f"<td class='num'>{r[c]}</td>" if c in SHARE_MONEY
                       else f"<td>{escape(str(r[c]))}</td>") for c in df.columns)
        rows_html += f"<tr>{tds}</tr>"
    total_net = sum(safe_float(s.get("total_after_mpf")) for s in summaries)
    total_gross = sum(safe_float(s.get("total_before_mpf")) for s in summaries)
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{escape(company_name)} payroll {year}-{month:02d}</title>
<style>
body {{ font-family: -apple-system, 'Segoe UI', Arial, sans-serif; margin: 24px; color: #111; }}
h1 {{ font-size: 20px; margin: 0 0 4px; }}
h2 {{ font-size: 15px; margin: 24px 0 8px; border-bottom: 2px solid #333; padding-bottom: 4px; }}
.meta {{ color: #666; font-size: 12px; margin-bottom: 16px; }}
table {{ border-collapse: collapse; width: 100%; font-size: 13px; }}
th, td {{ border: 1px solid #999; padding: 4px 8px; text-align: left; }}
th {{ background: #eee; }}
td.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
pre {{ background: #f7f7f7; border: 1px solid #ddd; padding: 12px; font-size: 13px;
       overflow-x: auto; white-space: pre-wrap; }}
</style></head><body>
<h1>{escape(company_name)} — Payroll {calendar.month_name[month]} {year}</h1>
<div class="meta">Generated {datetime.now().strftime("%Y-%m-%d %H:%M")} · {len(df)} employee(s) ·
total before MPF HK$ {total_gross:,.2f} · total net HK$ {total_net:,.2f}</div>
<h2>Summary table</h2>
<table><tr>{head}</tr>{rows_html}</table>
<h2>Human-readable summary</h2>
<pre>{human}</pre>
</body></html>"""


def export_html_report(year, month, folder, company_name="SEVENS"):
    """Write payroll_YYYY-MM.html into the given (synced) folder. Returns the path,
    or None when no saved rows exist for the month."""
    summ = load_df("monthly_summary", SUMMARY_COLS)
    rows_df = summ[(summ["year"] == year) & (summ["month"] == month)]
    if rows_df.empty:
        return None
    emp = load_df("employees", EMP_COLS)
    payloads = _ledger_payloads(rows_df, emp)
    html_txt = build_html_report(rows_df.to_dict("records"), payloads, year, month, company_name)
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"payroll_{year}-{month:02d}.html")
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(html_txt)
    os.replace(tmp, path)
    return path


def generate_payslip_zip(payloads, summaries=None, company_name="SEVENS"):
    """ZIP of individual payslip PDFs. Returns bytes."""
    summ_by = {}
    if summaries:
        for s in summaries:
            summ_by[s.get("employee")] = s
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        for p in payloads:
            name = p.get("employee") or "employee"
            period = p.get("period") or f"{p.get('year')}-{int(p.get('month', 0)):02d}"
            safe = re.sub(r"[^\w\-]+", "_", f"{name}_{period}")
            pdf = generate_payslip_pdf(p, summ_by.get(name), company_name=company_name)
            z.writestr(f"Payslip_{safe}.pdf", pdf)
    return zbuf.getvalue()


def normalize_holiday_dates(text):
    out = set()
    for d in re.findall(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", str(text)):
        try:
            out.add(datetime.strptime(d.replace("/", "-"), "%Y-%m-%d").date().isoformat())
        except ValueError:
            pass
    return out


_pm = date.today().replace(day=1) - timedelta(days=1)   # payroll is normally run for last month
DEF_Y, DEF_M = _pm.year, _pm.month

# ---------------------------------------------------------------------------
# Shell: sidebar + page routing
# ---------------------------------------------------------------------------
st.set_page_config(page_title="HK Payroll Helper", page_icon="🧾", layout="wide")
st.markdown("""
<style>
[data-testid="stSidebar"] h1 {font-size: 1.4rem; margin-bottom: 0;}
</style>
""", unsafe_allow_html=True)

PAGES = {
    "👥 1. Employee Master": "emp", "🕐 2. Attendance": "att",
    "🛒 3. Channel Sales": "sales", "💰 4. Monthly Calculation": "calc",
    "📈 5. Continuous Contract": "cc",
    "🔍 6. Audit View": "audit",
    "📤 7. Export / Payslip": "exp",
    "📒 8. Monthly Summary": "sum", "🕑 9. History": "hist",
    "📊 10. Data (addon)": "pdata", "🧾 11. Payslip Generator (addon)": "ppay",
}
with st.sidebar:
    st.title("🧾 HK Payroll")
    st.caption("SEVENS · v3.3.1")
    st.divider()
    page = st.radio("Go to", list(PAGES))
    st.divider()
    st.download_button("⬇ Backup all data (zip)", backup_zip(),
                       f"payroll_backup_{date.today().isoformat()}.zip", mime="application/zip")
    st.caption(f"Data folder: {DATA_DIR}")
pg = PAGES[page]

if "_flash" in st.session_state:
    _kind, _msg = st.session_state.pop("_flash")
    getattr(st, _kind)(_msg)

# =========================== 1. EMPLOYEE MASTER ===========================
FORM_DEFAULTS = {
    "ef_name": "", "ef_full_name": "", "ef_job_title": "", "ef_email": "",
    "ef_team": "(none)", "ef_team_new": "",
    "ef_join": date.today(), "ef_pkg": "fixed_monthly",
    "ef_entry_start": date.today(), "ef_entry_end": "", "ef_reason": "",
    "ef_pay_method": "Bank transfer",
    "ef_basic": 0.0, "ef_hr": 0.0, "ef_hpd": 8.0, "ef_pattern": "5-day",
    "ef_travel": 0.0, "ef_ot": 0.0, "ef_cs": 0.0, "ef_cm": 0.0, "ef_cp": 0.0,
    "ef_prob": False, "ef_rule": "none",
    "ef_sub_name": "", "ef_sub_amt": 0.0, "ef_ded_name": "", "ef_ded_amt": 0.0,
    "ef_mpf_emp": 5.0, "ef_mpf_er": 5.0, "ef_mpf_started": False,
    "ef_mpf_start": "", "ef_mpf_note": "", "ef_outstanding": 0.0, "ef_notes": "",
}


def _load_preset():
    """Selectbox callback: fill the form ONCE when a person is chosen (not on every rerun)."""
    st.session_state.update(FORM_DEFAULTS)
    sel = st.session_state.get("load_emp")
    if not sel or sel == "(new employee)":
        return
    rows = load_df("employees", EMP_COLS)
    rows = rows[rows["name"] == sel].sort_values("entry_start")
    if rows.empty:
        return
    p = rows.iloc[-1].to_dict()
    st.session_state.update({
        "ef_name": p["name"],
        "ef_full_name": str(p.get("full_name", "")),
        "ef_job_title": str(p.get("job_title", "")),
        "ef_email": str(p.get("email", "")),
        "ef_team": (str(p["team"]).strip() or "(none)"), "ef_team_new": "",
        "ef_join": to_date(p["join_date"]), "ef_pkg": p["package_type"] or "fixed_monthly",
        "ef_pay_method": (str(p.get("payment_method", "")).strip() or "Bank transfer"),
        "ef_basic": safe_float(p["basic_monthly"]), "ef_hr": safe_float(p["hourly_rate"]),
        "ef_hpd": safe_float(p["hours_per_day"], 8), "ef_pattern": p["work_pattern"] or "5-day",
        "ef_travel": safe_float(p["travel_subsidy"]), "ef_ot": safe_float(p["ot_rate"]),
        "ef_cs": safe_float(p["comm_sevens_pct"]), "ef_cm": safe_float(p["comm_meatdevil_pct"]),
        "ef_cp": safe_float(p["comm_patty_pct"]), "ef_prob": truthy(p["probation"]),
        "ef_rule": p["shortfall_rule"] or "pay_full_recover_next_month",
        "ef_mpf_emp": safe_float(p["mpf_employee_pct"], 5), "ef_mpf_er": safe_float(p["mpf_employer_pct"], 5),
        "ef_mpf_started": truthy(p["mpf_started"]), "ef_mpf_start": str(p["mpf_start_date"])[:10],
        "ef_mpf_note": p["mpf_enrollment_note"],
        "ef_sub_name": p["subsidy_name"], "ef_sub_amt": safe_float(p["subsidy_amount"]),
        "ef_ded_name": p["deduction_name"], "ef_ded_amt": safe_float(p["deduction_amount"]),
        "ef_outstanding": safe_float(p["outstanding_hours"]),
        "ef_notes": p["notes"],
    })


if pg == "emp":
    st.header("👥 Employee Master")
    st.caption("One row per person per version — packages, rates, MPF, commission %, outstanding hours. "
               "All changes are logged in History.")
    emp = load_df("employees", EMP_COLS)
    display_cols = ["name", "full_name", "job_title", "email", "team", "join_date",
                    "entry_start", "entry_end", "change_reason",
                    "package_type", "basic_monthly", "hourly_rate",
                    "hours_per_day", "work_pattern", "travel_subsidy", "ot_rate",
                    "comm_sevens_pct", "comm_meatdevil_pct", "comm_patty_pct",
                    "subsidy_name", "subsidy_amount", "deduction_name", "deduction_amount",
                    "probation", "mpf_started", "mpf_start_date", "outstanding_hours", "shortfall_rule"]
    show_df(emp[[c for c in display_cols if c in emp.columns]])

    t_view, t_edit, t_hol = st.tabs(["📂 CSV Import / Export / Delete", "✏️ Add / Edit Form", "🗓️ Public Holidays"])

    # ---------- Tab: CSV ----------
    with t_view:
        st.markdown("**Bulk maintenance** — export, edit in Excel, re-import. Import matches name + entry_start (upsert).")
        ce1, ce2, ce3 = st.columns([1, 2, 1])
        ce1.download_button("⬇ Export employees CSV",
                            emp.to_csv(index=False).encode("utf-8-sig"),
                            "employees_export.csv", mime="text/csv", disabled=emp.empty)
        ce1.download_button("⬇ Blank template (headers)",
                            pd.DataFrame(columns=EMP_COLS).to_csv(index=False).encode("utf-8-sig"),
                            "employees_template.csv", mime="text/csv")
        up_emp = ce2.file_uploader("Import employees CSV", type=["csv"], key="empcsv")
        replace_all = ce3.checkbox("Replace entire master",
                                   help="Anyone NOT in the uploaded file is deleted.")
        if up_emp:
            try:
                df_i = read_csv_upload(up_emp)
            except Exception as ex:
                st.error(f"Could not read file: {ex}")
                df_i = None
            if df_i is not None:
                if "entry_start" not in df_i.columns:
                    df_i["entry_start"] = df_i["join_date"] if "join_date" in df_i.columns else ""
                    st.info("No entry_start column found — defaulted to join_date for all rows.")
                for c, default in (("entry_end", ""), ("change_reason", "csv import")):
                    if c not in df_i.columns:
                        df_i[c] = default
                missing = [c for c in EMP_COLS if c not in df_i.columns]
                st.caption(f"{len(df_i)} row(s) read.")
                if missing:
                    st.error(f"Missing columns: {missing}. Export first to get the exact headers.")
                elif st.button("Run employee CSV import", type="primary"):
                    created = updated = 0
                    errs = []
                    for n, row in df_i.iterrows():
                        nm = str(row["name"]).strip()
                        if not nm:
                            continue
                        try:
                            vals = {}
                            for c in EMP_COLS:
                                v = row[c]
                                if c in NUMERIC_EMP_COLS:
                                    vals[c] = safe_float(v)
                                elif c in BOOL_EMP_COLS:
                                    vals[c] = truthy(v)
                                elif c in ("join_date", "entry_start", "entry_end", "mpf_start_date"):
                                    vals[c] = norm_date(v)
                                else:
                                    vals[c] = str(v)
                            vals["name"] = nm
                            if not vals["entry_start"]:
                                vals["entry_start"] = vals["join_date"]
                            if not vals["entry_start"]:
                                raise ValueError("entry_start and join_date both blank")
                        except ValueError as ex:
                            errs.append(f"Row {n + 2} ({nm}): {ex} — skipped")
                            continue
                        existing = emp[(emp["name"] == nm) & (emp["entry_start"] == vals["entry_start"])]
                        if existing.empty:
                            created += 1
                            log_history(nm, "create", "ALL", "", f"csv_import v{vals['entry_start']}",
                                        "New version via CSV import")
                        else:
                            updated += 1
                            log_history(nm, "csv_import", "ALL", f"version {vals['entry_start']}",
                                        "see new values", "Version replaced via CSV import")
                            emp = emp.drop(existing.index)
                        emp = concat_rows(emp, pd.DataFrame([vals]))
                    if replace_all:
                        keep_names = {str(x).strip() for x in df_i["name"]}
                        for d in sorted(set(emp.loc[~emp["name"].isin(keep_names), "name"])):
                            log_history(d, "delete", "ALL", "exists", "deleted", "Removed by CSV replace-all")
                        emp = emp[emp["name"].isin(keep_names)]
                    save_df(emp.reset_index(drop=True), "employees")
                    for er in errs:
                        st.error(er)
                    flash(f"Import done: {created} created, {updated} updated"
                          + (", replace-all applied" if replace_all else "")
                          + (f" · {len(errs)} row(s) skipped (see History for the rest)" if errs else ""))
                    if not errs:
                        st.rerun()
                    else:
                        st.warning(f"Import done with {len(errs)} skipped row(s) — fix them and re-import.")
        st.divider()
        st.markdown("**Danger zone — delete a version**")
        if not emp.empty:
            opts = {i: f"{r['name']} | {r['entry_start'] or '?'} → {r['entry_end'] or 'current'}"
                    for i, r in emp.iterrows()}
            dz1, dz2, dz3 = st.columns([2, 1, 1])
            del_idx = dz1.selectbox("Version to delete", list(opts), format_func=opts.get, key="del_ver")
            sure = dz2.checkbox("I'm sure", key=f"del_ver_ok_{st.session_state.get('del_n', 0)}")
            if dz3.button("Delete version (history kept)"):
                if not sure:
                    st.warning("Tick 'I'm sure' first.")
                else:
                    r = emp.loc[del_idx]
                    log_history(r["name"], "delete", "ALL", f"version {r['entry_start']}", "deleted",
                                "Version removed from master")
                    save_df(emp.drop(del_idx).reset_index(drop=True), "employees")
                    st.session_state["del_n"] = st.session_state.get("del_n", 0) + 1
                    flash(f"Deleted {opts[del_idx]}")
                    st.rerun()

    # ---------- Tab: form ----------
    with t_edit:
        st.caption("Pick an existing employee to load their latest values, change what changed, then Save. "
                   "Same entry-start date = edit that version in place · later date = NEW version "
                   "(previous version is closed the day before).")
        for k, v in FORM_DEFAULTS.items():
            st.session_state.setdefault(k, v)
        st.selectbox("Load employee into form",
                     ["(new employee)"] + sorted(emp["name"].unique().tolist()),
                     key="load_emp", on_change=_load_preset)

        with st.form("emp_form"):
            st.markdown("**Identity & package**")
            c1, c2, c3, c4 = st.columns(4)
            name = c1.text_input("Name *", key="ef_name")
            join = c2.date_input("Join date", key="ef_join")
            pkg = c3.selectbox("Package type", ["fixed_monthly", "hourly", "hybrid_prestart"], key="ef_pkg",
                               help="hybrid_prestart: tracks shortfall like fixed; put pre-start hourly pay in Other adjustment.")
            teams_now = sorted({str(x).strip() for x in emp["team"] if str(x).strip()})
            _preset_team = st.session_state.get("ef_team", "(none)")
            if _preset_team not in ("(none)",) and _preset_team not in teams_now:
                teams_now = teams_now + [_preset_team]
            team_sel = c4.selectbox("Team", ["(none)"] + teams_now + ["＋ new team..."], key="ef_team",
                                    help="Used to filter the batch view on the Monthly Calculation page.")
            team_new = ""
            if team_sel == "＋ new team...":
                team_new = st.text_input("New team name", key="ef_team_new")
            c1f, c2f, c3f = st.columns(3)
            full_name = c1f.text_input("Full name (for payslip — blank = short name)", key="ef_full_name",
                                       placeholder="e.g. Cheryl, Agoyaoy Cabalo")
            job_title = c2f.text_input("Job title (on payslip)", key="ef_job_title",
                                       placeholder="e.g. Kitchen Helper")
            email = c3f.text_input("Email (for payslip delivery)", key="ef_email",
                                   placeholder="name@gmail.com")
            pay_method = st.selectbox("Payment preference", ["Bank transfer", "Cheque", "Cash"],
                                      key="ef_pay_method")
            st.markdown("**Versioning** — promotions & rate changes create a NEW entry; old entries stay untouched.")
            v1, v2 = st.columns(2)
            entry_start = v1.date_input("Entry start (effective date) *", key="ef_entry_start")
            entry_end_txt = v2.text_input("Entry end (YYYY-MM-DD, blank = current)", key="ef_entry_end")
            change_reason = st.text_input("Change reason (e.g. Promotion, hourly rate change)", key="ef_reason")
            c4, c5, c6 = st.columns(3)
            basic = c4.number_input("Basic monthly (HKD)", min_value=0.0, step=100.0, key="ef_basic")
            hr = c5.number_input("Hourly rate (HKD)", min_value=0.0, step=1.0, key="ef_hr")
            hpd = c6.number_input("Expected hours / day", min_value=0.0, step=0.5, key="ef_hpd")
            c7, c8, c9 = st.columns(3)
            pattern = c7.selectbox("Work pattern", ["5-day", "5.5-day"], key="ef_pattern")
            travel = c8.number_input("Travel subsidy (monthly HKD)", min_value=0.0, step=50.0, key="ef_travel")
            ot = c9.number_input("OT rate (HKD/hour, 0 = use hour value)", min_value=0.0, step=1.0, key="ef_ot")
            st.markdown("**Open-name monthly adjustments** — fixed HKD, applied every month")
            c20, c21, c22, c23 = st.columns(4)
            sub_name = c20.text_input("Subsidy label", key="ef_sub_name", placeholder="e.g. Meal allowance")
            sub_amt = c21.number_input("Subsidy HKD/mo", min_value=0.0, step=50.0, key="ef_sub_amt")
            ded_name = c22.text_input("Deduction label", key="ef_ded_name", placeholder="e.g. Advance repayment")
            ded_amt = c23.number_input("Deduction HKD/mo", min_value=0.0, step=50.0, key="ef_ded_amt")
            st.markdown("**Commission % by channel** (of that channel's sales)")
            c10, c11, c12 = st.columns(3)
            comm_s = c10.number_input("SEVENS %", min_value=0.0, step=0.1, format="%.2f", key="ef_cs")
            comm_m = c11.number_input("MEAT DEVIL %", min_value=0.0, step=0.1, format="%.2f", key="ef_cm")
            comm_p = c12.number_input("PATTY %", min_value=0.0, step=0.1, format="%.2f", key="ef_cp")
            st.markdown("**Status & shortfall rule**")
            c13, c14 = st.columns(2)
            prob = c13.checkbox("On probation", key="ef_prob")
            rule = c14.selectbox("Shortfall rule", ["none", "pay_full_recover_next_month", "pay_actual"],
                                 key="ef_rule",
                                 help="v2.3: all three rules now mean the same thing - FULL month basic, and the "
                                      "month's shortfall is carried into outstanding hours. Deduct only via the "
                                      "'Shortfall hours to deduct' input on the Calculation page (x hour value rate). "
                                      "This field is kept for record.")
            st.markdown("**MPF** — calculated on basic salary only (default 5% / 5%)")
            c15, c16, c17 = st.columns(3)
            mpf_emp = c15.number_input("Employee MPF %", min_value=0.0, step=0.5, key="ef_mpf_emp")
            mpf_er = c16.number_input("Employer MPF %", min_value=0.0, step=0.5, key="ef_mpf_er")
            mpf_started = c17.checkbox("MPF started / enrolled", key="ef_mpf_started")
            c18, c19 = st.columns(2)
            mpf_start_txt = c18.text_input("MPF start date (YYYY-MM-DD, optional)", key="ef_mpf_start")
            mpf_note = c19.text_input("Enrollment confirmation note", key="ef_mpf_note",
                                      placeholder="e.g. Enrolled 2026-08-15, scheme ABC")
            outstanding = st.number_input("Outstanding / shortfall hours carried forward (opening balance)",
                                          min_value=0.0, step=0.25, key="ef_outstanding")
            notes = st.text_area("Notes (continuous-contract status, special rules)", key="ef_notes")
            submitted = st.form_submit_button("💾 Save version", type="primary")

        if submitted:
            try:
                ee = norm_date(entry_end_txt)
                mpf_sd = norm_date(mpf_start_txt)
                err = ""
            except ValueError as ex:
                ee = mpf_sd = ""
                err = str(ex)
            es = entry_start.isoformat()
            name = name.strip()
            if not name:
                st.error("Name is required.")
            elif err:
                st.error(f"Date problem: {err}. Use YYYY-MM-DD.")
            elif ee and ee < es:
                st.error("Entry end is before entry start.")
            else:
                team_val = (team_new.strip() if team_sel == "＋ new team..."
                            else ("" if team_sel == "(none)" else team_sel))
                new_vals = {"name": name, "full_name": full_name.strip(), "job_title": job_title.strip(),
                            "email": email.strip(),
                            "team": team_val, "join_date": join.isoformat(),
                            "payment_method": pay_method,
                            "entry_start": es, "entry_end": ee, "change_reason": change_reason,
                            "package_type": pkg,
                            "basic_monthly": basic, "hourly_rate": hr, "hours_per_day": hpd,
                            "work_pattern": pattern, "travel_subsidy": travel, "ot_rate": ot,
                            "comm_sevens_pct": comm_s, "comm_meatdevil_pct": comm_m, "comm_patty_pct": comm_p,
                            "probation": prob, "shortfall_rule": rule,
                            "mpf_employee_pct": mpf_emp, "mpf_employer_pct": mpf_er,
                            "mpf_started": mpf_started, "mpf_start_date": mpf_sd,
                            "mpf_enrollment_note": mpf_note,
                            "subsidy_name": sub_name.strip(), "subsidy_amount": sub_amt,
                            "deduction_name": ded_name.strip(), "deduction_amount": ded_amt,
                            "outstanding_hours": outstanding, "notes": notes}
                emp = load_df("employees", EMP_COLS)
                same_version = emp[(emp["name"] == name) & (emp["entry_start"] == es)]
                closed_note = ""
                if not same_version.empty:
                    old_row = same_version.iloc[0]
                    for field, new_v in new_vals.items():
                        if str(old_row.get(field, "")) != str(new_v):
                            log_history(name, "update", field, old_row.get(field, ""), new_v,
                                        f"Edit of version starting {es}")
                    emp = emp.drop(same_version.index)
                else:
                    mine = emp[emp["name"] == name]
                    # close earlier open version(s) the day before the new one starts
                    prev = mine[(mine["entry_start"] < es) & (mine["entry_end"] == "")]
                    close_d = (entry_start - timedelta(days=1)).isoformat()
                    for idx in prev.index:
                        emp.loc[idx, "entry_end"] = close_d
                        log_history(name, "update", "entry_end", "", close_d,
                                    f"Closed by new version starting {es}: {change_reason or 'no reason given'}")
                    if not prev.empty:
                        closed_note = f" Previous version closed at {close_d}."
                    # historical insert: end this version before the next later one
                    later = mine[mine["entry_start"] > es]
                    if not ee and not later.empty:
                        new_vals["entry_end"] = (to_date(later["entry_start"].min()) - timedelta(days=1)).isoformat()
                    log_history(name, "create_version", "entry_start", "", es,
                                f"New version: {change_reason or 'no reason given'}")
                emp = concat_rows(emp, pd.DataFrame([new_vals]))
                save_df(emp, "employees")
                flash(f"Saved version for {name} effective {es}.{closed_note}")
                st.rerun()

    # ---------- Tab: holidays ----------
    with t_hol:
        st.markdown(f"**{len(HOLIDAYS)} holidays currently loaded**")
        st.caption("Paste the gazette list in any format (YYYY-MM-DD or YYYY/M/D, comma or line separated), "
                   "or upload a CSV with dates anywhere in the file.")
        paste_h = st.text_area("Paste holiday dates", height=110,
                               placeholder="2027-01-01\n2027-02-06, 2027-02-07, 2027-02-08")
        if st.button("Add pasted holidays") and paste_h.strip():
            found = normalize_holiday_dates(paste_h)
            new = {d for d in found if d not in HOLIDAYS}
            HOLIDAYS |= new
            save_holidays(HOLIDAYS)
            flash(f"Added {len(new)} new holiday date(s) ({len(found)} recognised).")
            st.rerun()
        up_h = st.file_uploader("Or upload holidays CSV", type=["csv"], key="holcsv")
        if up_h:
            found = normalize_holiday_dates(up_h.getvalue().decode("utf-8-sig", errors="ignore"))
            if st.button(f"Add {len(found)} date(s) from CSV"):
                new = {d for d in found if d not in HOLIDAYS}
                HOLIDAYS |= new
                save_holidays(HOLIDAYS)
                flash(f"Added {len(new)} new holiday date(s).")
                st.rerun()
        hy1, hy2 = st.columns([1, 2])
        def_year = hy1.selectbox("Built-in HK defaults", sorted(DEFAULT_HOLIDAYS), key="defyear")
        if hy2.button(f"Load {def_year} defaults"):
            new = {d for d in DEFAULT_HOLIDAYS[def_year] if d not in HOLIDAYS}
            HOLIDAYS |= set(DEFAULT_HOLIDAYS[def_year])
            save_holidays(HOLIDAYS)
            flash(f"Loaded {len(DEFAULT_HOLIDAYS[def_year])} holidays for {def_year} ({len(new)} new).")
            st.rerun()
        rem = st.multiselect("Remove holiday(s)", sorted(HOLIDAYS))
        if st.button("Remove selected") and rem:
            for d in rem:
                HOLIDAYS.discard(d)
            save_holidays(HOLIDAYS)
            st.rerun()

# =========================== 2. ATTENDANCE ===========================
elif pg == "att":
    st.header("🕐 Attendance")
    st.caption("Import the 企业微信 daily report, or enter manually. Hours rounded to the nearest 15 minutes. "
               "One record per employee per day — re-importing a day replaces it.")
    emp = load_df("employees", EMP_COLS)
    if emp.empty:
        st.warning("Add employees first (page 1).")
        st.stop()

    t_imp, t_man, t_fix, t_all = st.tabs(["📥 Import WeChat xlsx", "✍️ Manual Entry",
                                          "🔧 Update Records", "📋 All Records / Delete"])

    with t_imp:
        st.markdown("**Step 1** — upload 上下班打卡_日报 (.xlsx)")
        st.caption("Reads the 打卡详情 sheet (one row per punch). Names not in the employee master are "
                   "**not** skipped — Step 1b asks you to confirm or create the master entry.")
        up = st.file_uploader("WeChat Work daily report", type=["xlsx"])
        if up:
            db = st.number_input("Default break per day (hours, subtracted before rounding)",
                                 min_value=0.0, step=0.5, value=0.0)
            try:
                recs, seen_names, skipped = parse_wework_detail(up, default_break=db)
            except Exception as ex:
                st.error(f"Could not read this file: {ex}")
                recs, seen_names, skipped = pd.DataFrame(columns=ATT_COLS), {}, []
            # auto-apply remembered mappings (puji -> Pujiati etc.); blank master_name = skipped
            aliases = load_name_aliases()
            amap = {r["csv_name"]: r["master_name"] for _, r in aliases.iterrows()
                    if str(r["master_name"]).strip()}
            skip_names = set(aliases.loc[aliases["master_name"].astype(str).str.strip() == "", "csv_name"])
            if not recs.empty:
                recs = recs[~recs["employee"].isin(skip_names)]
                recs["employee"] = recs["employee"].map(lambda n: amap.get(n, n))
            emp = load_df("employees", EMP_COLS)   # refresh (an employee may just have been created)
            emp_names = set(emp["name"].astype(str))
            unresolved = sorted({n for n in recs["employee"] if n not in emp_names}) if not recs.empty else []
            if recs.empty:
                st.warning("No punch records found in this file (after remembered skips).")
                for s in skipped:
                    st.caption("⚠️ " + s)
            else:
                recs = recs.reset_index(drop=True)
                # ---------------- Step 1b: name resolution (never silently skipped) ----------------
                if unresolved:
                    st.warning(f"**Step 1b — {len(unresolved)} name(s) not in the employee master.** "
                               "Map each to a master entry, create the employee, or skip for this month:")
                    for n in unresolved:
                        accts = ", ".join(sorted(a for a in seen_names.get(n, set()) if a)) or "—"
                        st.markdown(f"**`{n}`** (account: {accts})")
                        sugs = suggest_matches(n, sorted(emp_names))
                        opts = (["— decide below —"] + sugs
                                + ["＋ Create new employee…", "⏭ Skip this month"])
                        choice = st.selectbox(f"Resolve `{n}`", opts, key=f"v3_map_{n}")
                        if choice == "＋ Create new employee…":
                            PKG_DEFAULTS = {"fixed_monthly": (0.0, 0.0, 8.0),
                                            "hourly": (0.0, 75.0, 0.0),
                                            "hybrid_prestart": (0.0, 0.0, 8.0)}

                            def _v3_reset_pkg(n_):
                                for k_ in (f"v3_basic_{n_}", f"v3_hr_{n_}", f"v3_hpd_{n_}"):
                                    st.session_state.pop(k_, None)

                            ne_pkg = st.selectbox("Package type",
                                                  ["fixed_monthly", "hourly", "hybrid_prestart"],
                                                  key=f"v3_pkg_{n}",
                                                  on_change=_v3_reset_pkg, args=(n,))
                            ne_basic_d, ne_hr_d, ne_hpd_d = PKG_DEFAULTS[ne_pkg]
                            if ne_pkg == "hourly":
                                st.caption("Hourly defaults: hours/day 0 · hourly rate 75 · monthly basic 0.")

                            def _ni(label, key, value, **kw):
                                if key in st.session_state:
                                    return st.number_input(label, key=key, **kw)
                                return st.number_input(label, key=key, value=value, **kw)

                            def _di(label, key, value):
                                if key in st.session_state:
                                    return st.date_input(label, key=key)
                                return st.date_input(label, value=value, key=key)

                            with st.form(f"v3_newemp_{n}"):
                                st.caption("Minimal entry — the full package/MPF/commission details can be "
                                           "edited afterwards in the Employee Master.")
                                c1, c2, c3 = st.columns(3)
                                ne_basic = _ni("Basic monthly (HKD)", f"v3_basic_{n}", ne_basic_d,
                                               min_value=0.0, step=100.0)
                                ne_hr = _ni("Hourly rate (HKD)", f"v3_hr_{n}", ne_hr_d,
                                            min_value=0.0, step=1.0)
                                ne_hpd = _ni("Expected hours / day", f"v3_hpd_{n}", ne_hpd_d,
                                             min_value=0.0, step=0.5)
                                c4, c5 = st.columns(2)
                                ne_join = _di("Join date", f"v3_join_{n}", date.today())
                                if st.form_submit_button(f"Create employee “{n}”"):
                                    new_vals = {"name": n, "team": "", "join_date": ne_join.isoformat(),
                                                "entry_start": ne_join.isoformat(), "entry_end": "",
                                                "change_reason": "created from WeChat import",
                                                "package_type": ne_pkg, "basic_monthly": ne_basic,
                                                "hourly_rate": ne_hr, "hours_per_day": ne_hpd,
                                                "work_pattern": "5-day", "travel_subsidy": 0.0,
                                                "ot_rate": 0.0, "comm_sevens_pct": 0.0,
                                                "comm_meatdevil_pct": 0.0, "comm_patty_pct": 0.0,
                                                "probation": False,
                                                "shortfall_rule": "pay_full_recover_next_month",
                                                "mpf_employee_pct": 5.0, "mpf_employer_pct": 5.0,
                                                "mpf_started": False, "mpf_start_date": "",
                                                "mpf_enrollment_note": "",
                                                "subsidy_name": "", "subsidy_amount": 0.0,
                                                "deduction_name": "", "deduction_amount": 0.0,
                                                "outstanding_hours": 0.0,
                                                "notes": "created during attendance import (v3)"}
                                    save_df(concat_rows(emp, pd.DataFrame([new_vals])), "employees")
                                    log_history(n, "create", "ALL", "", "import_v3",
                                                "New employee created from WeChat import")
                                    flash(f"Created employee “{n}”.")
                                    st.rerun()
                    if st.button("Apply name mapping", type="primary"):
                        names_now = set(load_df("employees", EMP_COLS)["name"].astype(str))
                        al = load_name_aliases()
                        changes = []
                        for n in unresolved:
                            ch = st.session_state.get(f"v3_map_{n}", "— decide below —")
                            if ch in names_now:
                                al = concat_rows(al, pd.DataFrame([{"csv_name": n, "master_name": ch}]))
                                changes.append(f"“{n}” → {ch} (remembered)")
                            elif ch == "⏭ Skip this month":
                                al = concat_rows(al, pd.DataFrame([{"csv_name": n, "master_name": ""}]))
                                changes.append(f"“{n}” skipped this month")
                        save_name_aliases(al)
                        flash("Name mapping applied — " + "; ".join(changes)
                              if changes else "Nothing to apply — choose a resolution for each name.")
                        st.rerun()
                    st.stop()   # hold here until every name is resolved
                # ---------------- Step 2: unpaired-punch review ----------------
                # Manual fixes survive reruns in st.session_state["v3_fixes"], keyed (employee, date).
                fixes = st.session_state.setdefault("v3_fixes", {})
                for (fix_emp, fix_date), vals in list(fixes.items()):
                    hit = recs[(recs["employee"] == fix_emp) & (recs["date"] == fix_date)]
                    if not hit.empty:
                        i = hit.index[0]
                        raw = compute_raw_hours(vals["start"], vals["end"], safe_float(vals["break_hours"]))
                        if raw and raw > 0:
                            recs.loc[i, ["start", "end", "break_hours"]] = [
                                vals["start"], vals["end"], safe_float(vals["break_hours"])]
                            recs.loc[i, "raw_hours"] = raw
                            recs.loc[i, "rounded_hours"] = round15(raw)
                            recs.loc[i, "notes"] = vals["notes"]
                flag_idx = recs.index[recs["notes"].str.contains("unpaired punch", na=False)]
                if len(flag_idx) > 0:
                    st.warning(f"**Step 2 — review:** {len(flag_idx)} day(s) with an unpaired punch. "
                               "Fix the missing time below, or leave it — it imports as 0h, flagged, "
                               "and can be corrected later in Manual Entry.")
                    show_df(recs.loc[flag_idx, ["employee", "date", "start", "end", "break_hours", "notes"]])

                    def _v3_fix_pick_changed():
                        for k_ in ("v3_fix_start", "v3_fix_end", "v3_fix_break"):
                            st.session_state.pop(k_, None)

                    labels = {i: f"{recs.loc[i, 'employee']}  ·  {recs.loc[i, 'date']}  ·  {recs.loc[i, 'notes']}"
                              for i in flag_idx}
                    pick_i = st.selectbox("Fix which day?", list(labels), format_func=labels.get,
                                          key="v3_fix_pick", on_change=_v3_fix_pick_changed)
                    r0 = recs.loc[pick_i]

                    def _txt(label, key, value):
                        if key in st.session_state:
                            return st.text_input(label, key=key)
                        return st.text_input(label, value=value, key=key)

                    def _ni2(label, key, value, **kw):
                        if key in st.session_state:
                            return st.number_input(label, key=key, **kw)
                        return st.number_input(label, key=key, value=value, **kw)

                    f1, f2, f3 = st.columns(3)
                    fx_start = _txt("Start (HH:MM)", "v3_fix_start", str(r0["start"]))
                    fx_end = _txt("End (HH:MM)", "v3_fix_end", str(r0["end"]))
                    fx_break = _ni2("Break (h)", "v3_fix_break", safe_float(r0["break_hours"]),
                                    min_value=0.0, step=0.5)
                    if st.button("💾 Save fix for this day", key="v3_fix_save"):
                        raw = compute_raw_hours(fx_start, fx_end, fx_break)
                        if not raw or raw <= 0:
                            st.error("Could not compute hours from those times — use HH:MM, end after start.")
                        else:
                            fixes[(r0["employee"], r0["date"])] = {
                                "start": fx_start, "end": fx_end, "break_hours": fx_break,
                                "notes": f"corrected after review (was: {r0['notes']})"}
                            flash(f"Fix saved for {r0['employee']} {r0['date']} — raw {raw}h → "
                                  f"rounded {round15(raw)}h. Click Import (Step 3) to write it.")
                            st.rerun()
                for s in skipped:
                    st.caption("⚠️ " + s)
                st.markdown(f"**Step 3 — import {len(recs)} record(s):**")
                show_df(recs)
                if st.button(f"Import {len(recs)} record(s)", type="primary"):
                    added, replaced = add_attendance(recs)
                    st.session_state.pop("v3_fixes", None)   # fixes are now in the attendance ledger
                    flash(f"Imported {added} record(s); {replaced} existing day(s) replaced.")
                    st.rerun()

    with t_man:
        names_set = set(emp["name"])
        st.markdown("#### Daily punches")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Paste rows** — one per line:  \n`Employee | YYYY-MM-DD | Start | End | Break(h) | Notes`")
            paste = st.text_area("Paste attendance rows", height=160,
                                 placeholder="Natalie | 2026-09-03 | 09:00 | 18:00 | 1 |")
            if st.button("Add pasted rows"):
                good, bad = [], []
                for line in paste.strip().splitlines():
                    if not line.strip():
                        continue
                    parts = [p.strip() for p in line.split("|")]
                    try:
                        if len(parts) < 5:
                            raise ValueError("need at least 5 fields")
                        e2, d, s, en, b = parts[0], norm_date(parts[1]), parts[2], parts[3], float(parts[4])
                        if not d:
                            raise ValueError("date missing")
                        if e2 not in names_set:
                            raise ValueError("unknown employee")
                        raw = compute_raw_hours(s, en, b)
                        if raw is None:
                            raise ValueError("bad time")
                    except ValueError as ex:
                        bad.append(f"{line}  →  {ex}")
                        continue
                    good.append({"employee": e2, "date": d, "start": s, "end": en, "break_hours": b,
                                 "raw_hours": raw, "rounded_hours": round15(raw),
                                 "notes": parts[5] if len(parts) > 5 else ""})
                if good:
                    added, replaced = add_attendance(pd.DataFrame(good, columns=ATT_COLS))
                    st.success(f"Added {added} row(s) ({replaced} replaced).")
                for b in bad:
                    st.error(f"Skipped: {b}")
        with c2:
            st.markdown("**Single entry**")
            with st.form("att_form"):
                e2 = st.selectbox("Employee", sorted(names_set))
                d = st.date_input("Date", value=date.today())
                s = st.text_input("Start", value="09:00")
                en = st.text_input("End", value="18:00")
                b = st.number_input("Break (h)", min_value=0.0, step=0.5)
                n = st.text_input("Notes")
                if st.form_submit_button("Add record", type="primary"):
                    raw = compute_raw_hours(s, en, b)
                    if raw is None:
                        st.error("Could not parse times. Use HH:MM.")
                    else:
                        add_attendance(pd.DataFrame([{
                            "employee": e2, "date": d.isoformat(), "start": s, "end": en,
                            "break_hours": b, "raw_hours": raw,
                            "rounded_hours": round15(raw), "notes": n}], columns=ATT_COLS))
                        st.success(f"Saved: raw {raw}h → rounded {round15(raw)}h (replaces any existing record that day)")

        st.divider()
        st.markdown("#### Monthly total hours (no daily punches)")
        st.caption("For Lisa / Willy / hourly staff without WeChat CSV. "
                   "Paste one line per person: `Employee | YYYY-MM | total_hours`  "
                   "Creates one synthetic attendance row for that month (replaces previous monthly-total for same person+month).")
        tot_paste = st.text_area("Paste monthly totals", height=100, key="tot_hours_paste",
                                 placeholder="Lisa | 2026-09 | 194\nWilly | 2026-09 | 175\nmaya | 2026-09 | 68.75")
        tc1, tc2 = st.columns([1, 3])
        if tc1.button("Add monthly totals", type="primary"):
            ok, bad = 0, []
            for line in tot_paste.strip().splitlines():
                if not line.strip():
                    continue
                parts = [p.strip() for p in line.split("|")]
                try:
                    if len(parts) < 3:
                        raise ValueError("need Employee | YYYY-MM | hours")
                    e2 = parts[0]
                    ym = parts[1].replace("/", "-")
                    hrs = float(parts[2])
                    if e2 not in names_set:
                        raise ValueError("unknown employee")
                    if not re.match(r"^\d{4}-\d{1,2}$", ym):
                        raise ValueError("month must be YYYY-MM")
                    yy, mm = int(ym.split("-")[0]), int(ym.split("-")[1])
                    if not (1 <= mm <= 12):
                        raise ValueError("bad month")
                    add_monthly_total_hours(e2, yy, mm, hrs)
                    ok += 1
                except ValueError as ex:
                    bad.append(f"{line}  →  {ex}")
            for b in bad:
                st.error(f"Skipped: {b}")
            if ok:
                if bad:
                    detail = " ; ".join(bad[:3]) + (" ..." if len(bad) > 3 else "")
                    flash(f"Saved {ok} monthly total(s), but {len(bad)} line(s) were "
                          f"skipped: {detail}", "warning")
                    # no rerun: the error list above must stay visible on screen
                else:
                    flash(f"Saved {ok} monthly total(s).")
                    st.rerun()

    with t_fix:
        st.caption("Fix imported records (e.g. unpaired-punch days saved as 0h). Saving replaces the record — "
                   "Monthly Calculation picks up the change on the next run.")
        att = load_df("attendance", ATT_COLS)
        if att.empty:
            st.info("No attendance records yet.")
        else:
            f1, f2 = st.columns(2)
            emp_pick = f1.selectbox("Employee", sorted(att["employee"].unique().tolist()), key="uf_emp")
            sub = att[att["employee"] == emp_pick]
            months = sorted({str(d)[:7] for d in sub["date"]}, reverse=True)
            mon_pick = f2.selectbox("Month", ["(all)"] + months, key="uf_mon")
            if mon_pick != "(all)":
                sub = sub[sub["date"].str[:7] == mon_pick]
            sub = sub.sort_values("date")
            flagged = sub["notes"].astype(str).str.contains("unpaired|verify", case=False, na=False)
            ordered = pd.concat([sub[flagged], sub[~flagged]])

            def _uf_pick_changed():
                for k_ in ("uf_start", "uf_end", "uf_break", "uf_notes", "uf_hrs"):
                    st.session_state.pop(k_, None)

            labels = {i: (f"⚠ {r['date']}  {r['start']}–{r['end']}  {safe_float(r['rounded_hours'])}h  "
                          f"{str(r['notes'])[:60]}"
                          if flagged[i] else
                          f"{r['date']}  {r['start']}–{r['end']}  {safe_float(r['rounded_hours'])}h  "
                          f"{str(r['notes'])[:60]}")
                      for i, r in ordered.iterrows()}
            pick = st.selectbox("Record to update", list(labels), format_func=labels.get,
                                key="uf_pick", on_change=_uf_pick_changed)
            r0 = att.loc[pick]
            is_total = "monthly total" in str(r0["notes"]).lower()
            st.caption(f"Current: {r0['date']}  {r0['start']}–{r0['end']}  break {safe_float(r0['break_hours'])}h  "
                       f"raw {safe_float(r0['raw_hours'])}h → rounded {safe_float(r0['rounded_hours'])}h")

            def _utxt(label, key, value):
                if key in st.session_state:
                    return st.text_input(label, key=key)
                return st.text_input(label, value=value, key=key)

            def _unum(label, key, value, **kw):
                if key in st.session_state:
                    return st.number_input(label, key=key, **kw)
                return st.number_input(label, key=key, value=value, **kw)

            if is_total:
                st.info("This is a monthly-total row (no daily punches) — edit the total hours directly.")
                u_hrs = _unum("Total hours (rounded to nearest 15 min)", "uf_hrs",
                              safe_float(r0["rounded_hours"]), min_value=0.0, step=0.5)
                u_notes = _utxt("Notes", "uf_notes", str(r0["notes"]))
                if st.button("💾 Save update", type="primary", key="uf_save"):
                    y_, m_ = int(str(r0["date"])[:4]), int(str(r0["date"])[5:7])
                    add_monthly_total_hours(r0["employee"], y_, m_, u_hrs,
                                            note=u_notes.strip() or "monthly total")
                    flash(f"Updated monthly total for {r0['employee']} {y_}-{m_:02d} → "
                          f"{round15(u_hrs)}h.")
                    st.rerun()
            else:
                c1, c2, c3 = st.columns(3)
                u_start = _utxt("Start (HH:MM)", "uf_start", str(r0["start"]))
                u_end = _utxt("End (HH:MM)", "uf_end", str(r0["end"]))
                u_break = _unum("Break (h)", "uf_break", safe_float(r0["break_hours"]),
                                min_value=0.0, step=0.5)
                u_notes = _utxt("Notes", "uf_notes", str(r0["notes"]))
                b1, b2 = st.columns(2)
                if b1.button("💾 Save update (replaces this record)", type="primary", key="uf_save"):
                    raw = compute_raw_hours(u_start, u_end, u_break)
                    if raw is None or raw <= 0:
                        st.error("Could not compute hours — use HH:MM with end after start.")
                    else:
                        row = pd.DataFrame([{"employee": r0["employee"], "date": r0["date"],
                                             "start": u_start, "end": u_end,
                                             "break_hours": u_break, "raw_hours": raw,
                                             "rounded_hours": round15(raw),
                                             "notes": u_notes.strip() or "updated manually"}], columns=ATT_COLS)
                        add_attendance(row)
                        flash(f"Updated {r0['employee']} {r0['date']} — raw {raw}h → "
                              f"rounded {round15(raw)}h.")
                        st.rerun()
                if b2.button("🗑 Delete this record", key="uf_del"):
                    save_df(att.drop(pick).reset_index(drop=True), "attendance")
                    flash(f"Deleted {r0['employee']} {r0['date']}.", "warning")
                    st.rerun()

    with t_all:
        att = load_df("attendance", ATT_COLS)
        if att.empty:
            st.info("No attendance records yet.")
        elif not hasattr(st, "data_editor"):
            st.warning("This Streamlit version has no data_editor — use the 🔧 Update Records tab "
                       "to edit or delete records instead.")
        else:
            att["_ym"] = att["date"].str[:7]
            f1, f2 = st.columns(2)
            fname = f1.selectbox("Employee", ["(all)"] + sorted(att["employee"].unique().tolist()))
            fmon = f2.selectbox("Month", ["(all)"] + sorted(att["_ym"].unique().tolist(), reverse=True))
            view = att
            if fname != "(all)":
                view = view[view["employee"] == fname]
            if fmon != "(all)":
                view = view[view["_ym"] == fmon]
            view = view.drop(columns="_ym").sort_values(["employee", "date"])
            st.caption(f"{len(view)} record(s) shown · total rounded hours {view['rounded_hours'].sum():.2f}")
            ver = st.session_state.get("att_ver", 0)
            tbl = view.copy()
            tbl.insert(0, "delete", False)
            edited = st.data_editor(
                tbl, key=f"att_edit_{fname}_{fmon}_{ver}", num_rows="fixed", hide_index=True,
                disabled=ATT_COLS,
                column_config={"delete": st.column_config.CheckboxColumn("🗑 delete", default=False)})
            ticked = edited.index[edited["delete"]]
            d1, d2, d3 = st.columns([1, 1, 1])
            if d1.button(f"🗑️ Delete {len(ticked)} ticked record(s)", disabled=len(ticked) == 0):
                save_df(att.drop(columns="_ym").drop(ticked).reset_index(drop=True), "attendance")
                st.session_state["att_ver"] = ver + 1
                flash(f"Deleted {len(ticked)} record(s).")
                st.rerun()
            sure = d2.checkbox(f"I'm sure — delete all {len(view)} shown", key=f"att_sure_{ver}")
            if d3.button("🗑️ Delete ALL shown records", disabled=view.empty):
                if not sure:
                    st.warning("Tick 'I'm sure' first.")
                else:
                    save_df(att.drop(columns="_ym").drop(view.index).reset_index(drop=True), "attendance")
                    st.session_state["att_ver"] = ver + 1
                    flash(f"Deleted {len(view)} record(s).")
                    st.rerun()

# =========================== 3. CHANNEL SALES ===========================
elif pg == "sales":
    st.header("🛒 Channel Sales")
    st.caption("One consolidated sales figure per channel per month. Monthly commission "
               "auto-pulls the T-1 month: payroll for month M uses these figures from "
               "month M-1 (the bonus shows up 1 month later).")
    cs = load_df("channel_sales", SALES_COLS).sort_values(["year", "month"], ascending=False)
    t_in, t_all = st.tabs(["✍️ Enter / Update", "📋 All Months"])
    with t_in:
        c1, c2 = st.columns(2)
        sy_in = int(c1.number_input("Year", 2024, 2040, DEF_Y, key="csy"))
        sm_in = int(c2.selectbox("Month", list(range(1, 13)), index=DEF_M - 1, key="csm"))
        existing = cs[(cs["year"] == sy_in) & (cs["month"] == sm_in)] if not cs.empty else pd.DataFrame()
        d_sev = d_meat = d_pat = 0.0
        if not existing.empty:
            d_sev, d_meat, d_pat = (safe_float(existing.iloc[0]["sevens_sales"]),
                                    safe_float(existing.iloc[0]["meatdevil_sales"]),
                                    safe_float(existing.iloc[0]["patty_sales"]))
            st.caption(f"Existing entry for {calendar.month_name[sm_in]} {sy_in} — saving overwrites it.")
        s1, s2, s3 = st.columns(3)
        v_sev = s1.number_input("SEVENS sales (HKD)", min_value=0.0, step=1000.0, value=d_sev, key="cs_sev")
        v_meat = s2.number_input("MEAT DEVIL sales (HKD)", min_value=0.0, step=1000.0, value=d_meat, key="cs_meat")
        v_pat = s3.number_input("PATTY sales (HKD)", min_value=0.0, step=1000.0, value=d_pat, key="cs_pat")
        py_, pm_ = shift_month(sy_in, sm_in, +1)
        st.info(f"These figures will be used for the payroll of {calendar.month_name[pm_]} {py_} (T+1).")
        if st.button("💾 Save channel sales", type="primary"):
            save_channel_sales(sy_in, sm_in, v_sev, v_meat, v_pat)
            flash(f"Saved {calendar.month_name[sm_in]} {sy_in}: SEVENS {hkd(v_sev)} / "
                  f"MEAT DEVIL {hkd(v_meat)} / PATTY {hkd(v_pat)}")
            st.rerun()
    with t_all:
        if cs.empty:
            st.info("No channel sales recorded yet.")
        else:
            show_df(cs.assign(month=cs["month"].map(lambda m: calendar.month_name[int(m)])))
            st.download_button("⬇ Download channel sales (CSV)",
                               cs.to_csv(index=False).encode("utf-8-sig"),
                               "channel_sales.csv", mime="text/csv")
            st.divider()
            st.markdown("**Delete a month**")
            labels = {f"{int(r.year)}-{int(r.month):02d}": (int(r.year), int(r.month))
                      for r in cs.itertuples()}
            pick = st.multiselect("Month(s) to delete", list(labels))
            sure = st.checkbox("I'm sure", key=f"cs_del_{st.session_state.get('cs_n', 0)}")
            if st.button("🗑️ Delete selected", disabled=not pick):
                if not sure:
                    st.warning("Tick 'I'm sure' first.")
                else:
                    df = load_df("channel_sales", SALES_COLS)
                    for yy, mm_ in [labels[p] for p in pick]:
                        df = df[~((df["year"] == yy) & (df["month"] == mm_))]
                    save_df(df.reset_index(drop=True), "channel_sales")
                    st.session_state["cs_n"] = st.session_state.get("cs_n", 0) + 1
                    flash(f"Deleted {len(pick)} month(s).")
                    st.rerun()

# =========================== 4. MONTHLY CALCULATION ===========================
elif pg == "calc":
    st.header("💰 Monthly Calculation")
    st.caption("Batch: one CSV for the whole team → Grok blocks + summary CSV. Single mode for quick checks.")
    emp = load_df("employees", EMP_COLS)
    if emp.empty:
        st.warning("Add employees first (page 1).")
        st.stop()
    summ_ledger = load_df("monthly_summary", SUMMARY_COLS)

    t_batch, t_single = st.tabs(["👥 Batch — whole team (recommended)", "👤 Single employee"])

    # ---------------- BATCH ----------------
    with t_batch:
        st.markdown("**1 · Get the template** (pre-filled with everyone) → fill OT / shortfall / adjustments → "
                    "**2 · upload** → **3 · review** → **4 · outputs & save**.")
        st.caption("Sales are NOT entered here anymore — commission auto-pulls channel sales (T-1) from the "
                   "🛒 Channel Sales tab. shortfall_hours = hours to recover from outstanding this month "
                   "(× hour value rate). OT beyond expected hours is AUTO-calculated for "
                   "fixed_monthly / hybrid_prestart (excess × OT rate, default = hour value rate) — "
                   "the ot_hours column is EXTRA OT on top. Delete rows for people not paid this month.")
        if "team" not in emp.columns:
            emp = emp.copy()
            emp["team"] = ""
        teams = sorted({str(x).strip() for x in emp["team"] if str(x).strip()})
        _latest = emp.sort_values("entry_start").drop_duplicates("name", keep="last")
        team_map = {str(r["name"]): str(r.get("team", "") or "") for _, r in _latest.iterrows()}
        team_f = st.selectbox("Team filter", ["(all)"] + teams,
                              help="Limits the template to one team and filters the results table.")
        c1, c2 = st.columns(2)
        tmpl = pd.DataFrame(
            [{"name": n, "year": DEF_Y, "month": DEF_M, "ot_hours": 0, "shortfall_hours": 0,
              "other_adjustment": 0, "extra_subsidy_name": "", "extra_subsidy_amount": 0,
              "extra_deduction_name": "", "extra_deduction_amount": 0}
             for n in ([x for x in sorted(emp["name"].unique())
                        if team_f == "(all)" or team_map.get(x, "") == team_f])], columns=INPUT_COLS)
        c1.download_button("⬇ 1. Download input template (CSV)",
                           tmpl.to_csv(index=False).encode("utf-8-sig"),
                           "monthly_input_template.csv", mime="text/csv")
        upcsv = c2.file_uploader("2. Upload filled monthly input CSV", type=["csv"], key="batchcsv")

        if upcsv:
            try:
                inp = read_csv_upload(upcsv)
            except Exception as ex:
                st.error(f"Could not read file: {ex}")
                inp = None
            missing_cols = [c for c in INPUT_COLS if inp is not None and c not in inp.columns]
            if inp is not None and missing_cols:
                # v2.4: templates saved before v2.4 lack only the new extra-adjustment columns -> default them
                legacy = {"extra_subsidy_name", "extra_subsidy_amount",
                          "extra_deduction_name", "extra_deduction_amount"}
                if set(missing_cols) <= legacy:
                    for c in missing_cols:
                        inp[c] = "" if c.endswith("_name") else "0"
                    st.info("Template predates v2.4 — extra subsidy/deduction columns defaulted to blank/0.")
                    missing_cols = []
            if inp is not None and missing_cols:
                st.error(f"Missing columns: {missing_cols}. Use the template headers.")
            elif inp is not None:
                summaries, payloads, errors, seen = [], [], [], set()
                for n, row in inp.iterrows():
                    nm = str(row["name"]).strip()
                    if not nm:
                        continue
                    try:
                        y, m = int(float(row["year"])), int(float(row["month"]))
                        if not (1 <= m <= 12 and 2000 <= y <= 2100):
                            raise ValueError
                    except (ValueError, TypeError):
                        errors.append(f"Row {n + 2} ({nm}): bad year/month — skipped")
                        continue
                    if (nm, y, m) in seen:
                        errors.append(f"Row {n + 2} ({nm} {y}-{m:02d}): duplicate row — skipped")
                        continue
                    seen.add((nm, y, m))
                    ver = get_employee_version(emp, nm, y, m)
                    if ver is None:
                        errors.append(f"Row {n + 2} ({nm}): not in employee master — skipped")
                        continue
                    # pre-v2.4.2 templates carry per-employee sales columns: non-zero values act
                    # as a manual override; otherwise commission auto-pulls channel sales T-1
                    has_sales_cols = {"sales_sevens", "sales_meatdevil", "sales_patty"} <= set(inp.columns)
                    manual_sales = (has_sales_cols and (safe_float(row["sales_sevens"]) > 0
                                    or safe_float(row["sales_meatdevil"]) > 0
                                    or safe_float(row["sales_patty"]) > 0))
                    s, p = compute_monthly(
                        ver, y, m,
                        sales_sevens=(safe_float(row["sales_sevens"]) if manual_sales else None),
                        sales_meat=(safe_float(row["sales_meatdevil"]) if manual_sales else None),
                        sales_patty=(safe_float(row["sales_patty"]) if manual_sales else None),
                        ot_hours=safe_float(row["ot_hours"]),
                        shortfall_hours=safe_float(row["shortfall_hours"]),
                        other_adjust=safe_float(row["other_adjustment"]),
                        extra_subsidy_name=row.get("extra_subsidy_name", ""),
                        extra_subsidy_amount=safe_float(row.get("extra_subsidy_amount")),
                        extra_deduction_name=row.get("extra_deduction_name", ""),
                        extra_deduction_amount=safe_float(row.get("extra_deduction_amount")),
                        outstanding_before=ledger_before(summ_ledger, ver, nm, y, m))
                    summaries.append(s)
                    payloads.append(p)
                for er in errors:
                    st.error(er)
                if summaries and team_f != "(all)":
                    keep = {s["employee"] for s in summaries
                            if team_map.get(s["employee"], "") == team_f}
                    summaries = [s for s in summaries if s["employee"] in keep]
                    payloads = [p for p in payloads if p["employee"] in keep]
                    st.caption(f"Team filter '{team_f}': showing {len(summaries)} of the uploaded rows.")
                if summaries:
                    res_df = pd.DataFrame(summaries)[SUMMARY_COLS[:-1]]
                    st.success(f"✅ Calculated {len(summaries)} employee(s)")
                    zero_att = [s["employee"] for s in summaries if s["actual_hours"] == 0]
                    if zero_att:
                        st.warning("No attendance found for: " + ", ".join(zero_att)
                                   + " — import attendance first if that's unexpected.")
                                            # v3.3.2 error-proof check: expected workdays with no punch at all.
                    # Catches missing punches (forgot to clock / export pulled early)
                    # BEFORE they silently become a carried shortfall.
                    for s, p in zip(summaries, payloads):
                        ver_chk = get_employee_version(emp, s["employee"],
                                                       int(s["year"]), int(s["month"]))
                        if ver_chk is None:
                            continue
                        miss = absent_workdays(ver_chk, int(s["year"]), int(s["month"]))
                        if miss:
                            hrs = sum(h for _, h in miss)
                            days = ", ".join(f"{d} ({h:g}h)" for d, h in miss)
                            st.warning(
                                f"⚠️ {s['employee']}: {len(miss)} expected workday(s) with NO punch — "
                                f"{days}. Total {hrs:g}h. If they actually worked, fix it in "
                                f"Attendance → 🔧 Update Records and re-run; otherwise this "
                                f"becomes a carried shortfall.")
                    if any("NOT RECORDED" in p["sales_source"] for p in payloads):
                        missing_m = sorted({p["sales_month_used"] for p in payloads
                                            if "NOT RECORDED" in p["sales_source"]})
                        st.warning("Channel sales not recorded for: " + ", ".join(missing_m)
                                   + " — commission is 0. Enter them in the 🛒 Channel Sales tab.")
                    tots = res_df[["total_before_mpf", "total_after_mpf"]].sum()
                    m1, m2 = st.columns(2)
                    m1.metric("Team total before MPF", f"HK$ {tots['total_before_mpf']:,.2f}")
                    m2.metric("Team total after MPF", f"HK$ {tots['total_after_mpf']:,.2f}")

                    # --- 1. HUMAN-READABLE SUMMARY (primary review output) ---
                    st.markdown("### 1 · Human-readable summary (review first)")
                    human_txt = format_team_human_summaries(payloads, summaries)
                    st.code(human_txt, language="text")
                    st.download_button("⬇ Download human summary (.txt)",
                                       human_txt.encode("utf-8"),
                                       f"human_summary_{summaries[0]['year']}-{int(summaries[0]['month']):02d}.txt",
                                       mime="text/plain", key="dl_human_batch")

                    # numbers table
                    with st.expander("Numbers table (flat)", expanded=False):
                        try:
                            show_df(res_df, column_config={
                                c: st.column_config.NumberColumn(format="%.2f") for c in MONEY_COLS + HOUR_COLS})
                        except Exception:
                            show_df(res_df)

                    if st.button("💾 Save to Monthly Summary & update outstanding balances", type="primary"):
                        save_months(summaries)
                        st.success("Saved. See 🔍 Audit View / 📒 Monthly Summary. "
                                   "(Re-saving the same month replaces it — safe to repeat.)")

                    st.divider()
                    # year/month of this batch (assume uniform; take first)
                    by, bm = int(summaries[0]["year"]), int(summaries[0]["month"])
                    o1, o2, o3 = st.tabs([
                        "📤 Grok proof pack (attendance + human + JSON)",
                        "📤 JSON blocks only",
                        "📤 Summary CSV (records)"])
                    with o1:
                        st.caption("Paste this whole pack into Grok for proof-reading before generating payslips.")
                        proof = build_grok_proof_pack(payloads, summaries, by, bm)
                        st.download_button("⬇ Download Grok proof pack (.txt)",
                                           proof.encode("utf-8"),
                                           f"grok_proof_{by}-{bm:02d}.txt",
                                           mime="text/plain", key="dl_proof_batch")
                        with st.expander("Preview proof pack"):
                            st.code(proof[:8000] + ("\n… (truncated)" if len(proof) > 8000 else ""),
                                    language="text")
                    with o2:
                        st.caption("Copy each JSON block into the chat to generate that employee's payslip.")
                        for p in payloads:
                            with st.expander(f"📋 {p['employee']} — {p['period']} · "
                                             f"total after MPF HK$ {p['calculation']['total_after_mpf']:,.2f}"):
                                st.code(format_human_summary(p), language="text")
                                st.code(json.dumps(p, indent=2, ensure_ascii=False), language="json")
                    with o3:
                        st.caption("One row per employee-month — keep for your ledger or Excel.")
                        csv_block = pd.DataFrame(summaries)[SUMMARY_COLS].to_csv(index=False).encode("utf-8-sig")
                        st.download_button("⬇ Download summary CSV block", csv_block,
                                           "monthly_summary_block.csv", mime="text/csv", key="dl_csv_batch")

    # ---------------- SINGLE ----------------
    with t_single:
        c1, c2, c3 = st.columns(3)
        ename = c1.selectbox("Employee", sorted(emp["name"].unique().tolist()))
        y = int(c2.number_input("Year", 2024, 2040, DEF_Y))
        m = int(c3.selectbox("Month", list(range(1, 13)), index=DEF_M - 1))
        e = get_employee_version(emp, ename, y, m)
        if e is None:
            st.error(f"No employee version found for {ename}.")
            st.stop()
        st.caption(
            f"Using version effective {str(e.get('entry_start', ''))[:10] or '?'} → "
            f"{str(e.get('entry_end', ''))[:10] or 'current'}"
            + (f" · {e.get('change_reason')}" if e.get("change_reason") else ""))
        if e.get("package_type") == "hybrid_prestart":
            st.info("hybrid_prestart: full basic is paid and the month's shortfall is carried into "
                    "outstanding hours; put any pre-start hourly portion in Other adjustment if needed.")

        st.markdown("**Monthly inputs**")
        sy2, sm2 = shift_month(y, m, -1)
        _sv, _mv, _pv, _sf = get_channel_sales(sy2, sm2)
        st.info(f"Commission auto-pulls channel sales (T-1): {calendar.month_name[sm2]} {sy2} — "
                f"SEVENS {hkd(_sv)} / MEAT DEVIL {hkd(_mv)} / PATTY {hkd(_pv)}"
                + ("" if _sf else "  ·  ⚠️ not recorded yet — commission will be 0"))
        i1, i2, i3 = st.columns(3)
        ot_hours = i1.number_input("Extra OT hours (auto-excess is added on top)",
                                   min_value=0.0, step=0.5,
                                   help="Hours beyond expected are calculated automatically; "
                                        "enter only additional OT here.")
        shortfall_hours = i2.number_input("Shortfall hours to deduct (× rate)", min_value=0.0, step=0.25)
        other_adjust = i3.number_input("Other adjustment (±HKD)", step=50.0)
        j1, j2 = st.columns(2)
        ex_sub_name = j1.text_input("Extra subsidy label (optional)")
        ex_sub_amt = j2.number_input("Extra subsidy (HKD)", min_value=0.0, step=50.0)
        j3, j4 = st.columns(2)
        ex_ded_name = j3.text_input("Extra deduction label (optional)")
        ex_ded_amt = j4.number_input("Extra deduction (HKD)", min_value=0.0, step=50.0)

        try:
            summary, payload = compute_monthly(
                e, y, m,
                ot_hours=ot_hours, shortfall_hours=shortfall_hours, other_adjust=other_adjust,
                extra_subsidy_name=ex_sub_name, extra_subsidy_amount=ex_sub_amt,
                extra_deduction_name=ex_ded_name, extra_deduction_amount=ex_ded_amt,
                outstanding_before=ledger_before(summ_ledger, e, ename, y, m))
        except Exception as ex:
            st.error(f"Calculation failed: {ex}")
            st.stop()
                # v3.3.2 error-proof check: expected workdays with no punch at all.
        _miss = absent_workdays(e, y, m)
        if _miss:
            st.warning("⚠️ Expected workday(s) with no punch: "
                       + ", ".join(f"{d} ({h:g}h)" for d, h in _miss)
                       + " — verify these are real absences, not missing punches. "
                         "If they worked, fix it in Attendance → 🔧 Update Records, "
                         "then re-run this calculation.")

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Expected hours", summary["expected_hours"])
        k2.metric("Actual rounded hours", summary["actual_hours"])
        k3.metric("Month shortfall (h)", summary["shortfall"])
        k4.metric("Outstanding after", summary["outstanding_after"])

        st.markdown("### Human-readable summary (review first)")
        try:
            human_one = format_human_summary(payload, summary)
            st.code(human_one, language="text")
        except Exception as ex:
            st.warning(f"Human summary error: {ex}")

        with st.expander("Numbers table"):
            show_df(payslip_table(summary))

        if st.button("💾 Save this month to summary", type="primary"):
            save_months([summary])
            st.success("Saved. (Re-saving the same month replaces it — safe to repeat.)")

        a = month_attendance(ename, y, m)
        if not a.empty:
            with st.expander("Daily breakdown (attendance)"):
                show_df(a[["date", "start", "end", "break_hours", "raw_hours", "rounded_hours", "notes"]])

        st.divider()
        t_h, t_j, t_c = st.tabs(["Grok proof pack", "JSON", "CSV row"])
        with t_h:
            proof_one = build_grok_proof_pack([payload], [summary], y, m)
            st.download_button("⬇ Download proof pack (.txt)",
                               proof_one.encode("utf-8"),
                               f"grok_proof_{ename}_{y}-{m:02d}.txt",
                               mime="text/plain", key="dl_proof_single")
            st.code(proof_one[:6000] + ("\n… (truncated)" if len(proof_one) > 6000 else ""),
                    language="text")
        with t_j:
            st.code(json.dumps(payload, indent=2, ensure_ascii=False), language="json")
        with t_c:
            st.code(pd.DataFrame([summary])[SUMMARY_COLS].to_csv(index=False), language="text")

# =========================== 4. CONTINUOUS CONTRACT ===========================
elif pg == "cc":
    st.header("📈 Continuous-Contract Helper")
    st.caption("Weekly hours vs the 17h threshold and rolling 4-week totals vs 68h — "
               "evidence aid only, confirm status under the EO.")
    emp = load_df("employees", EMP_COLS)
    if emp.empty:
        st.warning("Add employees first.")
        st.stop()
    ename = st.selectbox("Employee", sorted(emp["name"].unique().tolist()))
    att = load_df("attendance", ATT_COLS)
    att = att[att["employee"] == ename].copy()
    att["date"] = pd.to_datetime(att["date"], errors="coerce").dt.date
    att = att.dropna(subset=["date"]).sort_values("date")
    if att.empty:
        st.info("No attendance records for this employee.")
        st.stop()
    start_mon = att["date"].min() - timedelta(days=att["date"].min().weekday())
    end_mon = att["date"].max() + timedelta(days=(7 - att["date"].max().weekday()) % 7 or 7)
    weeks, cur = [], start_mon
    while cur <= end_mon:
        nxt = cur + timedelta(days=7)
        wk = att[(att["date"] >= cur) & (att["date"] < nxt)]["rounded_hours"].sum()
        weeks.append({"week_start": str(cur), "hours": round(wk, 2)})
        cur = nxt
    wdf = pd.DataFrame(weeks)
    wdf[">=17h"] = wdf["hours"] >= 17
    wdf["4 consecutive wks >=17h"] = wdf[">=17h"].astype(int).rolling(4, min_periods=4).sum() == 4
    wdf["rolling_4wk"] = wdf["hours"].rolling(4, min_periods=4).sum().round(2)
    wdf["4wk>=68h"] = wdf["rolling_4wk"] >= 68

    k1, k2, k3 = st.columns(3)
    k1.metric("Weeks ≥ 17h", int(wdf[">=17h"].sum()))
    k2.metric("Rolling 4-wk windows ≥ 68h", int(wdf["4wk>=68h"].sum()))
    k3.metric("First record", str(att["date"].min()))
    if wdf["4 consecutive wks >=17h"].any() or wdf["4wk>=68h"].any():
        st.success("Evidence suggests continuous-contract conditions may be met — review under the EO.")
    else:
        st.info("Conditions not yet evidenced by attendance data.")

    st.bar_chart(wdf.set_index("week_start")[["hours"]])
    st.caption("Bars = rounded hours per week (Mon–Sun). Tests: 4 consecutive weeks ≥ 17h, "
               "or any rolling 4-week total ≥ 68h.")
    show_df(wdf)

# =========================== 6. AUDIT VIEW ===========================
elif pg == "audit":
    st.header("🔍 Audit View")
    st.caption("Read-only review of saved months. Human-readable blocks + attendance for colleague "
               "proof-reading. No rate changes here — use Monthly Calculation to re-run.")
    summ = load_df("monthly_summary", SUMMARY_COLS)
    emp = load_df("employees", EMP_COLS)
    if summ.empty:
        st.info("Nothing saved yet. Run a calculation and click Save first.")
        st.stop()

    f1, f2, f3 = st.columns(3)
    years = sorted(summ["year"].unique().tolist(), reverse=True)
    yr = f1.selectbox("Year", years, key="aud_y")
    months = sorted(summ[summ["year"] == yr]["month"].unique().tolist())
    mo = f2.selectbox("Month", months, format_func=lambda m: calendar.month_name[int(m)], key="aud_m")
    view = summ[(summ["year"] == yr) & (summ["month"] == mo)].sort_values("employee")
    em_opts = ["(all)"] + sorted(view["employee"].unique().tolist())
    em = f3.selectbox("Employee", em_opts, key="aud_e")
    if em != "(all)":
        view = view[view["employee"] == em]

    if view.empty:
        st.warning("No rows for this filter.")
        st.stop()

    tot = view[["total_before_mpf", "total_after_mpf"]].sum()
    k1, k2, k3 = st.columns(3)
    k1.metric("Employees", len(view))
    k2.metric("Total before MPF", f"HK$ {tot['total_before_mpf']:,.2f}")
    k3.metric("Total after MPF", f"HK$ {tot['total_after_mpf']:,.2f}")

    # Rebuild lightweight payloads for human summary from ledger rows
    audit_payloads = []
    for _, r in view.iterrows():
        nm = r["employee"]
        ver = get_employee_version(emp, nm, int(yr), int(mo)) or {}
        audit_payloads.append({
            "employee": nm,
            "period": f"{calendar.month_name[int(mo)]} {int(yr)}",
            "year": int(yr), "month": int(mo),
            "package_type": r.get("package_type") or ver.get("package_type", ""),
            "full_name": str(ver.get("full_name", "")).strip() or nm,
            "job_title": str(ver.get("job_title", "")).strip(),
            "join_date": str(ver.get("join_date", ""))[:10],
            "email": str(ver.get("email", "")).strip(),
            "basic_monthly": safe_float(ver.get("basic_monthly")),
            "hourly_rate": safe_float(ver.get("hourly_rate")),
            "ot_rate": safe_float(ver.get("ot_rate")) or safe_float(ver.get("hourly_rate")),
            "ot_hours": (safe_float(r["ot_pay"]) / max(safe_float(ver.get("ot_rate") or ver.get("hourly_rate")), 1)
                         if safe_float(r["ot_pay"]) else 0.0),
            "expected_hours": safe_float(r["expected_hours"]),
            "actual_rounded_hours": safe_float(r["actual_hours"]),
            "shortfall_hours": safe_float(r["shortfall"]),
            "mpf": {"employee_pct": safe_float(ver.get("mpf_employee_pct"), 5)},
            "calculation": {
                "basic_pay": safe_float(r["basic_pay"]),
                "hourly_pay": safe_float(r["hourly_pay"]),
                "ot_pay": safe_float(r["ot_pay"]),
                "comm_sevens": safe_float(r["comm_sevens"]),
                "comm_meatdevil": safe_float(r["comm_meatdevil"]),
                "comm_patty": safe_float(r["comm_patty"]),
                "comm_total": safe_float(r["comm_total"]),
                "travel_subsidy": safe_float(r["travel"]),
                "shortfall_deduction": safe_float(r["shortfall_deduction"]),
                "other_adjustment": safe_float(r["other_adjustment"]),
                "subsidy_name": r.get("subsidy_name", ""),
                "subsidy_amount": safe_float(r.get("subsidy_amount")),
                "extra_subsidy_name": r.get("extra_subsidy_name", ""),
                "extra_subsidy_amount": safe_float(r.get("extra_subsidy_amount")),
                "deduction_name": r.get("deduction_name", ""),
                "deduction_amount": safe_float(r.get("deduction_amount")),
                "extra_deduction_name": r.get("extra_deduction_name", ""),
                "extra_deduction_amount": safe_float(r.get("extra_deduction_amount")),
                "total_before_mpf": safe_float(r["total_before_mpf"]),
                "mpf_employee": safe_float(r["mpf_employee"]),
                "total_after_mpf": safe_float(r["total_after_mpf"]),
            },
        })

    st.markdown("### Human-readable summary")
    human_aud = format_team_human_summaries(audit_payloads, view.to_dict("records"))
    st.code(human_aud, language="text")
    st.download_button("⬇ Download human summary",
                       human_aud.encode("utf-8"),
                       f"audit_human_{yr}-{int(mo):02d}.txt", mime="text/plain", key="aud_human")

    with st.expander("Flat ledger table"):
        show_df(view)
    st.markdown("### Grok proof pack (attendance + human + ledger)")
    proof_aud = build_grok_proof_pack(audit_payloads, view.to_dict("records"), int(yr), int(mo))
    st.download_button("⬇ Download full proof pack",
                       proof_aud.encode("utf-8"),
                       f"audit_proof_{yr}-{int(mo):02d}.txt", mime="text/plain", key="aud_proof")
    with st.expander("Preview proof pack (first part)"):
        st.code(proof_aud[:6000] + ("\n… (truncated)" if len(proof_aud) > 6000 else ""), language="text")

    st.markdown("### Batch PDF payslips")
    if not HAS_REPORTLAB:
        st.warning("reportlab not installed — `pip install reportlab` to enable PDF.")
    else:
        company = st.text_input("Company name on PDF", value="SEVENS", key="aud_co")
        try:
            zip_bytes = generate_payslip_zip(audit_payloads, view.to_dict("records"), company_name=company)
            st.download_button(
                f"⬇ Download {len(audit_payloads)} payslip PDF(s) as ZIP",
                zip_bytes,
                f"payslips_{yr}-{int(mo):02d}.zip",
                mime="application/zip",
                key="aud_pdf_zip",
                type="primary",
            )
            if len(audit_payloads) == 1:
                one = generate_payslip_pdf(audit_payloads[0], view.to_dict("records")[0], company_name=company)
                st.download_button("⬇ Single PDF", one,
                                   f"Payslip_{audit_payloads[0]['employee']}_{yr}-{int(mo):02d}.pdf",
                                   mime="application/pdf", key="aud_pdf_one")
        except Exception as ex:
            st.error(f"PDF error: {ex}")

# =========================== 7. EXPORT / PAYSLIP ===========================
elif pg == "exp":
    st.header("📤 Export / Payslip")
    st.caption("From saved ledger: human summary, proof pack, and batch PDF payslips. "
               "Or re-calculate one person live.")
    emp = load_df("employees", EMP_COLS)
    if emp.empty:
        st.warning("Add employees first.")
        st.stop()
    summ_ledger = load_df("monthly_summary", SUMMARY_COLS)

    st.markdown("### 🧾 Payslip custom lines & payments (per employee-month)")
    st.caption("Custom earning/deduction lines and the note override print on that month's payslip "
               "(the payslip net adjusts; the ledger is untouched). Payments print in the payslip's "
               "Payment Record box with total paid / outstanding.")
    pc1, pc2, pc3 = st.columns(3)
    ex_emp = pc1.selectbox("Employee", sorted(emp["name"].unique().tolist()), key="px_emp")
    ex_y = int(pc2.number_input("Year", 2024, 2040, DEF_Y, key="px_y"))
    ex_m = int(pc3.selectbox("Month", list(range(1, 13)), index=DEF_M - 1, key="px_m"))
    lines = load_payslip_lines(ex_emp, ex_y, ex_m)
    pays = load_payments(ex_emp, ex_y, ex_m)
    lc1, lc2 = st.columns(2)
    with lc1:
        st.markdown("**Custom payslip lines**")
        if lines.empty:
            st.caption("None yet for this month.")
        else:
            for idx, r in lines.iterrows():
                c_a, c_b = st.columns([4, 1])
                tag = "📝 note" if r["line_type"] == "note" else (
                    "➖ deduction" if r["line_type"] == "deduction" else "➕ earning")
                amt = "" if r["line_type"] == "note" else f" — {hkd(r['amount'])}"
                c_a.caption(f"{tag}: {r['label']}{amt}")
                if c_b.button("🗑", key=f"px_del_line_{idx}"):
                    save_df(load_payslip_lines().drop(idx).reset_index(drop=True), "payslip_lines")
                    st.rerun()
        with st.form("px_add_line"):
            lt1, lt2, lt3 = st.columns([1, 2, 1])
            ln_type = lt1.selectbox("Type", ["earning", "deduction"], key="px_lt")
            ln_label = lt2.text_input("Label", key="px_ll",
                                      placeholder="e.g. June–Aug MPF adjustment")
            ln_amt = lt3.number_input("HKD", min_value=0.0, step=50.0, key="px_la")
            if st.form_submit_button("Add line"):
                if not ln_label.strip():
                    st.error("Label is required.")
                else:
                    save_payslip_line(ex_emp, ex_y, ex_m, ln_type, ln_label.strip(), ln_amt)
                    st.rerun()
        note_rows = lines[lines["line_type"] == "note"]
        note_cur = str(note_rows["label"].iloc[0]) if not note_rows.empty else ""
        st.markdown("**Note override** (blank = auto-generated note)")
        if "px_note_txt" in st.session_state:
            note_txt = st.text_area("note_override", label_visibility="collapsed", key="px_note_txt")
        else:
            note_txt = st.text_area("note_override", label_visibility="collapsed",
                                    value=note_cur, key="px_note_txt")
        nb1, nb2 = st.columns(2)
        if nb1.button("Save note"):
            if note_txt.strip():
                save_payslip_line(ex_emp, ex_y, ex_m, "note", note_txt.strip(), 0)
            else:
                all_lines = load_payslip_lines()
                drop = all_lines[(all_lines["employee"] == ex_emp) & (all_lines["year"] == ex_y)
                                 & (all_lines["month"] == ex_m) & (all_lines["line_type"] == "note")]
                save_df(all_lines.drop(drop.index).reset_index(drop=True), "payslip_lines")
            st.rerun()
        if nb2.button("Clear note"):
            all_lines = load_payslip_lines()
            drop = all_lines[(all_lines["employee"] == ex_emp) & (all_lines["year"] == ex_y)
                             & (all_lines["month"] == ex_m) & (all_lines["line_type"] == "note")]
            save_df(all_lines.drop(drop.index).reset_index(drop=True), "payslip_lines")
            st.session_state.pop("px_note_txt", None)
            st.rerun()
    with lc2:
        st.markdown("**Payment record**")
        if pays.empty:
            st.caption("No payments recorded for this month.")
        else:
            for idx, r in pays.iterrows():
                c_a, c_b = st.columns([4, 1])
                c_a.caption(f"{r['paid_date']} — {hkd(r['amount'])}"
                            + (f" · {r['remark']}" if str(r["remark"]).strip() else ""))
                if c_b.button("🗑", key=f"px_del_pay_{idx}"):
                    save_payments(load_payments().drop(idx).reset_index(drop=True))
                    st.rerun()
        with st.form("px_add_pay"):
            p1, p2, p3 = st.columns([1, 1, 2])
            p_date = p1.date_input("Paid date", value=date.today(), key="px_pd")
            p_amt = p2.number_input("Amount (HKD)", min_value=0.0, step=100.0, key="px_pa")
            p_rem = p3.text_input("Remark", key="px_pr")
            if st.form_submit_button("Add payment"):
                if p_amt <= 0:
                    st.error("Amount must be > 0.")
                else:
                    df_p = load_payments()
                    row = pd.DataFrame([{"employee": ex_emp, "year": ex_y, "month": ex_m,
                                         "paid_date": p_date.isoformat(), "amount": p_amt,
                                         "remark": p_rem.strip()}], columns=PAYS_COLS)
                    save_payments(concat_rows(df_p, row))
                    st.rerun()
    st.divider()

    mode = st.radio("Mode", ["From saved ledger (recommended for audit)", "Re-calculate now"],
                    horizontal=True, key="exp_mode")

    if mode.startswith("From saved"):
        if summ_ledger.empty:
            st.info("No saved months yet.")
            st.stop()
        c1, c2, c3 = st.columns(3)
        years = sorted(summ_ledger["year"].unique().tolist(), reverse=True)
        y = int(c1.selectbox("Year", years, key="exp_ly"))
        months = sorted(summ_ledger[summ_ledger["year"] == y]["month"].unique().tolist())
        m = int(c2.selectbox("Month", months, format_func=lambda x: calendar.month_name[int(x)], key="exp_lm"))
        names = sorted(summ_ledger[(summ_ledger["year"] == y) & (summ_ledger["month"] == m)]["employee"].tolist())
        scope = c3.selectbox("Scope", ["(whole month)"] + names, key="exp_ls")
        rows = summ_ledger[(summ_ledger["year"] == y) & (summ_ledger["month"] == m)]
        if scope != "(whole month)":
            rows = rows[rows["employee"] == scope]
        if rows.empty:
            st.warning("No rows.")
            st.stop()

        payloads_exp = []
        for _, r in rows.iterrows():
            nm = r["employee"]
            ver = get_employee_version(emp, nm, y, m) or {}
            payloads_exp.append({
                "employee": nm, "period": f"{calendar.month_name[m]} {y}",
                "year": y, "month": m,
                "package_type": r.get("package_type") or ver.get("package_type", ""),
                "full_name": str(ver.get("full_name", "")).strip() or nm,
                "job_title": str(ver.get("job_title", "")).strip(),
                "join_date": str(ver.get("join_date", ""))[:10],
                "basic_monthly": safe_float(ver.get("basic_monthly")),
                "hourly_rate": safe_float(ver.get("hourly_rate")),
                "ot_rate": safe_float(ver.get("ot_rate")) or safe_float(ver.get("hourly_rate")),
                "ot_hours": (safe_float(r["ot_pay"]) / max(safe_float(ver.get("ot_rate") or ver.get("hourly_rate")), 1)
                             if safe_float(r["ot_pay"]) else 0.0),
                "expected_hours": safe_float(r["expected_hours"]),
                "actual_rounded_hours": safe_float(r["actual_hours"]),
                "shortfall_hours": safe_float(r["shortfall"]),
                "mpf": {"employee_pct": safe_float(ver.get("mpf_employee_pct"), 5)},
                "calculation": {
                    "basic_pay": safe_float(r["basic_pay"]), "hourly_pay": safe_float(r["hourly_pay"]),
                    "ot_pay": safe_float(r["ot_pay"]),
                    "comm_sevens": safe_float(r["comm_sevens"]),
                    "comm_meatdevil": safe_float(r["comm_meatdevil"]),
                    "comm_patty": safe_float(r["comm_patty"]),
                    "comm_total": safe_float(r["comm_total"]),
                    "travel_subsidy": safe_float(r["travel"]),
                    "shortfall_deduction": safe_float(r["shortfall_deduction"]),
                    "other_adjustment": safe_float(r["other_adjustment"]),
                    "subsidy_name": r.get("subsidy_name", ""),
                    "subsidy_amount": safe_float(r.get("subsidy_amount")),
                    "extra_subsidy_name": r.get("extra_subsidy_name", ""),
                    "extra_subsidy_amount": safe_float(r.get("extra_subsidy_amount")),
                    "deduction_name": r.get("deduction_name", ""),
                    "deduction_amount": safe_float(r.get("deduction_amount")),
                    "extra_deduction_name": r.get("extra_deduction_name", ""),
                    "extra_deduction_amount": safe_float(r.get("extra_deduction_amount")),
                    "total_before_mpf": safe_float(r["total_before_mpf"]),
                    "mpf_employee": safe_float(r["mpf_employee"]),
                    "total_after_mpf": safe_float(r["total_after_mpf"]),
                },
            })
        st.markdown("### Human-readable summary")
        human_exp = format_team_human_summaries(payloads_exp, rows.to_dict("records"))
        st.code(human_exp, language="text")
        proof_exp = build_grok_proof_pack(payloads_exp, rows.to_dict("records"), y, m)
        d1, d2 = st.columns(2)
        d1.download_button("⬇ Human summary", human_exp.encode("utf-8"),
                           f"human_{y}-{m:02d}.txt", mime="text/plain", key="exp_h")
        d2.download_button("⬇ Full Grok proof pack", proof_exp.encode("utf-8"),
                           f"grok_proof_{y}-{m:02d}.txt", mime="text/plain", key="exp_p")
        st.markdown("### Batch PDF payslips")
        if not HAS_REPORTLAB:
            st.warning("reportlab not installed — `pip install reportlab`")
        else:
            company = st.text_input("Company name on PDF", value="SEVENS", key="exp_co")
            try:
                zip_bytes = generate_payslip_zip(payloads_exp, rows.to_dict("records"), company_name=company)
                st.download_button(
                    f"⬇ Download {len(payloads_exp)} payslip PDF(s) as ZIP",
                    zip_bytes,
                    f"payslips_{y}-{m:02d}.zip",
                    mime="application/zip",
                    key="exp_pdf_zip",
                    type="primary",
                )
            except Exception as ex:
                st.error(f"PDF error: {ex}")
        with st.expander("JSON payloads"):
            for p in payloads_exp:
                st.code(json.dumps(p, indent=2, ensure_ascii=False), language="json")

    else:
        # live re-calculate one person
        ename = st.selectbox("Employee", sorted(emp["name"].unique().tolist()), key="exp_live_e")
        c1, c2 = st.columns(2)
        y = int(c1.number_input("Year", 2024, 2040, DEF_Y, key="expy"))
        m = int(c2.selectbox("Month", list(range(1, 13)), index=DEF_M - 1, key="expm"))
        e = get_employee_version(emp, ename, y, m)
        if e is None:
            st.error(f"No employee version found for {ename}.")
            st.stop()
        st.caption(f"Using version effective {str(e.get('entry_start', ''))[:10] or '?'} → "
                   f"{str(e.get('entry_end', ''))[:10] or 'current'}")
        st.markdown("**Monthly inputs**")
        xsy, xsm = shift_month(y, m, -1)
        _xsv, _xmv, _xpv, _xsf = get_channel_sales(xsy, xsm)
        st.info(f"Commission auto-pulls channel sales (T-1): {calendar.month_name[xsm]} {xsy} — "
                f"SEVENS {hkd(_xsv)} / MEAT DEVIL {hkd(_xmv)} / PATTY {hkd(_xpv)}"
                + ("" if _xsf else "  ·  ⚠️ not recorded yet — commission will be 0"))
        xi1, xi2, xi3 = st.columns(3)
        x_ot = xi1.number_input("Extra OT hours (auto-excess is added on top)",
                                min_value=0.0, step=0.5, key="xot",
                                help="Hours beyond expected are calculated automatically; "
                                     "enter only additional OT here.")
        x_sh = xi2.number_input("Shortfall hours to deduct", min_value=0.0, step=0.25, key="xsh")
        x_adj = xi3.number_input("Other adjustment (HKD)", step=50.0, key="xadj")
        xj1, xj2 = st.columns(2)
        x_sub_name = xj1.text_input("Extra subsidy label (optional)", key="xsublbl")
        x_sub_amt = xj2.number_input("Extra subsidy (HKD)", min_value=0.0, step=50.0, key="xsub")
        xj3, xj4 = st.columns(2)
        x_ded_name = xj3.text_input("Extra deduction label (optional)", key="xdedlbl")
        x_ded_amt = xj4.number_input("Extra deduction (HKD)", min_value=0.0, step=50.0, key="xded")
        summary, payload = compute_monthly(
            e, y, m,
            ot_hours=x_ot, shortfall_hours=x_sh, other_adjust=x_adj,
            extra_subsidy_name=x_sub_name, extra_subsidy_amount=x_sub_amt,
            extra_deduction_name=x_ded_name, extra_deduction_amount=x_ded_amt,
            outstanding_before=ledger_before(summ_ledger, e, ename, y, m))
        st.markdown("### Human-readable summary")
        st.code(format_human_summary(payload, summary), language="text")
        tj, tc, tp = st.tabs(["Proof pack", "JSON", "CSV row"])
        with tj:
            proof = build_grok_proof_pack([payload], [summary], y, m)
            st.download_button("⬇ Proof pack", proof.encode("utf-8"),
                               f"grok_proof_{ename}_{y}-{m:02d}.txt", mime="text/plain", key="exp_live_p")
            st.code(proof[:5000] + ("\n…" if len(proof) > 5000 else ""), language="text")
        with tc:
            js = json.dumps(payload, indent=2, ensure_ascii=False)
            st.code(js, language="json")
            st.download_button("⬇ JSON", js.encode("utf-8"),
                               f"payslip_{ename}_{y}-{m:02d}.json", mime="application/json", key="exp_live_j")
        with tp:
            row_csv = pd.DataFrame([summary])[SUMMARY_COLS].to_csv(index=False)
            st.code(row_csv, language="text")
            st.download_button("⬇ CSV row", row_csv.encode("utf-8-sig"),
                               f"summary_{ename}_{y}-{m:02d}.csv", mime="text/csv", key="exp_live_c")

# =========================== 6. MONTHLY SUMMARY ===========================
elif pg == "sum":
    st.header("📒 Monthly Summary — running ledger")
    st.caption("One row per employee per month. Re-saving a month replaces its row — no duplicates.")
    summ = load_df("monthly_summary", SUMMARY_COLS)
    if summ.empty:
        st.info("Nothing saved yet — run a calculation on page 3 and click Save.")
    else:
        summ = summ.sort_values(["year", "month", "employee"])
        f1, f2, f3 = st.columns(3)
        yr = f1.selectbox("Year", ["(all)"] + sorted(summ["year"].unique().tolist()))
        mo = f2.selectbox("Month", ["(all)"] + sorted(summ["month"].unique().tolist()))
        em = f3.selectbox("Employee", ["(all)"] + sorted(summ["employee"].unique().tolist()))
        view = summ.copy()
        if yr != "(all)":
            view = view[view["year"] == int(yr)]
        if mo != "(all)":
            view = view[view["month"] == int(mo)]
        if em != "(all)":
            view = view[view["employee"] == em]
        tot = view[["total_before_mpf", "total_after_mpf"]].sum()
        k1, k2, k3 = st.columns(3)
        k1.metric("Rows (filtered)", len(view))
        k2.metric("Total before MPF", f"HK$ {tot['total_before_mpf']:,.2f}")
        k3.metric("Total after MPF", f"HK$ {tot['total_after_mpf']:,.2f}")
        show_df(view)
        st.download_button("⬇ Download full summary (CSV)", summ.to_csv(index=False).encode("utf-8-sig"),
                           "monthly_summary_all.csv", mime="text/csv")

        st.divider()
        st.markdown("**💵 Payment method summary (net pay by how staff are paid)**")
        emp_pm = load_df("employees", EMP_COLS)
        _latest_pm = emp_pm.sort_values("entry_start").drop_duplicates("name", keep="last")
        pm_map = {str(r["name"]): (str(r.get("payment_method", "")).strip() or "Unspecified")
                  for _, r in _latest_pm.iterrows()}
        pay_view = view.copy()
        pay_view["payment_method"] = pay_view["employee"].map(pm_map).fillna("Unspecified")
        pay_view["payment_method"] = pay_view["payment_method"].replace("", "Unspecified")
        grp = (pay_view.groupby("payment_method")["total_after_mpf"]
               .agg(["count", "sum"]).round(2).reset_index())
        grp.columns = ["Payment method", "Employees", "Total net (HKD)"]
        show_df(grp)
        for _, gr in grp.iterrows():
            names = sorted(pay_view.loc[pay_view["payment_method"] == gr["Payment method"],
                                        "employee"].tolist())
            st.caption(f"{gr['Payment method']}: {', '.join(names)}")
        st.markdown("**☁️ Google Sheets sync — read online from any device**")
        if not HAS_GSHEET:
            st.warning("gspread not installed — on the laptop run:  pip install gspread google-auth")
        else:
            st.caption("One-time setup: (1) Google Cloud console → create a service account, enable the "
                       "Google Sheets API, download its JSON key. (2) Create your Google Sheet → Share → add "
                       "the service account's client_email as **Editor**. (3) Paste the sheet URL and the "
                       "JSON below once — both are stored only on this machine.")
            gcfg = load_gsheets_config()
            if "gs_url" in st.session_state:
                g_url = st.text_input("Google Sheet URL or ID", key="gs_url")
            else:
                g_url = st.text_input("Google Sheet URL or ID", value=gcfg["spreadsheet_url"], key="gs_url")
            g_sa = st.text_area("Service-account JSON (paste once)",
                                height=110, key="gs_sa",
                                placeholder='{"type": "service_account", "project_id": ...}')
            sb1, sb2, sb3 = st.columns(3)
            if sb1.button("Save Google Sheets settings"):
                save_gsheets_config(g_url)
                if g_sa.strip():
                    with open(os.path.join(DATA_DIR, "service_account.json"), "w") as f:
                        f.write(g_sa.strip())
                flash("Google Sheets settings saved.")
                st.rerun()
            emp_for_human = load_df("employees", EMP_COLS)
            human_txt = ""
            if not view.empty:
                lp = _ledger_payloads(view, emp_for_human)
                human_txt = format_team_human_summaries(lp, view.to_dict("records"))
            if sb2.button("☁️ Sync summary table", disabled=view.empty):
                try:
                    n = sync_summary_to_gsheet(summ.sort_values(["year", "month", "employee"]))
                    flash(f"Synced {n} ledger row(s) to the 'Monthly Summary' tab.")
                except Exception as ex:
                    st.error(f"Sync failed: {ex}")
            if sb3.button("☁️ Sync human block", disabled=not human_txt):
                try:
                    n = sync_human_to_gsheet(human_txt)
                    flash(f"Synced the human-readable block ({n} chars) to the 'Human Summary' tab.")
                except Exception as ex:
                    st.error(f"Sync failed: {ex}")

        st.divider()
        st.markdown("**🗂 Export HTML report — read on your phone, no accounts needed**")
        st.caption("Writes one styled file payroll_YYYY-MM.html (summary table + the human-readable block) "
                   "into a folder the laptop already syncs — Google Drive / OneDrive / iCloud. The sync client "
                   "uploads it automatically; open it in any phone browser, or forward it via WhatsApp / email. "
                   "The download button gives the same file to paste into any online HTML viewer.")
        hcfg = load_html_export_config()
        if "html_folder" in st.session_state:
            folder = st.text_input("Output folder (absolute path)", key="html_folder")
        else:
            folder = st.text_input("Output folder (absolute path)", value=hcfg["folder"], key="html_folder")
        if view.empty:
            st.info("Nothing in the current filter — pick a month above.")
        else:
            _ym_pairs = sorted({(int(r.year), int(r.month)) for r in view.itertuples()})
            _yy, _mm2 = _ym_pairs[0]
            if len(_ym_pairs) > 1:
                st.caption("Filter spans several months — exporting the first one; narrow Year/Month above "
                           "to choose a specific month.")
            _lp = _ledger_payloads(view, load_df("employees", EMP_COLS))
            html_txt = build_html_report(view.to_dict("records"), _lp, _yy, _mm2)
            hb1, hb2, hb3 = st.columns([2, 1, 1])
            if hb1.button("Save folder setting"):
                save_html_export_config(folder)
                flash("HTML export folder saved.")
                st.rerun()
            hb2.download_button("⬇ Download HTML", html_txt.encode("utf-8"),
                                f"payroll_{_yy}-{_mm2:02d}.html", mime="text/html",
                                key="html_dl_btn")
            if hb3.button("🗂 Export to folder", type="primary"):
                if not folder.strip():
                    st.error("Set the output folder first.")
                elif not os.path.isdir(folder.strip()):
                    st.error(f"Folder not found: {folder.strip()}")
                else:
                    try:
                        _path = export_html_report(_yy, _mm2, folder.strip())
                        if _path:
                            flash(f"HTML report written: {_path}")
                            st.rerun()
                    except Exception as ex:
                        st.error(f"Export failed: {ex}")

        st.divider()
        st.markdown("**Set month status (Month_Log style)** — the status column also shows in the table above.")
        row_opts = {f"{r.employee} | {int(r.year)}-{int(r.month):02d}": (r.employee, int(r.year), int(r.month))
                    for r in view.itertuples()}
        if row_opts:
            sc1, sc2, sc3 = st.columns([2, 1, 1])
            pick = sc1.selectbox("Employee-month", list(row_opts), key="sum_status_pick")
            cur_row = view[(view["employee"] == row_opts[pick][0]) & (view["year"] == row_opts[pick][1])
                           & (view["month"] == row_opts[pick][2])]
            cur_status = str(cur_row["status"].iloc[0]) if not cur_row.empty else ""
            new_st = sc2.selectbox("Status", ["In progress", "Paid"],
                                   index=1 if cur_status == "Paid" else 0, key="sum_status_val")
            if sc3.button("Save status", key="sum_status_save"):
                summ_all = load_df("monthly_summary", SUMMARY_COLS)
                hit = ((summ_all["employee"] == row_opts[pick][0])
                       & (summ_all["year"] == row_opts[pick][1])
                       & (summ_all["month"] == row_opts[pick][2]))
                summ_all.loc[hit, "status"] = new_st
                save_df(summ_all, "monthly_summary")
                flash(f"{pick} → {new_st}")
                st.rerun()

        st.divider()
        st.markdown("**Delete saved month(s)** — if it was the employee's latest month, "
                    "their outstanding-hours balance is rolled back.")
        labels = {f"{r.employee} | {int(r.year)}-{int(r.month):02d}": (r.employee, int(r.year), int(r.month))
                  for r in view.itertuples()}
        pick = st.multiselect("Rows to delete", list(labels))
        d1, d2 = st.columns([1, 2])
        sure = d1.checkbox("I'm sure", key=f"sum_del_ok_{st.session_state.get('sum_n', 0)}")
        if d2.button("🗑️ Delete selected month(s)", disabled=not pick):
            if not sure:
                st.warning("Tick 'I'm sure' first.")
            else:
                delete_months([labels[p] for p in pick])
                st.session_state["sum_n"] = st.session_state.get("sum_n", 0) + 1
                flash(f"Deleted {len(pick)} ledger row(s).")
                st.rerun()

# =========================== 9. HISTORY ===========================
elif pg == "hist":
    st.header("🕑 History Log")
    st.caption("Every change to master data, CSV imports, and outstanding-balance updates.")
    hist = load_df("employee_history", HISTORY_COLS)
    if hist.empty:
        st.info("No history recorded yet.")
    else:
        f1, f2 = st.columns([1, 3])
        filt = f1.selectbox("Filter by employee", ["(all)"] + sorted(hist["employee"].unique().tolist()))
        view = hist if filt == "(all)" else hist[hist["employee"] == filt]
        f2.metric("Entries (filtered)", len(view))
        show_df(view.sort_values("timestamp", ascending=False))

# =========================== 10. DATA (ADDON) ===========================
elif pg == "pdata":
    st.header("📊 Data — employee-month rows (addon)")
    st.caption("Flat review table in the spirit of the Excel generator's Data sheet: one row per "
               "employee with hours, every payslip line, note, payments and status. Source: saved "
               "ledger + custom lines + payments. Read-only — nothing here changes calculations.")
    emp = load_df("employees", EMP_COLS)
    summ = load_df("monthly_summary", SUMMARY_COLS)
    if summ.empty:
        st.info("Nothing saved yet — run a calculation on page 4 and click Save first.")
        st.stop()
    d1, d2, d3 = st.columns(3)
    yrs = sorted(summ["year"].unique().tolist(), reverse=True)
    dy = int(d1.selectbox("Year", yrs, key="data_y"))
    dms = sorted(summ[summ["year"] == dy]["month"].unique().tolist())
    dm = int(d2.selectbox("Month", dms, format_func=lambda x: calendar.month_name[int(x)], key="data_m"))
    rows = summ[(summ["year"] == dy) & (summ["month"] == dm)]
    dem = d3.selectbox("Employee", ["(all)"] + sorted(rows["employee"].unique().tolist()), key="data_e")
    if dem != "(all)":
        rows = rows[rows["employee"] == dem]
    payloads = _ledger_payloads(rows, emp)
    table = []
    for p in payloads:
        r = rows[rows["employee"] == p["employee"]].iloc[-1].to_dict()
        view = _payslip_view(p, r, load_payslip_lines(p["employee"], dy, dm))
        e_txt = "; ".join(f"{l} {hkd(a)}" for l, a in view["earnings"]) or "—"
        d_txt = "; ".join(f"{l} {hkd(a)}" for l, a in view["deductions"]) or "—"
        gross = round(sum(a for _, a in view["earnings"]), 2)
        dtot = round(sum(a for _, a in view["deductions"]), 2)
        net = round(gross - dtot, 2)
        tp = total_paid(p["employee"], dy, dm)
        act = safe_float(p.get("actual_rounded_hours"))
        exph = safe_float(p.get("expected_hours"))
        extra = "—" if p.get("package_type") == "hourly" else f"{act - exph:+.2f}"
        table.append({
            "employee": p["employee"], "full_name": p.get("full_name", ""),
            "job_title": p.get("job_title", ""), "package": p.get("package_type", ""),
            "actual_h": act, "monthly_h": exph, "extra_absence_h": extra,
            "earnings": e_txt, "deductions": d_txt,
            "gross": gross, "total_deductions": dtot, "net": net,
            "note": view["note_override"] or build_payslip_note(p),
            "total_paid": tp, "outstanding": round(net - tp, 2),
            "status": str(r.get("status", "")).strip() or "In progress",
        })
    ddf = pd.DataFrame(table)
    if ddf.empty:
        st.info("No saved rows for this filter.")
    else:
        k1, k2, k3 = st.columns(3)
        k1.metric("Employees", len(ddf))
        k2.metric("Total net", f"HK$ {ddf['net'].sum():,.2f}")
        k3.metric("Total outstanding", f"HK$ {ddf['outstanding'].sum():,.2f}")
        show_df(ddf)
        st.download_button("⬇ Download data rows (CSV)",
                           ddf.to_csv(index=False).encode("utf-8-sig"),
                           f"payslip_data_{dy}-{dm:02d}.csv", mime="text/csv")

# =========================== 11. PAYSLIP GENERATOR (ADDON) ===========================
else:   # pg == "ppay"
    st.header("🧾 Payslip Generator (addon)")
    st.caption("Preview exactly what the PDF will print, then generate. Source: saved ledger; custom "
               "lines, note override and payments merge in automatically. Standalone audit / "
               "continuous-contract review tool — it does not change any calculation.")
    emp = load_df("employees", EMP_COLS)
    summ = load_df("monthly_summary", SUMMARY_COLS)
    if summ.empty:
        st.info("Nothing saved yet — run a calculation on page 4 and click Save first.")
        st.stop()
    p1c, p2c, p3c = st.columns(3)
    yrs = sorted(summ["year"].unique().tolist(), reverse=True)
    py_ = int(p1c.selectbox("Year", yrs, key="ppay_y"))
    pms = sorted(summ[summ["year"] == py_]["month"].unique().tolist())
    pm_ = int(p2c.selectbox("Month", pms, format_func=lambda x: calendar.month_name[int(x)], key="ppay_m"))
    rows = summ[(summ["year"] == py_) & (summ["month"] == pm_)]
    names = sorted(rows["employee"].unique().tolist())
    who = p3c.selectbox("Employee", ["(whole month)"] + names, key="ppay_e")
    sel_rows = rows if who == "(whole month)" else rows[rows["employee"] == who]
    payloads = _ledger_payloads(sel_rows, emp)

    def render_preview(p):
        r = rows[rows["employee"] == p["employee"]].iloc[-1].to_dict()
        view = _payslip_view(p, r, load_payslip_lines(p["employee"], py_, pm_))
        gross = round(sum(a for _, a in view["earnings"]), 2)
        dtot = round(sum(a for _, a in view["deductions"]), 2)
        net = round(gross - dtot, 2)
        pays = load_payments(p["employee"], py_, pm_)
        tp = round(sum(safe_float(x) for x in pays["amount"]), 2) if not pays.empty else 0.0
        act = safe_float(p.get("actual_rounded_hours"))
        exph = safe_float(p.get("expected_hours"))
        if p.get("package_type") == "hourly":
            mwk, extra = "—", "—"
        else:
            mwk, extra = f"{exph:g}", f"{act - exph:+.2f}"
        lines = [
            f"PAYSLIP — {p['period']}",
            f"Name: {p.get('full_name') or p['employee']}   Job: {p.get('job_title') or '—'}   "
            f"Join: {p.get('join_date') or '—'}",
            f"Actual WK: {act:g} h   Monthly WK: {mwk}   Extra/Absence: {extra}",
            "",
            "EARNINGS",
        ]
        for l, a in view["earnings"]:
            lines.append(f"  {l:<50} {a:>10,.2f}")
        lines.append(f"  {'Gross Salary':<50} {gross:>10,.2f}")
        lines.append("DEDUCTIONS")
        for l, a in view["deductions"]:
            lines.append(f"  {l:<50} {a:>10,.2f}")
        lines.append(f"  {'Total Deductions':<50} {dtot:>10,.2f}")
        lines.append(f"  {'NET SALARY':<50} {net:>10,.2f}")
        note = view["note_override"] or build_payslip_note(p)
        if note:
            lines += ["", f"Note: {note}"]
        lines += ["", "PAYMENT RECORD"]
        if pays.empty:
            lines.append("  — no payments recorded —")
        else:
            for x in pays.itertuples():
                lines.append(f"  {str(x.paid_date)[:12]:<12} {safe_float(x.amount):>10,.2f}  {x.remark}")
        lines.append(f"  Total paid {tp:,.2f}   Outstanding {net - tp:,.2f}")
        return "\n".join(lines)

    if not payloads:
        st.info("No saved rows for this filter.")
        st.stop()
    st.markdown("### Preview")
    if who != "(whole month)":
        st.code(render_preview(payloads[0]), language="text")
    else:
        for p in payloads:
            with st.expander(f"🧾 {p.get('full_name') or p['employee']} — {p['period']}"):
                st.code(render_preview(p), language="text")
    st.markdown("### Generate")
    if not HAS_REPORTLAB:
        st.warning("reportlab not installed — `pip install reportlab` to enable PDF.")
        st.stop()
    company = st.text_input("Company name on PDF", value="SEVENS", key="ppay_co")
    try:
        if who != "(whole month)":
            pdf = generate_payslip_pdf(payloads[0], sel_rows.iloc[-1].to_dict(), company_name=company)
            st.download_button("⬇ Download PDF", pdf,
                               f"Payslip_{who}_{py_}-{pm_:02d}.pdf", mime="application/pdf",
                               type="primary")
        else:
            z = generate_payslip_zip(payloads, sel_rows.to_dict("records"), company_name=company)
            st.download_button(f"⬇ Download {len(payloads)} payslip PDF(s) as ZIP", z,
                               f"payslips_{py_}-{pm_:02d}.zip", mime="application/zip",
                               type="primary")
    except Exception as ex:
        st.error(f"PDF error: {ex}")

    st.markdown("### 📧 Email payslips via Gmail")
    st.caption("Each employee's email comes from their master record (page 1). The sender needs a "
               "Gmail APP PASSWORD (Google Account → Security → 2-Step Verification → App passwords), "
               "not the normal login password. Credentials are stored only on this machine "
               "(payroll_data/gmail_config.json).")
    cfg = load_gmail_config()
    ec1, ec2 = st.columns(2)
    if "gx_sender" in st.session_state:
        g_sender = ec1.text_input("Your Gmail address", key="gx_sender")
    else:
        g_sender = ec1.text_input("Your Gmail address", value=cfg["sender"], key="gx_sender")
    if "gx_pass" in st.session_state:
        g_pass = ec2.text_input("Gmail app password", type="password", key="gx_pass")
    else:
        g_pass = ec2.text_input("Gmail app password", value=cfg["app_password"],
                                type="password", key="gx_pass")

    def _emp_email_of(name_):
        rows_ = emp[emp["name"] == name_]
        return str(rows_.iloc[-1]["email"]).strip() if not rows_.empty else ""

    no_email = [p["employee"] for p in payloads if "@" not in _emp_email_of(p["employee"])]
    if no_email:
        st.warning("No email on the master for: " + ", ".join(no_email)
                   + " — add it on page 1 (their payslips will be skipped).")
    gc1, gc2 = st.columns(2)
    if gc1.button("Save email settings"):
        save_gmail_config(g_sender, g_pass)
        flash("Gmail settings saved on this machine.")
        st.rerun()
    if gc2.button(f"📧 Send {len(payloads)} payslip(s) via Gmail", type="primary",
                  disabled=not (g_sender.strip() and g_pass.strip())):
        with st.spinner("Sending payslips via Gmail…"):
            try:
                sent, failed = send_payslips_via_gmail(
                    payloads, sel_rows.to_dict("records"), company, g_sender.strip(), g_pass.strip())
                if sent:
                    st.success("Sent to: " + "; ".join(f"{n} → {a}" for n, a in sent))
                for n, err in failed:
                    st.error(f"{n}: {err}")
                if not sent and not failed:
                    st.info("Nothing was sent.")
            except Exception as ex:
                st.error(f"Send failed: {ex}")

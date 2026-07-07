import asyncio
import os
import re
import random
import pandas as pd
from datetime import datetime, date
from zoneinfo import ZoneInfo

IST = ZoneInfo("Asia/Kolkata")
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
from supabase import create_client, Client

# ──────────────────────────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────────────────────────
PORTAL_URL   = "https://www.etimeoffice.com/Login/loginCheck"
CORP_ID = os.environ["CORP_ID"]
USERNAME = os.environ["ETIME_USERNAME"]
PASSWORD = os.environ["ETIME_PASSWORD"]

SUPABASE_URL = os.environ["SUPABASE_URL"]
SUPABASE_KEY = os.environ["SUPABASE_SERVICE_ROLE_KEY"]
TEMP_DIR = "./temp_downloads"

RUN_HOUR  = int(os.environ.get("RUN_HOUR", "18"))          # 18 = 6:00 PM IST
TEST_MODE = "true"
# ──────────────────────────────────────────────────────────────

print("=" * 60)
print("  eTimeOffice Scraper — Starting")
print(f"  TEST_MODE = {TEST_MODE}   RUN_HOUR = {RUN_HOUR}:00 IST")
print("=" * 60)

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
print("✅ Supabase client ready.")


# ── Excel reading helper ────────────────────────────────────
def read_excel_auto(file_path: str, **kwargs) -> pd.DataFrame:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xlsx":
        engine = "openpyxl"
    elif ext == ".xls":
        engine = "xlrd"
    else:
        try:
            return pd.read_excel(file_path, engine="openpyxl", **kwargs)
        except Exception:
            engine = "xlrd"
    return pd.read_excel(file_path, engine=engine, **kwargs)


# ── Value helpers ─────────────────────────────────────────────
def to_hours(val) -> float:
    s = str(val).strip() if not pd.isna(val) else ""
    if s in ("", "--:--", "00:00", "nan"):
        return 0.00
    try:
        h, m = s.split(":")[:2]
        return round(int(h) + int(m) / 60, 2)
    except Exception:
        return 0.00


def to_time(val) -> str:
    s = str(val).strip() if not pd.isna(val) else ""
    if s in ("", "--:--", "--", "nan"):
        return "00:00:00"
    if re.match(r"^\d{1,2}:\d{2}$", s):
        return f"{s}:00"
    if re.match(r"^\d{1,2}:\d{2}:\d{2}$", s):
        return s
    return "00:00:00"


def to_time_or_none(val):
    s = str(val).strip() if not pd.isna(val) else ""
    if s in ("", "--:--", "--", "nan"):
        return None
    if re.match(r"^\d{1,2}:\d{2}$", s):
        return f"{s}:00"
    if re.match(r"^\d{1,2}:\d{2}:\d{2}$", s):
        return s
    return None


def to_date(val) -> str | None:
    try:
        m = re.search(r"(\d{2})[/\-](\d{2})[/\-](\d{4})", str(val).strip())
        if m:
            d, mo, y = m.groups()
            return f"{y}-{mo}-{d}"
    except Exception:
        pass
    return None


def subtract_months(base: date, months: int) -> date:
    total = base.month - 1 - months
    year = base.year + total // 12
    month = total % 12 + 1
    return date(year, month, 1)


# ── Multi-punch helpers ─────────────────────────────────────────
def classify_inout_columns(columns):
    result = []
    for c in columns:
        cl = str(c).strip().lower().replace(" ", "")
        if cl in ("intime", "in") or re.match(r"^in\d+$", cl):
            result.append((c, "in"))
        elif cl in ("outtime", "out") or re.match(r"^out\d+$", cl):
            result.append((c, "out"))
    return result


def extract_punches(row, inout_cols):
    punches = []
    pending_in = None
    for col, kind in inout_cols:
        val = to_time_or_none(row.get(col, ""))
        if kind == "in":
            if val:
                pending_in = val
        else:  # out
            if val and pending_in:
                punches.append({"in": pending_in, "out": val})
                pending_in = None
    return punches


# ── Excel parsers ─────────────────────────────────────────────
def process_daily_report(file_path: str):
    print("\n🔍 Parsing Daily Report …")
    try:
        print("  🗑️  Clearing emp_attendance table …")
        supabase.table("emp_attendance").delete().neq("id", 0).execute()
        print("  ✅ emp_attendance cleared.")
        raw = read_excel_auto(file_path, header=None)

        report_date = None
        for i in range(min(3, len(raw))):
            row_text = " ".join(raw.iloc[i].dropna().astype(str))
            m = re.search(r"(\d{2})[/\-](\d{2})[/\-](\d{4})", row_text)
            if m:
                d, mo, y = m.groups()
                report_date = f"{y}-{mo}-{d}"
                break
        print(f"  📅 Date: {report_date}")

        df = read_excel_auto(file_path, skiprows=3, header=0)
        df.columns = [str(c).strip() for c in df.columns]
        print(f"  Columns: {list(df.columns)}")

        inout_cols = classify_inout_columns(df.columns)
        print(f"  IN/OUT columns detected (in sheet order): {inout_cols}")

        records = []
        row_id = 1
        for _, row in df.iterrows():
            emp_raw = str(row.get("Empcode", "")).strip()
            if not emp_raw or emp_raw == "nan":
                continue
            if any(k in emp_raw for k in ("Total", "CADD", "Dept")):
                continue

            empid    = emp_raw.split(".")[0].zfill(4)
            name     = str(row.get("Name", "Unknown")).strip()
            checkin  = to_time(row.get("INTime", ""))
            checkout = to_time(row.get("OUTTime", ""))
            work_ot  = to_hours(row.get("Work+OT", 0))
            punches  = extract_punches(row, inout_cols)

            records.append({
                "id": row_id,
                "empid": empid, "name": name,
                "checkin": checkin, "checkout": checkout,
                "work_ot": work_ot, "date": report_date,
                "punches": punches,
            })
            row_id += 1
            print(f"    {empid}  {name}  in={checkin}  out={checkout}  wot={work_ot}  punches={punches}")

        if records:
            print(f"  ↑ Inserting {len(records)} rows → emp_attendance …")
            supabase.table("emp_attendance").insert(records).execute()
            print("  ✅ emp_attendance done.")
        else:
            print("  ⚠️  No valid rows in Daily file.")

    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  ❌ Daily error: {e}")


def process_monthly_report(file_path: str):
    print("\n🔍 Parsing Monthly Report …")
    try:
        print("  🗑️  Clearing emp_monthly table …")
        supabase.table("emp_monthly").delete().neq("id", 0).execute()
        print("  ✅ emp_monthly cleared.")
        raw = read_excel_auto(file_path, header=None)
        total_rows = len(raw)
        print(f"  Total raw rows: {total_rows}")

        cutoff_date = datetime.now(IST).date().isoformat()
        print(f"  📅 Cutoff date (extraction date, IST): {cutoff_date}")

        emp_block_starts = []
        for i, row in raw.iterrows():
            row_str = " ".join(str(v) for v in row.dropna().values)
            if re.search(r"\bEmpcode\b", row_str, re.IGNORECASE):
                emp_block_starts.append(i)

        print(f"  Employee blocks at rows: {emp_block_starts}")
        if not emp_block_starts:
            print("  ❌ No Empcode rows found.")
            return

        all_records = []
        skipped_future = 0

        for block_idx, start_row in enumerate(emp_block_starts):
            end_row = emp_block_starts[block_idx + 1] if block_idx + 1 < len(emp_block_starts) else total_rows

            emp_row_text = " ".join(str(v) for v in raw.iloc[start_row].dropna().values)
            print(f"\n  RAW Empcode row: '{emp_row_text}'")
            em = re.search(r"Empcode\s*([\d]+)", emp_row_text, re.IGNORECASE)
            nm = re.search(r"Name\s+([A-Za-z][\w\s]*?)(?:\s{2,}|$)", emp_row_text, re.IGNORECASE)
            empid = em.group(1).split(".")[0].zfill(4) if em else "0000"
            name  = re.split(r"\s{2,}", nm.group(1).strip())[0] if nm else "Unknown"
            print(f"  Block {block_idx+1}: EmpID={empid}  Name={name}")

            header_row_idx = start_row + 1
            block_raw = raw.iloc[header_row_idx:end_row].reset_index(drop=True)
            actual_cols = [str(v).strip() for v in block_raw.iloc[0].values]
            print(f"  ACTUAL columns: {actual_cols}")
            block_raw.columns = actual_cols
            block_data = block_raw.iloc[1:].reset_index(drop=True)

            col_date   = next((c for c in actual_cols if "date" in c.lower()), "Date")
            col_in     = next((c for c in actual_cols if re.match(r"^in$", c, re.IGNORECASE)), "IN")
            col_out    = next((c for c in reversed(actual_cols) if re.match(r"^out\d*$", c, re.IGNORECASE)), "Out")
            col_workot = next((c for c in actual_cols if "work" in c.lower() and "ot" in c.lower()), "Work+OT")
            print(f"  Mapped cols → date='{col_date}'  in='{col_in}'  out='{col_out}'  workot='{col_workot}'")

            inout_cols = classify_inout_columns(actual_cols)
            print(f"  IN/OUT columns detected (block order): {inout_cols}")

            rows_added = 0
            for _, row in block_data.iterrows():
                iso_date = to_date(row.get(col_date, ""))
                if not iso_date:
                    continue

                if iso_date > cutoff_date:
                    skipped_future += 1
                    continue

                checkin  = to_time(row.get(col_in, ""))
                checkout = to_time(row.get(col_out, ""))
                work_ot  = to_hours(row.get(col_workot, 0))
                punches  = extract_punches(row, inout_cols)
                all_records.append({
                    "empid": empid, "name": name,
                    "checkin": checkin, "checkout": checkout,
                    "work_ot": work_ot, "date": iso_date,
                    "punches": punches,
                })
                rows_added += 1

            print(f"  → {rows_added} rows collected for {name}")

        print(f"\n  🚫 Skipped {skipped_future} future-dated rows (after {cutoff_date}).")

        for i, rec in enumerate(all_records):
            rec["id"] = i + 1

        if all_records:
            print(f"\n  ↑ Inserting {len(all_records)} rows → emp_monthly …")
            for i in range(0, len(all_records), 100):
                supabase.table("emp_monthly").insert(all_records[i:i+100]).execute()
            print("  ✅ emp_monthly done.")
        else:
            print("  ⚠️  No valid rows in Monthly file.")

    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  ❌ Monthly error: {e}")


def process_last6months_report(file_path: str, clear_table: bool = False):
    print("\n🔍 Parsing Previous-Month Report (history) …")
    try:
        if clear_table:
            print("  🗑️  Clearing emp_last6months table (start of new batch) …")
            supabase.table("emp_last6months").delete().neq("id", 0).execute()
            print("  ✅ emp_last6months cleared.")

        raw = read_excel_auto(file_path, header=None)
        total_rows = len(raw)
        print(f"  Total raw rows: {total_rows}")

        emp_block_starts = []
        for i, row in raw.iterrows():
            row_str = " ".join(str(v) for v in row.dropna().values)
            if re.search(r"\bEmpcode\b", row_str, re.IGNORECASE):
                emp_block_starts.append(i)

        print(f"  Employee blocks at rows: {emp_block_starts}")
        if not emp_block_starts:
            print("  ❌ No Empcode rows found.")
            return

        all_records = []

        for block_idx, start_row in enumerate(emp_block_starts):
            end_row = emp_block_starts[block_idx + 1] if block_idx + 1 < len(emp_block_starts) else total_rows

            emp_row_text = " ".join(str(v) for v in raw.iloc[start_row].dropna().values)
            em = re.search(r"Empcode\s*([\d]+)", emp_row_text, re.IGNORECASE)
            nm = re.search(r"Name\s+([A-Za-z][\w\s]*?)(?:\s{2,}|$)", emp_row_text, re.IGNORECASE)
            empid = em.group(1).split(".")[0].zfill(4) if em else "0000"
            name  = re.split(r"\s{2,}", nm.group(1).strip())[0] if nm else "Unknown"
            print(f"  Block {block_idx+1}: EmpID={empid}  Name={name}")

            header_row_idx = start_row + 1
            block_raw = raw.iloc[header_row_idx:end_row].reset_index(drop=True)
            actual_cols = [str(v).strip() for v in block_raw.iloc[0].values]
            block_raw.columns = actual_cols
            block_data = block_raw.iloc[1:].reset_index(drop=True)

            col_date   = next((c for c in actual_cols if "date" in c.lower()), "Date")
            col_in     = next((c for c in actual_cols if re.match(r"^in$", c, re.IGNORECASE)), "IN")
            col_out    = next((c for c in reversed(actual_cols) if re.match(r"^out\d*$", c, re.IGNORECASE)), "Out")
            col_workot = next((c for c in actual_cols if "work" in c.lower() and "ot" in c.lower()), "Work+OT")
            inout_cols = classify_inout_columns(actual_cols)

            rows_added = 0
            for _, row in block_data.iterrows():
                iso_date = to_date(row.get(col_date, ""))
                if not iso_date:
                    continue
                checkin  = to_time(row.get(col_in, ""))
                checkout = to_time(row.get(col_out, ""))
                work_ot  = to_hours(row.get(col_workot, 0))
                punches  = extract_punches(row, inout_cols)
                all_records.append({
                    "empid": empid, "name": name,
                    "checkin": checkin, "checkout": checkout,
                    "work_ot": work_ot, "date": iso_date,
                    "punches": punches,
                })
                rows_added += 1

            print(f"  → {rows_added} rows collected for {name}")

        if all_records:
            print(f"\n  ↑ Upserting {len(all_records)} rows → emp_last6months (on empid+date) …")
            for i in range(0, len(all_records), 100):
                supabase.table("emp_last6months").upsert(
                    all_records[i:i+100], on_conflict="empid,date"
                ).execute()
            print("  ✅ emp_last6months batch upserted.")
        else:
            print("  ⚠️  No valid rows found in this month's report.")

    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  ❌ Last-months error: {e}")


# ── Playwright helpers ────────────────────────────────────────
async def safe_click(page, selectors: list, label: str, timeout=10_000):
    for sel in selectors:
        try:
            await page.wait_for_selector(sel, timeout=timeout, state="visible")
            await page.click(sel)
            print(f"  ✅ Clicked [{label}]  sel='{sel}'")
            return
        except PlaywrightTimeout:
            print(f"  ⚠️  Miss [{label}]: {sel}")
    raise RuntimeError(f"❌ All selectors failed for [{label}]")


async def select_excel_and_download(page, label: str):
    print(f"\n📥 Selecting Excel & downloading {label} report …")

    excel_radio_selectors = [
        'label:text-is("Excel")',
        'label:text("Excel")',
        'input[type="radio"][value*="Excel"]',
        'input[type="radio"][value*="excel"]',
        'label:has(input[type="radio"]):text("Excel")',
    ]

    excel_selected = False
    for sel in excel_radio_selectors:
        try:
            await page.wait_for_selector(sel, timeout=5_000, state="visible")
            await page.click(sel)
            print(f"  ✅ Excel radio clicked  sel='{sel}'")
            excel_selected = True
            break
        except PlaywrightTimeout:
            print(f"  ⚠️  Excel radio miss: {sel}")

    if not excel_selected:
        print("  ℹ️  Trying positional fallback — clicking 2nd radio button …")
        try:
            radios = await page.query_selector_all('input[type="radio"]')
            print(f"     Found {len(radios)} radio buttons on page")
            clicked = False
            for radio in radios:
                parent_text = await page.evaluate(
                    '(el) => el.closest("label, span, div")?.innerText || ""', radio
                )
                if "excel" in parent_text.lower():
                    await radio.click()
                    print(f"     ✅ Clicked Excel radio via text scan (parent='{parent_text.strip()}')")
                    clicked = True
                    break

            if not clicked:
                for radio in radios:
                    is_checked = await radio.is_checked()
                    radio_value = await radio.get_attribute("value") or ""
                    if not is_checked and radio_value.lower() != "pdf":
                        await radio.click()
                        print(f"     ✅ Clicked unchecked radio (value='{radio_value}')")
                        clicked = True
                        break

            if not clicked:
                print("  ⚠️  Could not identify Excel radio — proceeding anyway.")
        except Exception as e:
            print(f"  ⚠️  Positional fallback error: {e}")

    await asyncio.sleep(0.5)

    os.makedirs(TEMP_DIR, exist_ok=True)
    try:
        async with page.expect_download(timeout=30_000) as dl_info:
            await safe_click(page,
                [
                    'button:text("Download Report")',
                    'button:text-is("Download Report")',
                    'input[type="button"][value*="Download"]',
                    'input[type="submit"][value*="Download"]',
                    'a:text("Download Report")',
                    '.btn-primary:text("Download")',
                    '#btnDownload',
                ],
                "Download Report button"
            )

        dl = await dl_info.value
        path = os.path.join(TEMP_DIR, f"{random.randint(1000,9999)}_{dl.suggested_filename}")
        await dl.save_as(path)
        print(f"  💾 Saved: {path}")
        return path

    except Exception as e:
        import traceback; traceback.print_exc()
        print(f"  ❌ Download failed: {e}")
        return None


async def ensure_report_menu_open(page):
    try:
        await page.wait_for_selector('a:has-text("Daily Report")', timeout=3_000, state="visible")
        print("  ℹ️  Report menu already expanded.")
        return
    except PlaywrightTimeout:
        pass

    print("  ℹ️  Expanding Report menu …")
    expanded = False
    for sel in ['li:has-text("Report") > a', 'a:has-text("Report")', 'span:has-text("Report")']:
        try:
            await page.wait_for_selector(sel, timeout=5_000, state="visible")
            await page.click(sel)
            print(f"  ✅ Report menu toggled  sel='{sel}'")
            expanded = True
            break
        except PlaywrightTimeout:
            pass

    if not expanded:
        raise RuntimeError("❌ Could not find Report menu toggle in sidebar")

    await page.wait_for_selector('a:has-text("Daily Report")', timeout=8_000, state="visible")
    print("  ✅ Report menu is open.")


async def nav_to_report_page(page, link_text: str, label: str):
    await ensure_report_menu_open(page)
    await asyncio.sleep(0.3)

    sel = f'a:has-text("{link_text}")'
    try:
        await page.wait_for_selector(sel, timeout=8_000, state="visible")
        await page.click(sel)
        print(f"  ✅ Navigated to [{label}]")
        await page.wait_for_load_state("networkidle")
    except PlaywrightTimeout:
        raise RuntimeError(f"❌ Could not find link for [{label}] using selector: {sel}")


async def select_month_inout_radio(page):
    print("  Selecting Month IN/OUT Report radio …")
    for sel in [
        'label:has-text("Month IN/OUT")',
        'label:has-text("Monthly IN/OUT")',
        'label:has-text("Month In/Out")',
        'input[type="radio"][value*="IN/OUT"]',
        'input[type="radio"][value*="InOut"]',
        'input[type="radio"][value*="In/Out"]',
        'input[type="radio"][value*="Month IN"]',
    ]:
        try:
            await page.wait_for_selector(sel, timeout=4_000, state="visible")
            await page.click(sel)
            print(f"  ✅ Month IN/OUT radio selected  sel='{sel}'")
            return True
        except PlaywrightTimeout:
            print(f"  ⚠️  Miss: {sel}")

    print("  ℹ️  Trying text-scan fallback for Month IN/OUT …")
    radios = await page.query_selector_all('input[type="radio"]')
    print(f"     Found {len(radios)} radios on page")
    for radio in radios:
        parent_text = await page.evaluate(
            '(el) => el.closest("label, span, div, td, li")?.innerText || ""', radio
        )
        if re.search(r"in.?out", parent_text, re.IGNORECASE):
            await radio.click()
            print(f"     ✅ Clicked IN/OUT radio via text scan: '{parent_text.strip()[:60]}'")
            return True

    print("  ⚠️  Could not find Month IN/OUT radio — downloading whatever is selected.")
    return False


# ── Calendar-driven Punch Date picker ───────────────────────────
# The "Select Punch Date" field is a JS datepicker popup (see screenshot):
# clicking the input opens a month grid with « / » nav arrows and day
# cells. Typing into the field directly is unreliable because the widget
# keeps its own internal JS state and often ignores/overwrites typed text,
# or the input is readonly. So instead we open the popup, click « or »
# repeatedly until the header shows the target month/year, then click
# the "1" day cell for that month (being careful to avoid the greyed-out
# "1" that belongs to the next month, shown with an .old/.new class in
# most bootstrap-datepicker-style widgets).
async def set_punch_date(page, target_date: date):
    date_str = target_date.strftime("%d/%m/%Y")
    target_month_year = target_date.strftime("%B %Y")  # e.g. "June 2026"
    print(f"\n📅 Setting Punch Date to {date_str} (target header: '{target_month_year}') …")

    input_selectors = [
        'input[placeholder*="Punch" i]',
        'input[name*="Punch" i]',
        'input[id*="Punch" i]',
        'input.datepicker',
    ]

    opened = False
    for sel in input_selectors:
        try:
            await page.wait_for_selector(sel, timeout=5_000, state="visible")
            await page.click(sel)
            opened = True
            print(f"  ✅ Clicked Punch Date field to open calendar  sel='{sel}'")
            break
        except PlaywrightTimeout:
            print(f"  ⚠️  Miss punch date sel: {sel}")

    if not opened:
        print("  ❌ Could not locate/open the Punch Date field.")
        return False

    await asyncio.sleep(0.3)

    # Try to find the visible datepicker popup and its header text.
    header_selectors = [
        '.datepicker-days .datepicker-switch',
        '.datepicker .datepicker-switch',
        '.ui-datepicker-title',
        '.datepicker-title',
    ]
    prev_selectors = [
        '.datepicker-days th.prev',
        '.datepicker th.prev',
        '.ui-datepicker-prev',
        '.datepicker .prev',
        'th:has-text("«")',
    ]
    next_selectors = [
        '.datepicker-days th.next',
        '.datepicker th.next',
        '.ui-datepicker-next',
        '.datepicker .next',
        'th:has-text("»")',
    ]

    async def read_header():
        for hsel in header_selectors:
            try:
                el = await page.query_selector(hsel)
                if el:
                    txt = (await el.inner_text()).strip()
                    if txt:
                        return txt
            except Exception:
                continue
        return None

    async def click_first_match(selectors):
        for s in selectors:
            try:
                el = await page.query_selector(s)
                if el and await el.is_visible():
                    await el.click()
                    return True
            except Exception:
                continue
        return False

    header = await read_header()
    if header is None:
        print("  ❌ Could not find calendar popup header — cannot navigate months.")
        return False
    print(f"  ℹ️  Calendar currently showing: '{header}'")

    # Compare month/year regardless of exact header formatting (e.g. "May 2026").
    def matches(hdr: str) -> bool:
        return target_date.strftime("%b") in hdr and str(target_date.year) in hdr or target_month_year in hdr

    # Figure out direction: is target before or after currently displayed month?
    # We just try « first if target is earlier, » if later, based on string month/year parse.
    def parse_header_month_year(hdr: str):
        try:
            return datetime.strptime(hdr.strip(), "%B %Y")
        except Exception:
            for fmt in ("%b %Y",):
                try:
                    return datetime.strptime(hdr.strip(), fmt)
                except Exception:
                    pass
        return None

    max_clicks = 36  # safety cap (3 years)
    clicks = 0
    while not matches(header) and clicks < max_clicks:
        cur = parse_header_month_year(header)
        go_prev = True
        if cur:
            go_prev = date(cur.year, cur.month, 1) > date(target_date.year, target_date.month, 1)
        clicked = await click_first_match(prev_selectors if go_prev else next_selectors)
        if not clicked:
            print("  ❌ Could not find prev/next arrow on calendar popup.")
            return False
        await asyncio.sleep(0.15)
        header = await read_header()
        if header is None:
            print("  ❌ Lost track of calendar header while navigating.")
            return False
        clicks += 1

    if not matches(header):
        print(f"  ❌ Could not navigate calendar to {target_month_year} after {clicks} clicks.")
        return False

    print(f"  ✅ Calendar now showing target month: '{header}'")

    # Click day "1", excluding greyed-out cells from adjacent months
    day_selectors = [
        'td.day:not(.old):not(.new):text-is("1")',
        'td:not(.old):not(.new):text-is("1")',
        '.ui-datepicker-calendar a:text-is("1")',
    ]
    day_clicked = await click_first_match(day_selectors)
    if not day_clicked:
        print("  ❌ Could not click day '1' in the target month.")
        return False

    print(f"  ✅ Selected {date_str} via calendar UI")
    await asyncio.sleep(0.3)

    # Some portals need an explicit "Go"/"Search" click before the grid refreshes.
    for sel in ['button:has-text("Go")', 'button:has-text("Search")',
                'input[value*="Go"]', '#btnGo', '#btnSearch']:
        try:
            await page.click(sel, timeout=2_000)
            print(f"  ✅ Clicked search/go button  sel='{sel}'")
            break
        except Exception:
            pass

    return True


# ── Main ──────────────────────────────────────────────────────
async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False, slow_mo=100)
        context = await browser.new_context(accept_downloads=True)
        page    = await context.new_page()
        page.set_default_timeout(20_000)

        # ── 1. Login ───────────────────────────────────────────
        print("\n[1/5] Logging in …")
        await page.goto(PORTAL_URL, wait_until="domcontentloaded")
        await page.wait_for_load_state("networkidle")

        await page.fill('input[placeholder="CorporateID"]', CORP_ID)
        await page.fill('input[placeholder="User Name"]',   USERNAME)
        await page.fill('input[placeholder="Password"]',    PASSWORD)

        await safe_click(page,
            ['button:text("Login")', 'input[type="submit"]', '#btnLogin', 'button[type="submit"]'],
            "Login"
        )
        await page.wait_for_load_state("networkidle")
        print("  ✅ Logged in.")
        await asyncio.sleep(2)

        # ── 2. Daily Report — ALWAYS runs, every execution ─────
        print("\n[2/5] Daily Report …")
        await nav_to_report_page(page, "Daily Report", "Daily Report")

        try:
            await safe_click(page,
                [
                    'label:text-is("Daily In/Out")',
                    'label:text("Daily In/Out")',
                    'input[type="radio"][value*="In/Out"]',
                    'input[type="radio"][value*="InOut"]',
                ],
                "Daily In/Out radio", timeout=5_000
            )
        except Exception:
            print("  ℹ️  Daily In/Out radio not found — may already be selected.")

        path = await select_excel_and_download(page, "Daily")
        if path:
            process_daily_report(path)
            os.remove(path)
        await asyncio.sleep(2)

        # ── 3. Monthly Report (current month) — ALWAYS runs, every execution ──
        print("\n[3/5] Monthly Report (current month) …")
        await nav_to_report_page(page, "Monthly Report", "Monthly Report")
        await select_month_inout_radio(page)
        await asyncio.sleep(0.5)
        path = await select_excel_and_download(page, "Monthly")
        if path:
            process_monthly_report(path)
            os.remove(path)
        await asyncio.sleep(2)

        # ── 4. Previous N Months (Punch Date = day 1 of each month) ──
        now_ist = datetime.now(IST)
        print(f"\n🕒 Current time (IST): {now_ist.strftime('%Y-%m-%d %H:%M:%S')}")
        if TEST_MODE:
            print(f"  🧪 TEST_MODE=true — bypassing the {RUN_HOUR}:00 IST time check.")
        elif now_ist.hour != RUN_HOUR:
            print(f"  ⏰ Not the scheduled hour (target={RUN_HOUR}:00 IST). "
                  f"Skipping the previous-months history scrape this run.")
            print("     Set TEST_MODE=true in the environment to force it for testing.")
            print("\n[4/5] ✅ Skipped (not RUN_HOUR).")
            print("\n[5/5] ✅ All done.")
            await browser.close()
            return
        else:
            print(f"  ✅ It's {RUN_HOUR}:00 IST — proceeding with the history scrape.")

        NUM_PREV_MONTHS = 2  # previous 2 months
        print(f"\n[4/5] Previous {NUM_PREV_MONTHS} Months Report …")
        today_ist = datetime.now(IST).date()
        for i in range(1, NUM_PREV_MONTHS + 1):
            target_month_first_day = subtract_months(today_ist, i)
            target_label = target_month_first_day.strftime('%Y-%m')
            print(f"\n  ── Month {i}/{NUM_PREV_MONTHS} → {target_month_first_day.strftime('%B %Y')} ──")

            await nav_to_report_page(page, "Monthly Report", "Monthly Report")
            await select_month_inout_radio(page)
            date_ok = await set_punch_date(page, target_month_first_day)
            if not date_ok:
                print(f"  ⚠️  Could not set Punch Date for {target_label} — "
                      f"skipping this month rather than risking wrong data.")
                continue
            await asyncio.sleep(0.5)

            path = await select_excel_and_download(page, f"Month-{target_label}")
            if path:
                # Debug check: confirm the file we actually got covers the
                # month we asked for, not the current month. Compare using
                # matching DD/MM/YYYY-style formats (target_label is
                # YYYY-MM, found_dates are DD/MM/YYYY — so we build a
                # comparable MM/YYYY string instead of substring-matching
                # mismatched formats).
                try:
                    check_raw = read_excel_auto(path, header=None, nrows=5)
                    check_text = " ".join(
                        str(v) for row in check_raw.values for v in row if pd.notna(v)
                    )
                    found_dates = re.findall(r"\d{2}[/\-]\d{2}[/\-]\d{4}", check_text)
                    print(f"  🔎 Sample dates found in downloaded file: {found_dates[:5]}")
                    target_mm_yyyy = target_month_first_day.strftime("%m/%Y")
                    if found_dates and not any(d.endswith(target_mm_yyyy) for d in found_dates):
                        print(f"  ⚠️  WARNING: downloaded file does not appear to contain "
                              f"{target_month_first_day.strftime('%B %Y')} dates — likely a "
                              f"scraping/date-select issue, not an insert issue.")
                except Exception as e:
                    print(f"  ⚠️  Could not pre-check downloaded file contents: {e}")

                process_last6months_report(path, clear_table=(i == 1))
                os.remove(path)
            else:
                print(f"  ⚠️  Skipped {target_month_first_day.strftime('%B %Y')} — download failed.")

            await asyncio.sleep(2)

        # ── Done ───────────────────────────────────────────────
        print("\n[5/5] ✅ All done.")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())

import asyncio
import os
import re
import random
import sys
import traceback
import pandas as pd
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo

IST = ZoneInfo("Asia/Kolkata")
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
from supabase import create_client, Client

# ──────────────────────────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────────────────────────
PORTAL_URL = "https://www.etimeoffice.com/Login/loginCheck"

# ── Fail loudly and clearly if any required env var is missing,
#    instead of a bare KeyError traceback ──
REQUIRED_ENV_VARS = [
    "CORP_ID", "ETIME_USERNAME", "ETIME_PASSWORD",
    "SUPABASE_URL", "SUPABASE_SERVICE_ROLE_KEY",
]
missing = [v for v in REQUIRED_ENV_VARS if not os.environ.get(v)]
if missing:
    print("=" * 60)
    print("  ❌ MISSING ENVIRONMENT VARIABLES")
    print("=" * 60)
    for v in missing:
        print(f"    - {v}")
    print("\n  Set these as GitHub Actions secrets and reference them in")
    print("  the workflow's `env:` block.")
    sys.exit(1)

CORP_ID  = os.environ["CORP_ID"]
USERNAME = os.environ["ETIME_USERNAME"]
PASSWORD = os.environ["ETIME_PASSWORD"]

SUPABASE_URL = os.environ["SUPABASE_URL"]
SUPABASE_KEY = os.environ["SUPABASE_SERVICE_ROLE_KEY"]
TEMP_DIR = "./temp_downloads"

RUN_HOUR  = int(os.environ.get("RUN_HOUR", "18"))
TEST_MODE = os.environ.get("TEST_MODE", "false").lower() == "true"

print("=" * 60)
print("  eTimeOffice Scraper — Starting")
print(f"  TEST_MODE = {TEST_MODE}   RUN_HOUR = {RUN_HOUR}:00 IST")
print("=" * 60)

try:
    import base64, json
    payload_b64 = SUPABASE_KEY.split(".")[1]
    payload_b64 += "=" * (-len(payload_b64) % 4)
    payload = json.loads(base64.urlsafe_b64decode(payload_b64))
    key_role = payload.get("role", "unknown")
    print(f"  🔑 Supabase key role detected: '{key_role}'")
    if key_role != "service_role":
        print("  🚨 WARNING: This is NOT a service_role key. All inserts will")
        print("     fail with 'row-level security policy' errors. Replace")
        print("     SUPABASE_KEY with the service_role secret from")
        print("     Supabase Dashboard → Project Settings → API.")
except Exception as e:
    print(f"  ⚠️  Could not decode Supabase key to check its role: {e}")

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


def subtract_checkin_minutes(value: str, minutes: int = 7) -> str:
    if value == "00:00:00":
        return value
    try:
        parsed = datetime.strptime(value, "%H:%M:%S")
    except (TypeError, ValueError):
        return value
    adjusted = parsed - timedelta(minutes=minutes)
    if adjusted.date() < parsed.date():
        return "00:00:00"
    return adjusted.strftime("%H:%M:%S")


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
        else:
            if val and pending_in:
                punches.append({"in": pending_in, "out": val})
                pending_in = None
    return punches


# ── Excel parsers (unchanged logic) ─────────────────────────────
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
            for record in records:
                record["checkin"] = subtract_checkin_minutes(record["checkin"])
            print(f"  ↑ Inserting {len(records)} rows → emp_attendance …")
            supabase.table("emp_attendance").insert(records).execute()
            print("  ✅ emp_attendance done.")
        else:
            print("  ⚠️  No valid rows in Daily file.")

    except Exception as e:
        traceback.print_exc()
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
            for record in all_records:
                record["checkin"] = subtract_checkin_minutes(record["checkin"])
            print(f"\n  ↑ Inserting {len(all_records)} rows → emp_monthly …")
            for i in range(0, len(all_records), 100):
                supabase.table("emp_monthly").insert(all_records[i:i+100]).execute()
            print("  ✅ emp_monthly done.")
        else:
            print("  ⚠️  No valid rows in Monthly file.")

    except Exception as e:
        traceback.print_exc()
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
            for record in all_records:
                record["checkin"] = subtract_checkin_minutes(record["checkin"])
            print(f"\n  ↑ Upserting {len(all_records)} rows → emp_last6months (on empid+date) …")
            for i in range(0, len(all_records), 100):
                supabase.table("emp_last6months").upsert(
                    all_records[i:i+100], on_conflict="empid,date"
                ).execute()
            print("  ✅ emp_last6months batch upserted.")
        else:
            print("  ⚠️  No valid rows found in this month's report.")

    except Exception as e:
        traceback.print_exc()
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
    # DEBUG: dump a screenshot right at the point of failure so you can
    # see exactly what the page looked like when the selector search failed.
    os.makedirs(TEMP_DIR, exist_ok=True)
    shot = os.path.join(TEMP_DIR, f"FAIL_{label.replace(' ', '_')}.png")
    try:
        await page.screenshot(path=shot, full_page=True)
        print(f"  📸 Failure screenshot saved: {shot}")
    except Exception:
        pass
    raise RuntimeError(f"❌ All selectors failed for [{label}]")


async def dismiss_no_record_modal(page, timeout=3000) -> bool:
    """
    Detect the 'No Record Found' popup (shown when a date/report has no
    attendance data, e.g. Sundays or empty months) and click OK to
    dismiss it. Returns True if the modal appeared, False otherwise.
    """
    try:
        modal = page.locator('text="No Record Found"')
        await modal.wait_for(state="visible", timeout=timeout)
        print("  ℹ️  'No Record Found' modal detected — no data for this selection.")
        for sel in ['button:has-text("OK")', 'button:text-is("OK")', '.btn:has-text("OK")']:
            try:
                await page.click(sel, timeout=2000)
                print("  ✅ Dismissed 'No Record Found' modal.")
                break
            except Exception:
                continue
        return True
    except PlaywrightTimeout:
        return False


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
        # Arm both listeners BEFORE clicking, then race them: the site
        # either triggers a real download OR pops the "No Record Found"
        # modal (e.g. Sundays / months with zero attendance data).
        download_task = asyncio.create_task(page.wait_for_event("download", timeout=20_000))
        modal_task    = asyncio.create_task(dismiss_no_record_modal(page, timeout=20_000))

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

        done, pending = await asyncio.wait(
            {download_task, modal_task}, timeout=20, return_when=asyncio.FIRST_COMPLETED
        )

        # A real download arrived — this takes priority if somehow both fired.
        if download_task in done:
            for t in pending:
                t.cancel()
            try:
                dl = download_task.result()
                path = os.path.join(TEMP_DIR, f"{random.randint(1000,9999)}_{dl.suggested_filename}")
                await dl.save_as(path)
                print(f"  💾 Saved: {path}")
                return path
            except Exception as e:
                print(f"  ⚠️  Download event fired but failed to resolve: {e}")
                return None

        # No real download — check if it was the "No Record Found" modal.
        if modal_task in done:
            for t in pending:
                t.cancel()
            no_data = modal_task.result()
            if no_data:
                print(f"  ⚠️  No data available for {label} — skipping this download, continuing script.")
                return None

        # Neither a download nor the modal showed up within the timeout.
        for t in pending:
            t.cancel()
        print(f"  ❌ Neither a download nor a 'No Record Found' modal appeared for {label}.")
        return None

    except Exception as e:
        traceback.print_exc()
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
            await page.wait_for_load_state("networkidle")
            await asyncio.sleep(0.5)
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
            await page.wait_for_load_state("networkidle")
            await asyncio.sleep(0.5)
            return True

    print("  ⚠️  Could not find Month IN/OUT radio — downloading whatever is selected.")
    return False


# ── Calendar-driven Punch Date picker ───────────────────────────
async def set_punch_date(page, target_date: date):
    date_str = target_date.strftime("%d/%m/%Y")
    target_month_year = target_date.strftime("%B %Y")
    print(f"\n📅 Setting Punch Date to {date_str} (target header: '{target_month_year}') …")

    input_selectors = [
        "#processFromDate",
        'input[id="processFromDate"]',
        'input[name="processFromDate"]',
        ".processFromDate input",
        ".processFromDate .form-control",
        ".processFromDate .input-group-addon",
        ".processFromDate .fa-calendar-alt",
    ]

    opened = False
    for sel in input_selectors:
        try:
            locator = page.locator(sel).first
            await locator.wait_for(state="visible", timeout=5000)
            await locator.click(force=True)
            opened = True
            print(f"  ✅ Clicked Punch Date field to open calendar  sel='{sel}'")
            break
        except Exception as e:
            print(f"  ⚠️  Miss punch date sel: {sel} ({e})")

    if not opened:
        try:
            label_el = await page.query_selector('text="Select Punch Date"')
            if label_el:
                sibling_input = await page.evaluate_handle(
                    '''(el) => {
                        const container = el.closest("div")?.parentElement || el.parentElement;
                        return container ? container.querySelector("input") : null;
                    }''', label_el
                )
                if sibling_input:
                    await sibling_input.as_element().click()
                    opened = True
                    print("  ✅ Clicked Punch Date field via label-proximity fallback")
        except Exception as e:
            print(f"  ⚠️  Label-proximity fallback failed: {e}")

    if not opened:
        print("  ❌ Could not locate/open the Punch Date field. Dumping all inputs for inspection…")
        try:
            inputs = await page.query_selector_all('input')
            for inp in inputs:
                attrs = await page.evaluate(
                    '''(el) => ({
                        id: el.id, name: el.name, placeholder: el.placeholder,
                        class: el.className, type: el.type, value: el.value
                    })''', inp
                )
                print("    input:", attrs)
            os.makedirs(TEMP_DIR, exist_ok=True)
            debug_path = os.path.join(TEMP_DIR, f"punch_date_debug_{target_date.strftime('%Y%m')}.png")
            await page.screenshot(path=debug_path, full_page=True)
            print(f"  📸 Debug screenshot saved: {debug_path}")
        except Exception as e:
            print(f"  ⚠️  Debug dump failed: {e}")
        return False

    await asyncio.sleep(0.3)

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

    def matches(hdr: str) -> bool:
        return (target_date.strftime("%b") in hdr and str(target_date.year) in hdr) or target_month_year in hdr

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

    max_clicks = 36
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
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(accept_downloads=True)
        page    = await context.new_page()
        page.set_default_timeout(20_000)

        try:
            # ── 1. Login ───────────────────────────────────────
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

            # ── 2. Daily Report ──────────────────────────────────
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

            # ── 3. Monthly Report (current month) ────────────────
            print("\n[3/5] Monthly Report (current month) …")
            await nav_to_report_page(page, "Monthly Report", "Monthly Report")
            await select_month_inout_radio(page)
            await asyncio.sleep(0.5)
            path = await select_excel_and_download(page, "Monthly")
            if path:
                process_monthly_report(path)
                os.remove(path)
            await asyncio.sleep(2)

            # ── 4. Previous N Months ──────────────────────────────
            now_ist = datetime.now(IST)
            print(f"\n🕒 Current time (IST): {now_ist.strftime('%Y-%m-%d %H:%M:%S')}")
            if TEST_MODE:
                print(f"  🧪 TEST_MODE=true — bypassing the {RUN_HOUR}:00 IST time check.")
            elif now_ist.hour != RUN_HOUR:
                print(f"  ⏰ Not the scheduled hour (target={RUN_HOUR}:00 IST). Skipping history scrape.")
                print("\n[4/5] ✅ Skipped (not RUN_HOUR).")
                print("\n[5/5] ✅ All done.")
                await browser.close()
                return
            else:
                print(f"  ✅ It's {RUN_HOUR}:00 IST — proceeding with the history scrape.")

            NUM_PREV_MONTHS = 3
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
                    print(f"  ⚠️  Could not set Punch Date for {target_label} — skipping.")
                    continue

                await page.wait_for_load_state("networkidle")
                await page.wait_for_timeout(1000)
                await select_month_inout_radio(page)
                await page.wait_for_timeout(500)

                path = await select_excel_and_download(page, f"Month-{target_label}")
                if path:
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
                                  f"{target_month_first_day.strftime('%B %Y')} dates.")
                    except Exception as e:
                        print(f"  ⚠️  Could not pre-check downloaded file contents: {e}")

                    process_last6months_report(path, clear_table=(i == 1))
                    os.remove(path)
                else:
                    print(f"  ⚠️  Skipped {target_month_first_day.strftime('%B %Y')} — download failed.")

                await asyncio.sleep(2)

            print("\n[5/5] ✅ All done.")

        except Exception:
            # Full traceback + a screenshot of exactly what the browser
            # looked like when it died. Upload TEMP_DIR as a workflow
            # artifact (see workflow YAML) to inspect CRASH_final_state.png
            # after a failed run.
            print("\n" + "=" * 60)
            print("  ❌ SCRIPT CRASHED — FULL TRACEBACK BELOW")
            print("=" * 60)
            traceback.print_exc()
            os.makedirs(TEMP_DIR, exist_ok=True)
            crash_shot = os.path.join(TEMP_DIR, "CRASH_final_state.png")
            try:
                await page.screenshot(path=crash_shot, full_page=True)
                print(f"\n  📸 Crash screenshot saved: {crash_shot}")
            except Exception:
                pass
            await browser.close()
            raise  # re-raise so the GitHub Actions job is correctly marked as failed

        else:
            await browser.close()


if __name__ == "__main__":
    asyncio.run(main())

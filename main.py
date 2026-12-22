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
PORTAL_URL = "https://www.teamoffice.in/login"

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


# ── Playwright helpers (updated for www.teamoffice.in) ────────
BASE_URL = "https://www.teamoffice.in"
DAILY_REPORT_PATH = "/DailyReport/Details"
MONTHLY_REPORT_PATH = "/MonthlyReport/Details"
DAILY_INOUT_RADIO = 'input#daily_inout_radio'
MONTH_INOUT_RADIO = 'input#month_inout_radio'
EXCEL_FORMAT_RADIO = 'input[name="formate"][value="EXCEL"]'
DOWNLOAD_BTN_SELECTOR = 'button.rpt-download'


async def safe_click(page, selectors: list, label: str, timeout=10_000):
    for sel in selectors:
        try:
            await page.wait_for_selector(sel, timeout=timeout, state="visible")
            await page.click(sel)
            print(f"  ✅ Clicked [{label}]  sel='{sel}'")
            return
        except PlaywrightTimeout:
            print(f"  ⚠️  Miss [{label}]: {sel}")
    os.makedirs(TEMP_DIR, exist_ok=True)
    shot = os.path.join(TEMP_DIR, f"FAIL_{label.replace(' ', '_')}.png")
    try:
        await page.screenshot(path=shot, full_page=True)
        print(f"  📸 Failure screenshot saved: {shot}")
    except Exception:
        pass
    raise RuntimeError(f"❌ All selectors failed for [{label}]")


async def dismiss_swal_modal(page, label: str = "alert", timeout: int = 3_000) -> str | None:
    """
    Detect a SweetAlert v1 modal (.swal-modal) or legacy 'No Record Found' popup,
    log its message, click OK, and return the message text. Returns None if no
    modal appeared before timeout.
    """
    try:
        modal = page.locator('.swal-modal').first
        legacy = page.locator('text="No Record Found"').first
        # Wait for either selector using Playwright union locator
        union_loc = page.locator('.swal-modal').or_(page.get_by_text("No Record Found", exact=False)).first
        await union_loc.wait_for(state="visible", timeout=timeout)

        msg = ""
        try:
            if await modal.is_visible():
                title_el = modal.locator('.swal-title').first
                text_el = modal.locator('.swal-text').first
                parts = []
                if await title_el.count() and await title_el.is_visible():
                    parts.append((await title_el.inner_text()).strip())
                if await text_el.count() and await text_el.is_visible():
                    parts.append((await text_el.inner_text()).strip())
                msg = " — ".join(p for p in parts if p)
            elif await legacy.is_visible():
                msg = "No Record Found"
        except Exception:
            msg = "Modal detected"

        if not msg:
            msg = "Modal detected"
        print(f"  ℹ️  [{label}] modal detected: {msg}")

        for sel in [
            '.swal-modal .swal-button--confirm',
            '.swal-button--confirm',
            'button:text-is("OK")',
            'button:has-text("OK")',
            '.btn:has-text("OK")',
        ]:
            try:
                btn = page.locator(sel).first
                if await btn.count() and await btn.is_visible():
                    await btn.click(timeout=2_000)
                    print(f"  ✅ Dismissed [{label}] modal via '{sel}'.")
                    break
            except Exception:
                continue

        # Give SweetAlert fade-out animation a moment to finish
        try:
            await union_loc.wait_for(state="hidden", timeout=3_000)
        except Exception:
            await asyncio.sleep(0.3)
        return msg
    except PlaywrightTimeout:
        return None


async def dismiss_post_login_popups(page):
    """Dismiss optional post-login SweetAlert popups (e.g. 'Change your password')."""
    for attempt in range(2):
        msg = await dismiss_swal_modal(page, label=f"post-login popup #{attempt + 1}", timeout=3_000 if attempt == 0 else 1_000)
        if not msg:
            if attempt == 0:
                print("  ℹ️  No post-login popup detected.")
            break


async def select_radio(page, input_selector: str, label: str, timeout: int = 10_000) -> bool:
    """
    Click a custom-styled .c-radio via its wrapping <label> and verify the
    underlying <input> is checked. Falls back to forcing a click on the input.
    """
    inp = page.locator(input_selector).first
    try:
        await inp.wait_for(state="attached", timeout=timeout)
    except PlaywrightTimeout:
        print(f"  ⚠️  Radio input not found for [{label}]: {input_selector}")
        return False

    try:
        if await inp.is_checked():
            print(f"  ✅ [{label}] already selected ({input_selector})")
            return True
    except Exception:
        pass

    label_loc = page.locator(f"label.c-radio:has({input_selector})").first
    try:
        await label_loc.wait_for(state="visible", timeout=timeout)
        await label_loc.scroll_into_view_if_needed()
        await label_loc.click()
        await asyncio.sleep(0.2)
        if await inp.is_checked():
            print(f"  ✅ Selected [{label}] via label ({input_selector})")
            return True
    except Exception as e:
        print(f"  ⚠️  Label click miss for [{label}]: {e}")

    try:
        await inp.click(force=True)
        await asyncio.sleep(0.2)
        if await inp.is_checked():
            print(f"  ✅ Selected [{label}] via force click ({input_selector})")
            return True
    except Exception as e:
        print(f"  ⚠️  Force click failed for [{label}]: {e}")

    print(f"  ❌ Could not verify [{label}] is selected.")
    return False


async def wait_for_employee_list_ready(page, timeout: int = 20_000) -> int:
    """
    Wait for the async allEmpList() AJAX call (/ReportFilter/GetEmpList) to finish
    populating #show_emp_lbl > 0. The portal blocks downloads when Selected Emp is 0.
    """
    try:
        await page.wait_for_function(
            """() => {
                const el = document.getElementById('show_emp_lbl');
                if (!el) return false;
                const n = parseInt((el.textContent || '').trim(), 10);
                return !Number.isNaN(n) && n > 0;
            }""",
            timeout=timeout,
        )
        txt = (await page.locator("#show_emp_lbl").first.inner_text()).strip()
        count = int(txt) if txt.isdigit() else 0
        print(f"  ✅ Employee list loaded (Selected Emp: {count})")
        return count
    except PlaywrightTimeout:
        print("  ⚠️  Timed out waiting for #show_emp_lbl > 0.")
        return 0


async def ensure_report_menu_open(page):
    daily_link = page.locator(f'a[href="{DAILY_REPORT_PATH}"]').first
    try:
        if await daily_link.is_visible():
            print("  ℹ️  Report menu already expanded.")
            return
    except Exception:
        pass

    print("  ℹ️  Expanding Report menu …")
    toggle_selectors = [
        'a[href="#Reports"]',
        'li:has-text("Report") > a[data-toggle="collapse"]',
        'a:has-text("Report")',
    ]
    expanded = False
    for sel in toggle_selectors:
        try:
            await page.wait_for_selector(sel, timeout=5_000, state="visible")
            await page.click(sel)
            print(f"  ✅ Report menu toggled  sel='{sel}'")
            expanded = True
            break
        except PlaywrightTimeout:
            continue

    if not expanded:
        raise RuntimeError("❌ Could not find Report menu toggle in sidebar")

    await daily_link.wait_for(state="visible", timeout=8_000)
    print("  ✅ Report menu is open.")


async def nav_to_report_page(page, href: str, ready_radio_selector: str, label: str):
    await ensure_report_menu_open(page)
    await asyncio.sleep(0.3)

    link = page.locator(f'a[href="{href}"]').first
    try:
        await link.wait_for(state="visible", timeout=8_000)
        await link.click()
        print(f"  ✅ Clicked [{label}] ({href})")
    except PlaywrightTimeout:
        print(f"  ⚠️  Sidebar link miss for [{label}], navigating directly to {BASE_URL}{href}")
        await page.goto(f"{BASE_URL}{href}", wait_until="domcontentloaded")

    # Wait for to-silent-nav.js AJAX swap to finish rendering the target page
    try:
        await page.wait_for_function(
            """(expectedPath) => location.pathname.toLowerCase().startsWith(expectedPath.toLowerCase())""",
            arg=href,
            timeout=15_000,
        )
    except PlaywrightTimeout:
        print(f"  ⚠️  URL did not update to {href} within 15s (current: {page.url})")

    await page.wait_for_selector(ready_radio_selector, state="attached", timeout=15_000)
    await page.wait_for_load_state("networkidle")
    await asyncio.sleep(0.4)
    await wait_for_employee_list_ready(page, timeout=20_000)
    print(f"  ✅ Ready on [{label}]")


async def select_excel_and_download(page, label: str):
    print(f"\n📥 Selecting Excel & downloading {label} report …")

    # Both PDF and Excel share the duplicate id="daily_GPS_pending_in_radio" on the
    # new portal, so always target by name="formate" and value="EXCEL".
    excel_ok = await select_radio(page, EXCEL_FORMAT_RADIO, f"{label} Excel format", timeout=10_000)
    if not excel_ok:
        raise RuntimeError(f"❌ Could not select Excel format radio for [{label}]")

    await asyncio.sleep(0.4)
    os.makedirs(TEMP_DIR, exist_ok=True)

    # Arm download and SweetAlert listeners BEFORE clicking Download Report,
    # then race them inside try/finally so pending tasks are always cancelled.
    download_task = asyncio.create_task(page.wait_for_event("download", timeout=25_000))
    modal_task = asyncio.create_task(dismiss_swal_modal(page, label=f"{label} download", timeout=25_000))
    try:
        await safe_click(
            page,
            [
                DOWNLOAD_BTN_SELECTOR,
                'button#add_btn',
                'button:has-text("Download Report")',
                'button:text-is("Download Report")',
            ],
            "Download Report button",
            timeout=10_000,
        )

        done, pending = await asyncio.wait(
            {download_task, modal_task},
            timeout=25,
            return_when=asyncio.FIRST_COMPLETED,
        )

        if download_task in done:
            try:
                dl = download_task.result()
                path = os.path.join(TEMP_DIR, f"{random.randint(1000, 9999)}_{dl.suggested_filename}")
                await dl.save_as(path)
                print(f"  💾 Saved: {path}")
                return path
            except Exception as e:
                print(f"  ⚠️  Download event fired but failed to resolve: {e}")
                return None

        if modal_task in done:
            msg = modal_task.result()
            if msg:
                print(f"  ⚠️  Server modal returned for {label}: '{msg}' — skipping this download.")
                return None

        print(f"  ❌ Neither a download nor an alert modal appeared for {label}.")
        return None
    except Exception as e:
        traceback.print_exc()
        print(f"  ❌ Download failed: {e}")
        return None
    finally:
        for t in (download_task, modal_task):
            if not t.done():
                t.cancel()
        await asyncio.gather(download_task, modal_task, return_exceptions=True)


# ── Calendar-driven Punch Month picker (Monthly Report) ─────────
async def set_punch_month(page, target_date: date) -> bool:
    """
    Open #processFromDate ('Select Punch Month') on /MonthlyReport/Details,
    navigate the Bootstrap datepicker to target_date's month/year, select it
    (handles both .datepicker-days and .datepicker-months views), and verify
    the input value reflects '%B %Y'.
    """
    target_month_year = target_date.strftime("%B %Y")
    target_month_abbr = target_date.strftime("%b")
    print(f"\n📅 Setting Punch Month to '{target_month_year}' …")

    date_input = page.locator("#processFromDate").first
    await date_input.wait_for(state="visible", timeout=10_000)

    current_val = (await date_input.input_value()).strip()
    print(f"  ℹ️  Current #processFromDate value: '{current_val}'")
    if current_val.lower() == target_month_year.lower():
        print(f"  ✅ Punch Month already set to '{target_month_year}'.")
        return True

    opened = False
    for sel in [
        "#processFromDate",
        ".processFromDate .input-group-addon",
        ".processFromDate .fa-calendar-alt",
        ".processFromDate input",
    ]:
        try:
            loc = page.locator(sel).first
            await loc.wait_for(state="visible", timeout=4_000)
            await loc.click()
            await asyncio.sleep(0.3)
            if await page.locator(".datepicker:visible").count() > 0:
                opened = True
                print(f"  ✅ Opened calendar popup via '{sel}'")
                break
        except Exception as e:
            print(f"  ⚠️  Calendar open miss via '{sel}': {e}")

    if not opened:
        os.makedirs(TEMP_DIR, exist_ok=True)
        debug_path = os.path.join(TEMP_DIR, f"punch_month_debug_{target_date.strftime('%Y%m')}.png")
        try:
            await page.screenshot(path=debug_path, full_page=True)
            print(f"  📸 Debug screenshot saved: {debug_path}")
        except Exception:
            pass
        print("  ❌ Could not open the Punch Month datepicker.")
        return False

    days_panel = page.locator(".datepicker-days:visible").first
    months_panel = page.locator(".datepicker-months:visible").first

    # Case 1: Month-only picker (.datepicker-months)
    if await months_panel.count() > 0 and await days_panel.count() == 0:
        print("  ℹ️  Detected month-grid datepicker (.datepicker-months).")
        switch_el = months_panel.locator(".datepicker-switch").first
        for _ in range(10):
            hdr_year_txt = (await switch_el.inner_text()).strip()
            if hdr_year_txt == str(target_date.year):
                break
            try:
                cur_year = int(hdr_year_txt)
            except ValueError:
                print(f"  ❌ Unexpected year header: '{hdr_year_txt}'")
                return False
            arrow = "th.prev" if cur_year > target_date.year else "th.next"
            await months_panel.locator(arrow).first.click()
            await asyncio.sleep(0.15)
        else:
            print(f"  ❌ Could not navigate year to {target_date.year}.")
            return False

        month_cell = months_panel.locator(f'span.month:text-is("{target_month_abbr}")').first
        await month_cell.click()
        await asyncio.sleep(0.3)

    # Case 2: Standard days picker (.datepicker-days), as shown on teamoffice.in
    else:
        switch_sel = ".datepicker-days:visible .datepicker-switch"
        prev_sel = ".datepicker-days:visible th.prev"
        next_sel = ".datepicker-days:visible th.next"

        def parse_header_month_year(hdr: str):
            for fmt in ("%B %Y", "%b %Y"):
                try:
                    return datetime.strptime(hdr.strip(), fmt)
                except ValueError:
                    continue
            return None

        def matches(hdr: str) -> bool:
            return (
                target_month_abbr.lower() in hdr.lower() and str(target_date.year) in hdr
            ) or target_month_year.lower() in hdr.lower()

        header = (await page.locator(switch_sel).first.inner_text()).strip()
        print(f"  ℹ️  Calendar currently showing: '{header}'")

        clicks = 0
        max_clicks = 36
        while not matches(header) and clicks < max_clicks:
            cur = parse_header_month_year(header)
            go_prev = True
            if cur:
                go_prev = date(cur.year, cur.month, 1) > date(target_date.year, target_date.month, 1)
            arrow_loc = page.locator(prev_sel if go_prev else next_sel).first
            if not await arrow_loc.count() or not await arrow_loc.is_visible():
                print("  ❌ Could not find prev/next arrow on calendar popup.")
                return False
            await arrow_loc.click()
            await asyncio.sleep(0.15)
            header = (await page.locator(switch_sel).first.inner_text()).strip()
            clicks += 1

        if not matches(header):
            print(f"  ❌ Could not navigate calendar to '{target_month_year}' after {clicks} clicks.")
            return False

        print(f"  ✅ Calendar now showing target month: '{header}'")
        day_one = page.locator('.datepicker-days:visible td.day:not(.old):not(.new):text-is("1")').first
        if not await day_one.count() or not await day_one.is_visible():
            print("  ❌ Could not find day '1' in the target month.")
            return False
        await day_one.click()
        await asyncio.sleep(0.3)

    # Ensure popup is closed so it cannot intercept subsequent clicks
    try:
        if await page.locator(".datepicker:visible").count() > 0:
            await page.keyboard.press("Escape")
            await asyncio.sleep(0.2)
    except Exception:
        pass

    final_val = (await date_input.input_value()).strip()
    print(f"  🔎 Verified #processFromDate value: '{final_val}'")
    if target_month_year.lower() in final_val.lower() or (
        target_month_abbr.lower() in final_val.lower() and str(target_date.year) in final_val
    ):
        print(f"  ✅ Punch Month confirmed: '{final_val}'")
        return True

    print(f"  ❌ Expected '{target_month_year}', but #processFromDate is '{final_val}'.")
    return False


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

            await page.fill("#loginModel_corporateId", CORP_ID)
            await page.fill("#loginModel_userName",    USERNAME)
            await page.fill("#loginModel_password",    PASSWORD)

            await safe_click(
                page,
                [
                    'button.auth-submit[type="submit"]',
                    'button[type="submit"]',
                    'button:has-text("Sign In")',
                ],
                "Sign In",
            )

            await page.wait_for_url(re.compile(r"/Dashboard/Details", re.IGNORECASE), timeout=30_000)
            await page.locator('.nd-banner-eyebrow, a[href="#Reports"]').first.wait_for(
                state="visible", timeout=20_000
            )
            await page.wait_for_load_state("networkidle")
            print(f"  ✅ Logged in — {page.url}")

            # Dismiss optional SweetAlert warning (e.g. 'Change your password')
            await dismiss_post_login_popups(page)
            await asyncio.sleep(0.5)

            # ── 2. Daily Report ──────────────────────────────────
            print("\n[2/5] Daily Report …")
            await nav_to_report_page(page, DAILY_REPORT_PATH, DAILY_INOUT_RADIO, "Daily Report")
            daily_ok = await select_radio(page, DAILY_INOUT_RADIO, "Daily In/Out", timeout=10_000)
            if not daily_ok:
                raise RuntimeError("❌ Could not select Daily In/Out radio.")

            path = await select_excel_and_download(page, "Daily")
            if path:
                process_daily_report(path)
                os.remove(path)
            await asyncio.sleep(1.5)

            # ── 3. Monthly Report (current month) ────────────────
            print("\n[3/5] Monthly Report (current month) …")
            await nav_to_report_page(page, MONTHLY_REPORT_PATH, MONTH_INOUT_RADIO, "Monthly Report")
            month_ok = await select_radio(page, MONTH_INOUT_RADIO, "Month IN/OUT Report", timeout=10_000)
            if not month_ok:
                raise RuntimeError("❌ Could not select Month IN/OUT Report radio.")

            path = await select_excel_and_download(page, "Monthly")
            if path:
                process_monthly_report(path)
                os.remove(path)
            await asyncio.sleep(1.5)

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
                target_label = target_month_first_day.strftime("%Y-%m")
                print(f"\n  ── Month {i}/{NUM_PREV_MONTHS} → {target_month_first_day.strftime('%B %Y')} ──")

                await nav_to_report_page(page, MONTHLY_REPORT_PATH, MONTH_INOUT_RADIO, "Monthly Report")
                await select_radio(page, MONTH_INOUT_RADIO, "Month IN/OUT Report", timeout=10_000)

                date_ok = await set_punch_month(page, target_month_first_day)
                if not date_ok:
                    print(f"  ⚠️  Could not set Punch Month for {target_label} — skipping.")
                    continue

                # Defensive re-check in case picking a month resets the radio
                await select_radio(page, MONTH_INOUT_RADIO, "Month IN/OUT Report", timeout=5_000)
                await asyncio.sleep(0.4)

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
                            print(
                                f"  ⚠️  WARNING: downloaded file does not appear to contain "
                                f"{target_month_first_day.strftime('%B %Y')} dates."
                            )
                    except Exception as e:
                        print(f"  ⚠️  Could not pre-check downloaded file contents: {e}")

                    process_last6months_report(path, clear_table=(i == 1))
                    os.remove(path)
                else:
                    print(f"  ⚠️  Skipped {target_month_first_day.strftime('%B %Y')} — download failed.")

                await asyncio.sleep(1.5)

            print("\n[5/5] ✅ All done.")

        except Exception:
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
            raise

        else:
            await browser.close()


if __name__ == "__main__":
    asyncio.run(main())

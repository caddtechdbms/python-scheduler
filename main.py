import asyncio
import os
import re
import random
import pandas as pd
from datetime import datetime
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
# ──────────────────────────────────────────────────────────────

print("=" * 60)
print("  eTimeOffice Scraper — Starting")
print("=" * 60)

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
print("✅ Supabase client ready.")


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
    """Same as before: returns '00:00:00' for blank/missing values.
    Used for the checkin/checkout (first-in/last-out) summary columns."""
    s = str(val).strip() if not pd.isna(val) else ""
    if s in ("", "--:--", "--", "nan"):
        return "00:00:00"
    if re.match(r"^\d{1,2}:\d{2}$", s):
        return f"{s}:00"
    if re.match(r"^\d{1,2}:\d{2}:\d{2}$", s):
        return s
    return "00:00:00"


def to_time_or_none(val):
    """Like to_time(), but returns None instead of '00:00:00' for blanks,
    so we can tell 'no punch here' apart from 'midnight'. Used when
    building the multi-punch list."""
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


# ── Multi-punch helpers ─────────────────────────────────────────
# The eTimeOffice sheet lays columns out left-to-right as:
#   INTime, Out1, In2, Out2, In3, Out3, ... In8, OUTTime
# i.e. an alternating stream of IN columns and OUT columns, not
# strictly paired by number (In2 pairs with Out2, but the very first
# IN is "INTime" and the very last OUT is "OUTTime"). So instead of
# matching by number, we walk the columns in sheet order and pair
# each IN with the next OUT that follows it.

def classify_inout_columns(columns):
    """Return an ordered list of (col_name, 'in'|'out') for every
    IN/OUT time column, preserving the left-to-right sheet order."""
    result = []
    for c in columns:
        cl = str(c).strip().lower().replace(" ", "")
        if cl in ("intime", "in") or re.match(r"^in\d+$", cl):
            result.append((c, "in"))
        elif cl in ("outtime", "out") or re.match(r"^out\d+$", cl):
            result.append((c, "out"))
    return result


def extract_punches(row, inout_cols):
    """Given a row and the ordered in/out column list, build the list
    of {"in": ..., "out": ...} punch pairs actually used that day."""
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
        raw = pd.read_excel(file_path, header=None, engine="xlrd")

        # Detect date from row 0
        report_date = None
        for i in range(min(3, len(raw))):
            row_text = " ".join(raw.iloc[i].dropna().astype(str))
            m = re.search(r"(\d{2})[/\-](\d{2})[/\-](\d{4})", row_text)
            if m:
                d, mo, y = m.groups()
                report_date = f"{y}-{mo}-{d}"
                break
        print(f"  📅 Date: {report_date}")

        # Row 3 = headers, row 4+ = data
        df = pd.read_excel(file_path, skiprows=3, header=0, engine="xlrd")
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
        raw = pd.read_excel(file_path, header=None, engine="xlrd")
        total_rows = len(raw)
        print(f"  Total raw rows: {total_rows}")

        # Cutoff = today's date (extraction date), computed in IST so it
        # matches India regardless of the server's own timezone (e.g. a
        # UTC-based host would otherwise be a day "behind" and wrongly
        # exclude today's row too). The monthly report covers the whole
        # month, e.g. 1/07/26 to 31/07/26, even though only days up to
        # "today" have actually happened — so we skip anything AFTER
        # today, but keep today's row.
        cutoff_date = datetime.now(IST).date().isoformat()
        print(f"  📅 Cutoff date (extraction date, IST): {cutoff_date}")

        # Find all "Empcode" rows — each marks a new employee block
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

            # Header row is immediately after Empcode row
            header_row_idx = start_row + 1
            block_raw = raw.iloc[header_row_idx:end_row].reset_index(drop=True)
            actual_cols = [str(v).strip() for v in block_raw.iloc[0].values]
            print(f"  ACTUAL columns: {actual_cols}")
            block_raw.columns = actual_cols
            block_data = block_raw.iloc[1:].reset_index(drop=True)

            # Auto-detect column names (tolerates any spelling variation)
            col_date   = next((c for c in actual_cols if "date" in c.lower()), "Date")
            col_in     = next((c for c in actual_cols if re.match(r"^in$", c, re.IGNORECASE)), "IN")
            col_out    = next((c for c in reversed(actual_cols) if re.match(r"^out\d*$", c, re.IGNORECASE)), "Out")
            col_workot = next((c for c in actual_cols if "work" in c.lower() and "ot" in c.lower()), "Work+OT")
            print(f"  Mapped cols → date='{col_date}'  in='{col_in}'  out='{col_out}'  workot='{col_workot}'")

            # Same left-to-right IN/OUT pairing as the daily report,
            # computed per block since each employee's block re-declares headers.
            inout_cols = classify_inout_columns(actual_cols)
            print(f"  IN/OUT columns detected (block order): {inout_cols}")

            rows_added = 0
            for _, row in block_data.iterrows():
                iso_date = to_date(row.get(col_date, ""))
                if not iso_date:
                    continue

                # ── Skip rows beyond the extraction date ──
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

        # Assign IDs from 1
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
    """
    From the screenshot the page has:
      - PDF radio (selected by default)
      - Excel radio (second radio, next to the text 'Excel')
      - 'Download Report' blue button

    Strategy:
      1. Click the Excel radio (try multiple selectors).
      2. Click 'Download Report' and capture the file.
    """
    print(f"\n📥 Selecting Excel & downloading {label} report …")

    # ── Step 1: select Excel radio ────────────────────────────
    # The label "Excel" sits next to the second radio button.
    # Try clicking by label text first, then fallback to
    # "second radio button on the page" positional approach.
    excel_radio_selectors = [
        # by adjacent label text
        'label:text-is("Excel")',
        'label:text("Excel")',
        # radio whose value contains Excel
        'input[type="radio"][value*="Excel"]',
        'input[type="radio"][value*="excel"]',
        # label that wraps the radio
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
        # Positional fallback: PDF is the 1st radio, Excel is the 2nd
        # We find all radio buttons on the page and click index 1
        print("  ℹ️  Trying positional fallback — clicking 2nd radio button …")
        try:
            radios = await page.query_selector_all('input[type="radio"]')
            print(f"     Found {len(radios)} radio buttons on page")
            # Among format radios, PDF is usually first.
            # Find the one whose sibling/parent text contains "Excel".
            clicked = False
            for radio in radios:
                # Check surrounding text
                parent_text = await page.evaluate(
                    '(el) => el.closest("label, span, div")?.innerText || ""', radio
                )
                if "excel" in parent_text.lower():
                    await radio.click()
                    print(f"     ✅ Clicked Excel radio via text scan (parent='{parent_text.strip()}')")
                    clicked = True
                    break

            if not clicked:
                # Last resort: click the radio that is NOT already checked
                # (PDF is checked by default, so the unchecked one = Excel)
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

    # ── Step 2: click Download Report ────────────────────────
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
    """
    Expand the Report sidebar menu if sub-links aren't visible yet.
    Uses has-text (contains) so minor whitespace/case differences don't matter.
    """
    # Check if any report sub-link is already visible
    try:
        await page.wait_for_selector('a:has-text("Daily Report")', timeout=3_000, state="visible")
        print("  ℹ️  Report menu already expanded.")
        return
    except PlaywrightTimeout:
        pass

    # Menu is collapsed — click to expand it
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

    # Wait for sub-links to appear
    await page.wait_for_selector('a:has-text("Daily Report")', timeout=8_000, state="visible")
    print("  ✅ Report menu is open.")


async def nav_to_report_page(page, link_text: str, label: str):
    """
    Navigate to a Report sub-page. Ensures menu is open first,
    then clicks the link using has-text (contains match — tolerates
    extra whitespace and mixed case).
    """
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


# ── Main ──────────────────────────────────────────────────────

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(accept_downloads=True)
        page    = await context.new_page()
        page.set_default_timeout(20_000)

        # ── 1. Login ───────────────────────────────────────────
        print("\n[1/4] Logging in …")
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

        # ── 2. Daily Report ────────────────────────────────────
        print("\n[2/4] Daily Report …")
        await nav_to_report_page(page, "Daily Report", "Daily Report")

        # Select "Daily In/Out" report type radio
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

        # ── 3. Monthly Report ──────────────────────────────────
        print("\n[3/4] Monthly Report …")
        await nav_to_report_page(page, "Monthly Report", "Monthly Report")

        # Select "Month IN/OUT Report" radio — same pattern as Daily In/Out
        print("  Selecting Month IN/OUT Report radio …")
        month_inout_selected = False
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
                month_inout_selected = True
                break
            except PlaywrightTimeout:
                print(f"  ⚠️  Miss: {sel}")

        if not month_inout_selected:
            # Positional fallback: scan all radio labels and match by text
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
                    month_inout_selected = True
                    break
            if not month_inout_selected:
                print("  ⚠️  Could not find Month IN/OUT radio — downloading whatever is selected.")

        await asyncio.sleep(0.5)
        path = await select_excel_and_download(page, "Monthly")
        if path:
            process_monthly_report(path)
            os.remove(path)

        # ── Done ───────────────────────────────────────────────
        print("\n[4/4] ✅ All done.")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())

#!/usr/bin/env python3
"""
Kansas CaseSearch Scraper
=========================
Searches casesearch.kscourts.gov for Business Name filings in the last 60 days,
exports results to kansas_cases.xlsx (appended on every run, deduped by Case Number).

Requirements (install once):
    pip install undetected-chromedriver selenium openpyxl

Usage:
    python kansas_scraper.py

The script opens a real, unpatched Chrome window — Cloudflare Turnstile will
pass naturally just as it does when you browse manually.
"""

import os
import sys
import time
import datetime
import re
from pathlib import Path

# ── Dependency check ─────────────────────────────────────────────────────────
MISSING = []
try:
    import undetected_chromedriver as uc
except ImportError:
    MISSING.append("undetected-chromedriver")
try:
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait, Select
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException, NoSuchElementException
except ImportError:
    MISSING.append("selenium")
try:
    import openpyxl
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    MISSING.append("openpyxl")

if MISSING:
    print(f"\n❌  Missing packages: {', '.join(MISSING)}")
    print(f"   Run:  pip install {' '.join(MISSING)}\n")
    sys.exit(1)

# ═══════════════════════════════════════════════════════════════════════════════
#  CONFIG  — edit these as needed
# ═══════════════════════════════════════════════════════════════════════════════

SEARCH_URL   = "https://casesearch.kscourts.gov/"
SEARCH_TERMS = ["JG Wentworth",
    "J G Wentworth",
    "J.G. Wentworth",
    "J. G. Wentworth",
    "J.G.W",
    "JGW",
    "JG W",
    "DRB Cap",
    "Peachtree S",
    "Peach tree S",
    "Stone Street",
    "AA Ron I",
    "Abactor",
    "Abidole",
    "Adenna Med",
    "Adventura",
    "AGPI",
    "Aikman Structured Finance",
    "Annuity Transfers Ltd",
    "Apis Management",
    "Atlas Legal Funding III LP",
    "AXE Finance",
    "B.A.W.21",
    "B.R. Wright",
    "BHG Structured",
    "Bifco",
    "Blue Grape",
    "Catalina Structured Funding",
    "Concordis Group Limited",
    "Conrad Factoring",
    "Cornerstone Funding",
    "Fast Annuity S",
    "FL Assignments Corp",
    "G.D.T.R.F.B.",
    "G7 Crescenta",
    "Genex Capital Corp",
    "GJ 123",
    "Greenwood Funding",
    "Grier I",
    "Hakstol Group",
    "Hiddenview Ent, LLC",
    "JLC Capital Funding",
    "KN Direct Capital",
    "Lane Nimitz",
    "Lasko LLC",
    "Lasko, LLC",
    "Leaf 002 LLC",
    "Legere LLC",
    "Legere, LLC",
    "Lottery Funding",
    "M McDougall LLC",
    "M McDougall, LLC",
    "Majestic Funding",
    "Mic-Bry8",
    "Olive Branch Funding",
    "Palermo Group",
    "Palm Green Closing",
    "Palm Harbor",
    "Passira Mal",
    "Patriot Settlement",
    "QLS Funding",
    "Reliance Funding",
    "Rocorp Corporation",
    "RSL Funding",
    "Savannah Settlements",
    "Sempra Finance",
    "Seneca Originations",
    "SeneOne LLC",
    "Settlement Capital Corp",
    "Settlement Status",
    "Somerton LLC",
    "Somerton, LLC",
    "Stratcap Investments",
    "Stratton Asset",
    "Structured Asset",
    "TKD LLC",
    "TKD, LLC",
    "TRM V LLC",
    "TRM V, LLC",
    "Tybenz LLC",
    "Tybenz, LLC",
    "Uber Funding",
    "Vintage Equity Group",
    "Wepaymore Funding",
    "Zakho Way",
    "GREAT PLAINS MANAGEMENT CORPORATION",
    "RD FITZ LLC",
    "RD FITZ, LLC",
    "GA OFF LLC",
    "GA OFF, LLC",
    "Assured Management Corporation",
    "BENTZEN FINANCIAL",
    "Bentzen Funding",
]
DAYS_BACK    = 60
OUTPUT_FILE  = Path(__file__).parent / "kansas_cases.xlsx"
SHEET_NAME   = "Cases"
HEADERS      = ["Case Number", "Style", "Date Filed", "County"]

# Window visibility (for running in the background beside a foreground scraper).
# IMPORTANT: headless is NOT supported here — undetected-chromedriver needs a
# REAL rendered window for Cloudflare Turnstile to pass. So --headless is
# treated as --offscreen (a real window, just off the visible desktop).
OFFSCREEN = False
_args = sys.argv[1:]
if "--offscreen" in _args:
    OFFSCREEN = True
if "--headless" in _args:
    print("  ⚠  Kansas can't run headless (Turnstile would block it) — using off-screen instead.")
    OFFSCREEN = True
if "--visible" in _args:
    OFFSCREEN = False
if "--days" in _args:
    try:
        DAYS_BACK = int(_args[_args.index("--days") + 1])
    except (ValueError, IndexError):
        print("  ⚠  --days needs an integer; keeping default")

# ═══════════════════════════════════════════════════════════════════════════════
#  DATE HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def date_from():
    return (datetime.date.today() - datetime.timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")

def date_to():
    return datetime.date.today().strftime("%Y-%m-%d")

# ═══════════════════════════════════════════════════════════════════════════════
#  EXCEL HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

HEADER_FILL  = PatternFill("solid", fgColor="1F3864")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
CELL_FONT    = Font(name="Arial", size=10)
ALT_FILL     = PatternFill("solid", fgColor="DCE6F1")
THIN_BORDER  = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)
COL_WIDTHS   = [20, 60, 14, 28]            # matches HEADERS


def _style_header_row(ws):
    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value       = header
        cell.font        = HEADER_FONT
        cell.fill        = HEADER_FILL
        cell.alignment   = Alignment(horizontal="center", vertical="center")
        cell.border      = THIN_BORDER
    ws.row_dimensions[1].height = 18


def _style_data_row(ws, row_num: int, is_alt: bool):
    fill = ALT_FILL if is_alt else PatternFill("solid", fgColor="FFFFFF")
    for col_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.font      = CELL_FONT
        cell.fill      = fill
        cell.alignment = Alignment(vertical="center", wrap_text=(col_idx == 2))
        cell.border    = THIN_BORDER


def _set_col_widths(ws):
    for i, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w


def load_existing_case_numbers() -> set:
    """Return a set of uppercase case numbers already in the output file."""
    if not OUTPUT_FILE.exists():
        return set()
    try:
        wb = load_workbook(OUTPUT_FILE, read_only=True)
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else None
        if ws is None:
            return set()
        existing = set()
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row[0]:
                existing.add(str(row[0]).strip().upper())
        wb.close()
        return existing
    except Exception as e:
        print(f"  ⚠  Could not read existing file: {e}")
        return set()


def append_to_excel(new_rows: list):
    """Append new_rows to OUTPUT_FILE, creating it with headers if needed."""
    if OUTPUT_FILE.exists():
        wb = load_workbook(OUTPUT_FILE)
        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
        else:
            ws = wb.create_sheet(SHEET_NAME)
            _style_header_row(ws)
            _set_col_widths(ws)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        _style_header_row(ws)
        _set_col_widths(ws)
        ws.freeze_panes = "A2"

    start_data_row = ws.max_row + 1
    for i, rec in enumerate(new_rows):
        row_num = start_data_row + i
        ws.cell(row=row_num, column=1).value = rec["case_number"]
        ws.cell(row=row_num, column=2).value = rec["style"]
        ws.cell(row=row_num, column=3).value = rec["date_filed"]
        ws.cell(row=row_num, column=4).value = rec["county"]
        is_alt = (row_num % 2 == 0)
        _style_data_row(ws, row_num, is_alt)

    # Auto-filter on header row
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(HEADERS))}1"

    wb.save(OUTPUT_FILE)

# ═══════════════════════════════════════════════════════════════════════════════
#  BROWSER HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def _detect_chrome_major():
    """
    Return the installed Chrome MAJOR version so we can hand it to
    undetected-chromedriver (which otherwise may grab a newer driver than the
    installed browser, causing a 'only supports Chrome version N' mismatch).

    Order: explicit override env var -> Windows registry -> None (let uc guess).
    """
    override = os.environ.get("KANSAS_CHROME_MAJOR", "").strip()
    if override.isdigit():
        return int(override)

    if sys.platform.startswith("win"):
        try:
            import winreg
            candidates = [
                (winreg.HKEY_CURRENT_USER,  r"Software\Google\Chrome\BLBeacon"),
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Google\Chrome\BLBeacon"),
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Google\Chrome\BLBeacon"),
            ]
            for root, path in candidates:
                try:
                    with winreg.OpenKey(root, path) as k:
                        ver, _ = winreg.QueryValueEx(k, "version")
                        return int(str(ver).split(".")[0])
                except FileNotFoundError:
                    continue
        except Exception:
            pass

    return None  # unknown — let undetected-chromedriver decide


def make_driver() -> uc.Chrome:
    """
    Launch a real, undetected Chrome window.
    undetected_chromedriver patches the chromedriver binary so Cloudflare
    cannot tell it is automated — identical to a manual browsing session.
    """
    opts = uc.ChromeOptions()
    # Do NOT add headless — a visible window passes Turnstile naturally
    opts.add_argument("--window-size=1280,900")
    if OFFSCREEN:
        # Real, rendered window (Turnstile still passes) but off the visible
        # desktop so a foreground pyautogui scraper can't touch it.
        opts.add_argument("--window-position=-2400,-2400")
    opts.add_argument("--disable-blink-features=AutomationControlled")

    # Match undetected-chromedriver to the ACTUAL installed Chrome version.
    # Auto-detecting here (rather than letting uc pick) avoids the common
    # "This version of ChromeDriver only supports Chrome version N" mismatch,
    # and auto-updates as Chrome updates. Override with KANSAS_CHROME_MAJOR.
    uc_kwargs = {"options": opts, "use_subprocess": True}
    major = _detect_chrome_major()
    if major:
        uc_kwargs["version_main"] = major
        print(f"    (using ChromeDriver for Chrome major version {major})")

    try:
        driver = uc.Chrome(**uc_kwargs)
    except Exception as e:
        msg = str(e)
        if "only supports Chrome version" in msg or "session not created" in msg:
            hint = ("\nChromeDriver/Chrome version mismatch. Set KANSAS_CHROME_MAJOR "
                    "to the major version at chrome://settings/help (e.g. 150) and "
                    "re-run, e.g.:  set KANSAS_CHROME_MAJOR=150")
        elif "404" in msg or "Not Found" in msg:
            hint = "\nOutdated uc. Run:  pip install -U undetected-chromedriver"
        else:
            hint = ("\nMake sure Google Chrome is installed and up to date. On "
                    "Python 3.14, a 3.11/3.12 environment is the most reliable.")
        raise RuntimeError(
            "undetected-chromedriver could not start." + hint +
            f"\nOriginal error: {msg}"
        ) from e

    driver.set_page_load_timeout(60)
    return driver


def wait_for(driver, css: str, timeout: int = 20):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, css))
    )


def wait_clickable(driver, css: str, timeout: int = 20):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, css))
    )


def accept_terms_if_shown(driver):
    """
    Dismiss the disclaimerOverlay dialog if present.
    Uses JS click so the overlay itself cannot intercept it.
    """
    try:
        WebDriverWait(driver, 5).until(
            EC.visibility_of_element_located((By.ID, "disclaimerOverlay"))
        )
        # Accept button inside the overlay (matches any text containing 'accept')
        btn = driver.find_element(
            By.XPATH,
            "//*[@id='disclaimerOverlay']//button["
            "contains(translate(., 'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'), 'ACCEPT')]"
        )
        driver.execute_script("arguments[0].click();", btn)
        WebDriverWait(driver, 5).until(
            EC.invisibility_of_element_located((By.ID, "disclaimerOverlay"))
        )
        time.sleep(0.4)
        print("    ✅ Accepted Terms & Conditions")
    except TimeoutException:
        pass  # Overlay not present — already accepted


def wait_for_turnstile(driver, timeout: int = 40):
    """
    Wait until Cloudflare Turnstile has issued a token.
    The token lands in a hidden input named 'cf-turnstile-response'.
    """
    print("    ⏳ Waiting for Turnstile to complete…", end="", flush=True)
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            val = driver.execute_script(
                "var el = document.querySelector('input[name=\"cf-turnstile-response\"]');"
                "return el ? el.value : '';"
            )
            if val and len(val) > 20:
                print(" ✅")
                return True
        except Exception:
            pass
        time.sleep(0.5)
        print(".", end="", flush=True)
    print(" ⚠  timed out — continuing anyway")
    return False


def open_advanced_filters(driver):
    """Expand the Advanced Search Filters panel if it is collapsed."""
    try:
        panel = driver.find_element(By.ID, "advancedFilters")
        is_shown = "show" in (panel.get_attribute("class") or "")
        if not is_shown:
            btn = driver.find_element(
                By.XPATH,
                "//button[contains(.,'Additional Search Filters')]"
                " | //a[contains(.,'Additional Search Filters')]"
            )
            driver.execute_script("arguments[0].click();", btn)
            time.sleep(0.4)
    except NoSuchElementException:
        pass


def set_date(driver, field_id: str, value: str):
    """Set a date input via JavaScript (avoids locale/format issues)."""
    driver.execute_script(
        f"document.getElementById('{field_id}').value = '{value}';"
        f"document.getElementById('{field_id}').dispatchEvent(new Event('change', {{bubbles:true}}));"
    )


def fill_keyword(driver, term: str, max_attempts: int = 5):
    """
    Reliably fill the keyword field and verify the value actually landed.

    send_keys() can silently fail if the page JS clears the input after the
    searchType dropdown changes.  We use JS to set the value, dispatch the
    events the site listens for, then read it back to confirm.
    """
    escaped = term.replace("'", "\'")
    for attempt in range(1, max_attempts + 1):
        # Click the field first so it has focus
        try:
            kw_el = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.ID, "keyword"))
            )
            driver.execute_script("arguments[0].click();", kw_el)
        except Exception:
            pass

        # Set value via JS and fire the events the site needs
        driver.execute_script(
            f"var el = document.getElementById('keyword');"
            f"el.value = '{escaped}';"
            f"el.dispatchEvent(new Event('input',  {{bubbles:true}}));"
            f"el.dispatchEvent(new Event('change', {{bubbles:true}}));"
            f"el.dispatchEvent(new Event('blur',   {{bubbles:true}}));"
        )
        time.sleep(0.2)

        # Read back what's actually in the field
        actual = driver.execute_script(
            "return document.getElementById('keyword').value;"
        )
        if actual.strip() == term.strip():
            return  # success

        print(f"    ⚠  Keyword field read back '{actual}' instead of '{term}' — retrying fill ({attempt}/{max_attempts})")
        time.sleep(0.4)

    # Last-resort: try native send_keys after a fresh wait
    try:
        kw_el = driver.find_element(By.ID, "keyword")
        kw_el.clear()
        kw_el.send_keys(term)
        print(f"    ⚠  Fell back to send_keys for keyword")
    except Exception as e:
        print(f"    ❌ Could not fill keyword field: {e}")


# Return codes from extract_results
RESULT_OK       = "ok"        # got records or confirmed no records
RESULT_RETRY    = "retry"     # page not in a conclusive state — try again


def extract_results(driver) -> tuple:
    """
    Wait for #caseResults to reach a conclusive state, then parse it.

    Returns (status, records) where:
      status == RESULT_OK    → records is a list (possibly empty if no matches)
      status == RESULT_RETRY → page is inconclusive; caller should retry the search
    """
    # 3-second buffer after clicking Search to let the post-click check complete
    time.sleep(3)

    # Now wait up to 25 s for the results container to show something definitive
    try:
        WebDriverWait(driver, 25).until(lambda d: d.execute_script(
            "var r = document.querySelector('#caseResults');"
            "if (!r) return false;"
            "var t = r.innerText.trim();"
            "if (!t || t.toLowerCase().includes('loading')) return false;"
            "return true;"
        ))
    except TimeoutException:
        print("    ⚠  Results container never settled — will retry")
        return RESULT_RETRY, []

    time.sleep(0.5)  # let DataTables finish any final render

    results_text = driver.execute_script(
        "return document.querySelector('#caseResults')"
        " ? document.querySelector('#caseResults').innerText : '';"
    )
    text_lower = results_text.strip().lower()

    # Definitive empty signals — no retry needed
    no_data_signals = [
        "no records found", "invalid", "must be at least", "partial business"
    ]
    if any(s in text_lower for s in no_data_signals):
        return RESULT_OK, []

    # Pull rows from every table inside #caseResults
    rows = driver.execute_script("""
        var records = [];
        var tables = document.querySelectorAll('#caseResults table');
        tables.forEach(function(tbl) {
            var trs = tbl.querySelectorAll('tbody tr, tr:not(:first-child)');
            trs.forEach(function(tr) {
                var tds = tr.querySelectorAll('td');
                if (tds.length >= 4) {
                    records.push({
                        case_number: tds[0].innerText.trim(),
                        style:       tds[1].innerText.trim(),
                        date_filed:  tds[2].innerText.trim(),
                        county:      tds[4] ? tds[4].innerText.trim() : tds[3].innerText.trim()
                    });
                }
            });
        });
        return records;
    """)

    clean = [
        r for r in (rows or [])
        if r.get("case_number") and r["case_number"].lower() not in ("case number", "")
    ]

    if clean:
        return RESULT_OK, clean

    # Container had content but we parsed zero rows — inconclusive, retry
    print("    ⚠  Results area populated but no rows parsed — will retry")
    return RESULT_RETRY, []

# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    d_from = date_from()
    d_to   = date_to()

    print("═" * 60)
    print("  Kansas CaseSearch Scraper")
    print(f"  Date range : {d_from} → {d_to}  ({DAYS_BACK} days)")
    print(f"  Terms      : {', '.join(SEARCH_TERMS)}")
    print(f"  Output     : {OUTPUT_FILE}")
    print("═" * 60)

    # Load existing case numbers for dedup
    existing_nums = load_existing_case_numbers()
    print(f"\n📋 Records already in sheet: {len(existing_nums)}")

    # Launch browser
    print("\n🌐 Launching Chrome…")
    driver = make_driver()

    new_rows        = []
    run_seen        = set()   # dedup within this run
    total_new       = 0
    total_dup_sheet = 0
    total_dup_run   = 0

    try:
        # ── First page load ───────────────────────────────────────────────────
        driver.get(SEARCH_URL)
        time.sleep(2.5)  # give overlay time to render before checking
        accept_terms_if_shown(driver)
        wait_for_turnstile(driver)
        open_advanced_filters(driver)

        # ── Loop over search terms ────────────────────────────────────────────
        for term in SEARCH_TERMS:
            print(f"\n{'─'*55}")
            print(f"  🔍 Searching: \"{term}\"")
            print(f"{'─'*55}")

            # Navigate back to a clean search page each iteration
            driver.get(SEARCH_URL)
            time.sleep(1.2)
            accept_terms_if_shown(driver)

            # Wait for form
            wait_for(driver, "#searchType", timeout=20)

            # Search Type → Business Name
            Select(driver.find_element(By.ID, "searchType")).select_by_value("BusinessName")
            time.sleep(0.3)

            # Keyword — use robust JS fill with readback verification
            fill_keyword(driver, term)

            # Open advanced filters, set dates
            open_advanced_filters(driver)
            set_date(driver, "fileDateFrom", d_from)
            set_date(driver, "fileDateTo",   d_to)

            # Wait for Turnstile token
            wait_for_turnstile(driver)

            # Dismiss any overlay that may still be lingering before submitting
            accept_terms_if_shown(driver)

            # Final sanity-check: confirm keyword field still has our term
            # (Turnstile or overlay interactions can sometimes reset the form)
            actual_kw = driver.execute_script(
                "return document.getElementById('keyword').value;"
            )
            if actual_kw.strip() != term.strip():
                print(f"    ⚠  Keyword was '{actual_kw}' just before submit — re-filling")
                fill_keyword(driver, term)

            # Submit + retry loop ─────────────────────────────────────────────
            # After clicking Search the site runs a quick bot-check, so we
            # wait 3 s before reading results (handled inside extract_results).
            # If the page lands in an inconclusive state we re-fill the form
            # and try again until we get a definitive answer.
            MAX_ATTEMPTS = 5
            records = []
            for attempt in range(1, MAX_ATTEMPTS + 1):
                if attempt > 1:
                    print(f'    🔄 Retry {attempt}/{MAX_ATTEMPTS} for "{term}"…')
                    # Re-navigate for a clean slate on retry
                    driver.get(SEARCH_URL)
                    time.sleep(2.0)
                    accept_terms_if_shown(driver)
                    wait_for(driver, "#searchType", timeout=20)
                    Select(driver.find_element(By.ID, "searchType")).select_by_value("BusinessName")
                    time.sleep(0.3)
                    fill_keyword(driver, term)
                    open_advanced_filters(driver)
                    set_date(driver, "fileDateFrom", d_from)
                    set_date(driver, "fileDateTo",   d_to)
                    wait_for_turnstile(driver)
                    accept_terms_if_shown(driver)

                driver.execute_script("document.getElementById('searchButton').click();")
                print(f"    ⏳ Waiting for results (attempt {attempt})…")

                status, records = extract_results(driver)
                if status == RESULT_OK:
                    break
                if attempt == MAX_ATTEMPTS:
                    print(f'    ❌ Could not get a conclusive result for "{term}" after {MAX_ATTEMPTS} attempts — skipping')

            print(f"    📄 Raw results: {len(records)}")

            for rec in records:
                key = rec["case_number"].strip().upper()
                if not key:
                    continue
                if key in existing_nums:
                    print(f"    ⏭  DUP (sheet) : {rec['case_number']}")
                    total_dup_sheet += 1
                    continue
                if key in run_seen:
                    print(f"    ⏭  DUP (run)   : {rec['case_number']}")
                    total_dup_run += 1
                    continue

                run_seen.add(key)
                row = {**rec}
                new_rows.append(row)
                total_new += 1
                print(f"    ➕ NEW : {rec['case_number']}  |  {rec['style'][:55]}")

    except KeyboardInterrupt:
        print("\n\n⚠  Interrupted by user.")
    except Exception as e:
        print(f"\n❌ Unexpected error: {e}")
        import traceback; traceback.print_exc()
    finally:
        try:
            driver.quit()
        except Exception:
            pass  # undetected_chromedriver __del__ raises OSError after quit — harmless
        print("\n🔒 Browser closed.")

    # ── Write Excel ───────────────────────────────────────────────────────────
    if new_rows:
        append_to_excel(new_rows)
        print(f"\n✅ Appended {len(new_rows)} new record(s) → {OUTPUT_FILE}")
    else:
        print("\n✅ No new records found — sheet unchanged.")

    # ── Summary ───────────────────────────────────────────────────────────────
    print("\n" + "═" * 60)
    print("  Run Summary")
    print(f"  New records added        : {total_new}")
    print(f"  Skipped — already in sheet : {total_dup_sheet}")
    print(f"  Skipped — duplicate in run : {total_dup_run}")
    print("═" * 60 + "\n")


if __name__ == "__main__":
    main()
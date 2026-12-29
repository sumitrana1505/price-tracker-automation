"""
FK In_Stock Rate - Flipkart delivery availability of our models, pincode by pincode.

For every city/pincode a separate browser session sets the delivery location through
Flipkart's own location service (fallback: the page's location sheet and map, the way a
shopper does it). Flipkart keeps that pincode for the session, so every product page
opened afterwards shows the delivery answer for it:
    "Delivery by Tomorrow, 7 PM"          -> Yes
    "Not deliverable at your location"    -> No
    "Notify Me" button / sold out         -> No
Anything else (refused page, pincode not applied, page did not load) is checked again in a new
session. What still has no answer is written as "Check" (never as a false No) and listed in the
run summary. When most checks have no answer (Flipkart refuses the machine) nothing is written
and the run fails.

Cities, pincodes and the model list come from the 'Stock_availability-FK' tab itself:
the pincode row (from column D; normally row 2, the lowest one counts) with the city names above
it, so changing a pincode there is enough. Models + links = the latest day block
(groups closed by the 'FK - Coocaa' / 'FK - Philips' rows). Without Google credentials the
'FlipKart' sheet of ourmodels_pincode.xlsx is used instead and results are saved there.

Each run appends one day block to 'Stock_availability-FK' (or overwrites today's block):
    model rows    : Date | link | Model | Yes/No/Check per pincode | =COUNTIF(..,"Yes")/<pincodes>
    group row     : '<group label>' + rate of the group
    FK TOTAL      : on the 3rd row of the last group, rate of all models
and a blue separator row before it, like the existing blocks.

Environment:
    GDRIVE_SERVICE_ACCOUNT_JSON / GDRIVE_CREDENTIALS_FILE   Google service account
    GSHEET_SPREADSHEET_ID   spreadsheet holding 'Stock_availability-FK'
    CUSTOM_DATE   date label of the block (default: today in IST, e.g. "17-December")
    TEST_LIMIT    only the first N models          CITY_LIMIT   only the first N pincodes
    DRY_RUN=1     check and print only, write nothing
    FK_HEADED=1   show the browser windows (watch what the script does)
    FK_DEBUG_SHOTS=1   save a screenshot (fk_debug_<pincode>_<try>.png) when setting a pincode fails
"""
import datetime
import json
import os
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

if sys.platform == "win32":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import openpyxl
from playwright.sync_api import sync_playwright

SCRIPT_DIR = Path(__file__).resolve().parent
EXCEL_PATH = SCRIPT_DIR / "ourmodels_pincode.xlsx"
EXCEL_SHEET = "FlipKart"
WS_NAME = "Stock_availability-FK"

SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

MAX_PARALLEL_CITIES = 4       # browser sessions at the same time (one per pincode)
LOCATION_TRIES = 3            # attempts to set the delivery pincode for a session
RECHECK_ROUNDS = 2            # extra rounds, in new sessions, for checks without an answer
MAX_CHECK_SHARE = 0.5         # more unanswered checks than this: write nothing, fail the run
PAGE_TIMEOUT = 45000
FIRST_CITY_COL = 4            # column D
BLUE = {"red": 74 / 255, "green": 134 / 255, "blue": 232 / 255}     # separator row (#4A86E8)

DRY_RUN = os.getenv("DRY_RUN", "").strip().lower() in ("1", "true", "yes")
HEADED = os.getenv("FK_HEADED", "").strip().lower() in ("1", "true", "yes")

print_lock = threading.Lock()


def log(msg: str) -> None:
    with print_lock:
        print(msg, flush=True)


# --------------------------------------------------------------------------- layout
class Product:
    def __init__(self, model: str, url: str, group: str):
        self.model, self.url, self.group = model, url, group


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def get_gspread_client():
    import gspread
    from google.oauth2 import service_account
    env_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON")
    try:
        if env_json:
            creds = service_account.Credentials.from_service_account_info(json.loads(env_json), scopes=SCOPES)
            return gspread.authorize(creds)
        path = os.getenv("GDRIVE_CREDENTIALS_FILE", "service_account.json")
        if os.path.exists(path):
            creds = service_account.Credentials.from_service_account_file(path, scopes=SCOPES)
            return gspread.authorize(creds)
    except Exception as e:
        log(f"[GSheet] Could not load Google credentials: {e}")
    return None


def layout_from_sheet(values: List[List[str]]) -> Tuple[List[Tuple[str, str]], List[Product]]:
    """Cities (pincode row and the names above it, from column D) and the models of the latest
    block, with their groups."""
    def cell(r, c):
        return str(values[r][c]).strip() if 0 <= r < len(values) and c < len(values[r]) else ""

    def pincode(r, c):
        text = re.sub(r"\s|\.0$", "", cell(r, c))            # "800 001" / "800001.0" are fine
        return text if re.fullmatch(r"[1-9]\d{5}", text) else ""

    first = FIRST_CITY_COL - 1
    header = max((r for r in range(len(values))
                  if sum(bool(pincode(r, c)) for c in range(first, len(values[r]))) >= 2), default=None)
    if header is None:
        raise ValueError(f"No pincode row found in '{WS_NAME}' (6-digit pincodes from column D)")
    last = max(c for c in range(first, len(values[header])) if pincode(header, c))
    bad = [f"{col_letter(c + 1)}{header + 1} = '{cell(header, c)}'"
           for c in range(first, last + 1) if not pincode(header, c)]
    if bad:
        raise ValueError(f"Not a 6-digit pincode in '{WS_NAME}': {', '.join(bad)}")
    cities = [(cell(header - 1, c) or pincode(header, c), pincode(header, c)) for c in range(first, last + 1)]
    pins = [pin for _, pin in cities]
    double = sorted({pin for pin in pins if pins.count(pin) > 1})
    if double:
        log(f"[GSheet] Note: pincode used for more than one city: {', '.join(double)}")

    def group_label(r):                                      # 'FK - Coocaa', in whichever column it is
        return next((str(v).strip() for v in values[r] if str(v).strip().startswith("FK - ")), "")

    # the latest block ends with the last group row; it starts after the last empty row above it
    last_group = max((r for r in range(len(values)) if group_label(r)), default=None)
    if last_group is None:
        raise ValueError(f"No 'FK - ...' group row found in '{WS_NAME}' - cannot tell the model list")
    start = last_group
    top = header + 1 if header < last_group else 0
    while start - 1 >= top and any(cell(start - 1, c) for c in range(len(values[start - 1]))):
        start -= 1

    products, pending = [], []
    for r in range(start, last_group + 1):
        label = group_label(r)
        if label:
            products += [Product(m, u, label) for m, u in pending]
            pending = []
        elif cell(r, 2) and cell(r, 1).startswith("http"):
            pending.append((cell(r, 2), cell(r, 1)))
    return cities, products


def layout_from_excel(ws) -> Tuple[List[Tuple[str, str]], List[Product]]:
    """Fallback: 'FlipKart' sheet of ourmodels_pincode.xlsx (row 1 cities, row 2 pincodes from
    column C, models from row 3). Groups by brand in the link."""
    cities = []
    for c in range(3, ws.max_column + 1):
        name, pin = ws.cell(1, c).value, ws.cell(2, c).value
        if name and pin:
            cities.append((str(name).strip(), str(int(float(pin)))))
    products = []
    for r in range(3, ws.max_row + 1):
        model, url = ws.cell(r, 1).value, ws.cell(r, 2).value
        if model and url:
            brand = "Philips" if "philips" in str(url).lower() else "Coocaa"
            products.append(Product(str(model).strip(), str(url).strip(), f"FK - {brand}"))
    products.sort(key=lambda p: p.group != "FK - Coocaa")      # Coocaa block first, as in the sheet
    return cities, products


# --------------------------------------------------------------------------- browser
DELIVERY_HEADINGS = re.compile(r"^\s*(Delivery details|Delivery & installation details)\s*$")
NOT_DELIVERABLE = re.compile(r"not deliverable|cannot be delivered|can't be delivered|"
                             r"does not deliver|not serviceable", re.I)
#  "Notify Me" replaces the "Buy now" button when the product cannot be bought at this pincode
SOLD_OUT = re.compile(r"\bnotify me\b|\bsold out\b|currently unavailable|currently out of stock|"
                      r"this item is out of stock|coming soon", re.I)
REFUSED = re.compile(r"access denied|are you a human|captcha|unusual traffic|"
                     r"something is not right|site is overloaded", re.I)
ERROR_PAGE = re.compile(r"^\s*Something went wrong!?\s*$", re.I)   # Flipkart's "E002 ... Retry" page


#  Flipkart's location service. A session belongs to one of the two hosts; the other answers 406.
LOCATION_HOSTS = ("1.rome.api.flipkart.com", "2.rome.api.flipkart.com")
LOCATION_USER_AGENT = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_12_6) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/70.0.3538.77 Safari/537.36 "
                       "FKUA/website/41/website/Desktop")
LOCATION_JS = """async ([host, payload, userAgent]) => {
  try {
    const r = await fetch(`https://${host}/api/4/location/update`, {
      method: 'POST', credentials: 'include',
      headers: {'content-type': 'application/json', 'flipkart_secure': 'true', 'x-user-agent': userAgent},
      body: JSON.stringify(payload)});
    return [r.status, await r.text()];
  } catch (e) { return [0, String(e)]; }
}"""
#  The service wants coordinates: city centre by the first 3 digits of the pincode
COORDS = {
    "110": (28.6139, 77.2090), "122": (28.4595, 77.0266), "160": (30.7333, 76.7794),
    "226": (26.8467, 80.9462), "302": (26.9124, 75.7873), "380": (23.0225, 72.5714),
    "400": (19.0760, 72.8777), "411": (18.5204, 73.8567), "452": (22.7196, 75.8577),
    "453": (22.7196, 75.8577), "492": (21.2514, 81.6296), "500": (17.3850, 78.4867),
    "520": (16.5062, 80.6480), "560": (12.9716, 77.5946), "600": (13.0827, 80.2707),
    "462": (23.2599, 77.4126), "580": (15.3647, 75.1240), "635": (12.7409, 77.8253),
    "641": (11.0168, 76.9558), "682": (9.9312, 76.2673), "700": (22.5726, 88.3639), "751": (20.2961, 85.8245),
    "781": (26.1445, 91.7362), "800": (25.5941, 85.1376), "834": (23.3441, 85.3096),
}
DEFAULT_COORDS = (19.0760, 72.8777)


def delivery_section(body: str) -> str:
    """Text of the delivery block, up to the seller line (a long address can fill 400+ characters)."""
    m = re.search(r"Delivery details|Delivery & installation details", body)
    if not m:
        return ""
    section = body[m.start():m.start() + 1200]
    end = section.find("Seller:")
    return section[:end] if end > 0 else section[:900]


def page_pincode(page) -> Optional[str]:
    """Pincode the page is using: the one in its delivery section, else the session's."""
    try:
        section = delivery_section(page.inner_text("body"))
        if "location not set" in section.lower():
            return None
        m = re.search(r"\b[1-9]\d{5}\b", section)
        if m:
            return m.group(0)
        return page.evaluate("""() => {
          let pc = null;
          try { pc = JSON.parse(sessionStorage.getItem('nc') || '{}').meta.pc; } catch (e) {}
          return String(pc || localStorage.getItem('mypin') || '') || null;
        }""")
    except Exception:
        return None


def open_product(page, url: str) -> Optional[str]:
    """Open a product page and bring its delivery section into view.
    Returns a problem description, or None when the page is usable."""
    resp = page.goto(url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    if resp is not None and resp.status in (403, 429, 503):
        return f"refused by Flipkart (HTTP {resp.status})"
    if resp is not None and resp.status == 404:
        return "product page not found (404)"
    heading = page.get_by_text(DELIVERY_HEADINGS)
    error = page.get_by_text(ERROR_PAGE)
    try:
        heading.or_(error).first.wait_for(state="attached", timeout=15000)
    except Exception:
        pass                       # e.g. sold-out pages have no delivery section
    if error.count():
        code = re.search(r"\bE\d{3}\b", page.inner_text("body")[:2000])
        return f"Flipkart error page ({code.group(0) if code else 'Something went wrong'})"
    try:
        heading.first.scroll_into_view_if_needed(timeout=5000)
    except Exception:
        pass
    page.wait_for_timeout(1500)
    return None


def set_location_by_service(page, city: str, pincode: str) -> str:
    """Send the pincode to Flipkart's location service. '' = accepted, else what went wrong."""
    lat, lng = COORDS.get(pincode[:3], DEFAULT_COORDS)
    payload = {"geoLocation": {"latitude": lat, "longitude": lng},
               "addressInfo": {"addressLine1": pincode, "city": city, "state": "", "pincode": pincode},
               "redirectionUrl": "", "marketplace": "FLIPKART"}
    answers = []
    for host in LOCATION_HOSTS:
        status, text = page.evaluate(LOCATION_JS, [host, payload, LOCATION_USER_AGENT])
        if status == 200:
            return ""
        answers.append(f"HTTP {status}" if status else text[:60])
    return "location service: " + ", ".join(answers)


def set_location(page, city: str, pincode: str, urls: List[str]) -> bool:
    """Set the session's delivery pincode, starting from the first product page that works (a page
    can be Flipkart's error page): location service first, then the page's own location sheet."""
    url = urls[0]
    for attempt in range(1, LOCATION_TRIES + 1):
        step = "open product page"
        try:
            problem = None
            for url in urls:                     # first product page that loads properly
                problem = open_product(page, url)
                if not problem and page.get_by_text(DELIVERY_HEADINGS).count():
                    break
                problem = problem or "no delivery section"
            if problem:
                log(f"  [{pincode}] location attempt {attempt}: no product page usable ({problem})")
                page.wait_for_timeout(5000 * attempt)
                continue
            step = "location service"
            refused = set_location_by_service(page, city, pincode)
            if not refused:
                open_product(page, url)
                shown = page_pincode(page)
                if shown == pincode:
                    return True
                refused = f"accepted, but the page shows {shown or 'no pincode'}"
            log(f"  [{pincode}] location attempt {attempt}: {refused} - trying the location sheet")
            step = "find 'Select delivery location'"
            link = page.get_by_text(re.compile(r"^\s*(Select delivery location|Change)\s*$")).first
            link.wait_for(state="attached", timeout=15000)
            step = "pincode box"
            box = page.get_by_placeholder(re.compile("pin code", re.I)).first
            # a click made before the page has finished starting up opens nothing: click again
            for _ in range(4):
                link.scroll_into_view_if_needed(timeout=5000)
                page.wait_for_timeout(700)
                link.click()
                try:
                    box.wait_for(state="visible", timeout=5000)
                    break
                except Exception:
                    continue
            box.wait_for(state="visible", timeout=5000)
            box.fill(pincode)
            step = "pincode suggestion"
            option = page.get_by_text(re.compile(rf"\b{pincode}\b")).first
            option.wait_for(state="visible", timeout=15000)
            page.wait_for_timeout(800)
            option.click()
            # map page: "Confirm" (sometimes after "Try Again" when the map is slow)
            step = "map 'Confirm'"
            confirm = page.get_by_text(re.compile(r"^\s*Confirm\s*$"))
            retry = page.get_by_text(re.compile(r"^\s*Try Again\s*$", re.I))
            for _ in range(4):
                confirm.or_(retry).first.wait_for(state="visible", timeout=20000)
                if retry.count() and retry.first.is_visible():
                    retry.first.click()
                    page.wait_for_timeout(2500)
                    continue
                confirm.first.click()
                break
            step = "back to product page"
            page.wait_for_url(re.compile(r"/p/itm"), timeout=30000)
            open_product(page, url)
            if page_pincode(page) == pincode:
                return True
            log(f"  [{pincode}] location attempt {attempt}: page still shows pincode {page_pincode(page)}")
        except Exception as e:
            log(f"  [{pincode}] location attempt {attempt} failed at {step}: {str(e).splitlines()[0][:80]}")
            if os.getenv("FK_DEBUG_SHOTS"):
                page.screenshot(path=str(SCRIPT_DIR / f"fk_debug_{pincode}_{attempt}.png"))
        page.wait_for_timeout(3000 * attempt)
    return False


def check_product(page, url: str, pincode: str) -> str:
    """'Yes' / 'No', or a description of why it could not be decided."""
    try:
        problem = open_product(page, url)
        if problem and problem.startswith("Flipkart error page"):
            page.wait_for_timeout(4000)              # one more try, as the page's own "Retry"
            problem = open_product(page, url)
        if problem:
            return problem
        shown = page_pincode(page)
        if shown != pincode:
            return f"pincode not applied (page shows {shown or 'none'})"
        body = page.inner_text("body")
        if REFUSED.search(body[:3000]):
            return "refused by Flipkart (robot check page)"
        section = delivery_section(body)
        if NOT_DELIVERABLE.search(section):
            return "No"
        if re.search(r"\bdelivery by\b", section, re.I):
            return "Yes"
        if SOLD_OUT.search(body):
            return "No"
        if not section:
            return "no delivery section on the page"
        return "unknown: " + " ".join(section.split())[:80]
    except Exception as e:
        return f"page failed: {str(e).splitlines()[0][:80]}"


def crawl_city(city: str, pincode: str, products: List[Product], location_urls: List[str],
               results: Dict, total: int, counter: List[int]) -> None:
    """Check `products` at one pincode. `location_urls`: product pages usable to set the pincode."""
    t0 = time.time()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not HEADED)
        context = browser.new_context(locale="en-IN", timezone_id="Asia/Kolkata",
                                      viewport={"width": 1366, "height": 900})
        page = context.new_page()
        ok = set_location(page, city, pincode, location_urls)
        log(f"[{city}] pincode {pincode} {'set' if ok else 'COULD NOT be set'} ({time.time() - t0:.0f}s)")
        for prod in products:
            t1 = time.time()
            res = check_product(page, prod.url, pincode) if ok else "pincode could not be set"
            results[(prod.model, pincode)] = res
            with print_lock:
                counter[0] += 1
                n = counter[0]
            log(f"[{city}] [{n}/{total}] {prod.model} -> {res} ({time.time() - t1:.1f}s)")
        context.close()
        browser.close()
    log(f"[{city}] done in {time.time() - t0:.0f}s")


def sheet_value(res: Optional[str]) -> str:
    return res if res in ("Yes", "No") else "Check"


def run_checks(jobs: List[Tuple[str, str, List[Product]]], location_urls: List[str], results: Dict,
               workers: int) -> None:
    """Check each (city, pincode, products) job in its own browser session."""
    total, counter = sum(len(prods) for _, _, prods in jobs), [0]
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(crawl_city, c, pin, prods, location_urls, results, total, counter): c for c, pin, prods in jobs}
        for fut in as_completed(futs):
            try:
                fut.result()
            except Exception as e:
                log(f"[{futs[fut]}] crashed: {e}")


# --------------------------------------------------------------------------- sheet block
def build_block(start_row: int, date_str: str, products: List[Product], cities: List[Tuple[str, str]],
                results: Dict) -> Tuple[List[List[Any]], List[int]]:
    """Rows of one day block (A .. Z) and the 1-based rows of its group lines."""
    n = len(cities)
    first, last_city = col_letter(FIRST_CITY_COL), col_letter(FIRST_CITY_COL + n - 1)
    width = FIRST_CITY_COL - 1 + n + 3                       # .. rate, 'FK TOTAL', total rate
    label_idx = FIRST_CITY_COL - 1 + n - 2
    rate_idx = FIRST_CITY_COL - 1 + n
    groups: List[Tuple[str, List[Product]]] = []
    for p in products:
        if not groups or groups[-1][0] != p.group:
            groups.append((p.group, []))
        groups[-1][1].append(p)

    rows, group_rows, model_rows = [], [], []
    r = start_row
    for gi, (label, prods) in enumerate(groups):
        g_first = r
        for pi, p in enumerate(prods):
            vals = [sheet_value(results.get((p.model, pin))) for _, pin in cities]
            row = [date_str, p.url, p.model] + vals + [f'=COUNTIF({first}{r}:{last_city}{r},"Yes")/{n}', "", ""]
            if gi == len(groups) - 1 and pi == min(2, len(prods) - 1):
                row[rate_idx + 1] = "FK TOTAL"
                row[rate_idx + 2] = ("=COUNTIF({0}{1}:{2}{3},\"Yes\")/{4}"
                                     .format(first, start_row, last_city, start_row + len(products) + len(groups) - 2,
                                             len(products) * n))
            rows.append(row)
            model_rows.append(r)
            r += 1
        summary = [date_str if gi == 0 else ""] + [""] * (width - 1)
        summary[label_idx] = label
        summary[rate_idx] = f'=COUNTIF({first}{g_first}:{last_city}{r - 1},"Yes")/{len(prods) * n}'
        rows.append(summary)
        group_rows.append(r)
        r += 1
    return rows, group_rows


def write_google_sheet(ws, sh, values: List[List[str]], date_str: str, products, cities, results) -> None:
    """Append today's block (or overwrite it when it already exists)."""
    n = len(cities)
    col_a = [row[0].strip() if row else "" for row in values]
    last_row = max((i + 1 for i, row in enumerate(values) if any(str(v).strip() for v in row)), default=2)

    existing = next((i + 1 for i in range(len(col_a) - 1, 1, -1) if col_a[i] == date_str), None)
    if existing:
        start_row = existing
        while start_row - 1 > 2 and col_a[start_row - 2] == date_str:
            start_row -= 1
        sep_row = None
        log(f"[GSheet] Block for '{date_str}' already exists at row {start_row} - overwriting it")
    else:
        sep_row, start_row = last_row + 1, last_row + 2
        log(f"[GSheet] Appending block for '{date_str}' at row {start_row}")

    rows, group_rows = build_block(start_row, date_str, products, cities, results)
    end_row = start_row + len(rows) - 1
    if end_row > ws.row_count:
        ws.add_rows(end_row - ws.row_count + 100)
    last_col = col_letter(len(rows[0]))
    ws.update(range_name=f"A{start_row}:{last_col}{end_row}", values=rows, value_input_option="USER_ENTERED")
    log(f"[GSheet] Wrote {len(rows)} rows to '{WS_NAME}' A{start_row}:{last_col}{end_row}")

    rate_col0 = FIRST_CITY_COL - 1 + n                     # 0-based column of the rate
    line = {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}}
    reqs = [
        {"repeatCell": {
            "range": {"sheetId": ws.id, "startRowIndex": start_row - 1, "endRowIndex": end_row,
                      "startColumnIndex": 0, "endColumnIndex": rate_col0 + 3},
            "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER", "backgroundColor":
                                           {"red": 1, "green": 1, "blue": 1}}},
            "fields": "userEnteredFormat(horizontalAlignment,backgroundColor)"}},
        {"repeatCell": {
            "range": {"sheetId": ws.id, "startRowIndex": start_row - 1, "endRowIndex": end_row,
                      "startColumnIndex": rate_col0, "endColumnIndex": rate_col0 + 3},
            "cell": {"userEnteredFormat": {"numberFormat": {"type": "PERCENT", "pattern": "0.00%"}}},
            "fields": "userEnteredFormat.numberFormat"}},
        {"updateBorders": {
            "range": {"sheetId": ws.id, "startRowIndex": start_row - 1, "endRowIndex": end_row,
                      "startColumnIndex": 0, "endColumnIndex": rate_col0 + 1},
            "top": line, "bottom": line, "left": line, "right": line,
            "innerHorizontal": line, "innerVertical": line}},
    ]
    if sep_row:
        reqs.append({"repeatCell": {
            "range": {"sheetId": ws.id, "startRowIndex": sep_row - 1, "endRowIndex": sep_row},
            "cell": {"userEnteredFormat": {"backgroundColor": BLUE}},
            "fields": "userEnteredFormat.backgroundColor"}})
    try:
        sh.batch_update({"requests": reqs})
    except Exception as e:
        log(f"[GSheet] Note on formatting: {e}")


def write_excel(wb, ws, cities, products, results) -> None:
    """No Google credentials: put today's answers into the 'FlipKart' sheet of the workbook."""
    col_of = {str(int(float(ws.cell(2, c).value))): c for c in range(3, ws.max_column + 1)
              if ws.cell(2, c).value and str(ws.cell(2, c).value).replace(".0", "").isdigit()}
    row_of = {str(ws.cell(r, 1).value).strip(): r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}
    for (model, pin), res in results.items():
        if model in row_of and pin in col_of:
            ws.cell(row_of[model], col_of[pin], res)
    wb.save(EXCEL_PATH)
    log(f"Results written to {EXCEL_PATH.name} ('{EXCEL_SHEET}')")


# --------------------------------------------------------------------------- main
def main() -> None:
    ist = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=5, minutes=30)))
    date_str = os.getenv("CUSTOM_DATE", "").strip() or f"{ist.day}-{ist:%B}"

    gc = get_gspread_client()
    sheet_id = os.getenv("GSHEET_SPREADSHEET_ID") or os.getenv("GDRIVE_FILE_ID")
    ws = sh = values = wb = xws = None
    if gc and sheet_id:
        sh = gc.open_by_key(sheet_id)
        ws = sh.worksheet(WS_NAME)
        values = ws.get_all_values()
        cities, products = layout_from_sheet(values)
        log(f"Layout from Google Sheet '{WS_NAME}'")
    else:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        xws = wb[EXCEL_SHEET]
        cities, products = layout_from_excel(xws)
        log(f"No Google credentials / GSHEET_SPREADSHEET_ID: layout from {EXCEL_PATH.name} ('{EXCEL_SHEET}')")

    test_limit, city_limit = os.getenv("TEST_LIMIT", ""), os.getenv("CITY_LIMIT", "")
    if test_limit.isdigit() and int(test_limit) > 0:
        products = products[:int(test_limit)]
    if city_limit.isdigit() and int(city_limit) > 0:
        cities = cities[:int(city_limit)]
    if not products or not cities:
        raise SystemExit("No models or no pincodes to check.")

    total = len(products) * len(cities)
    log(f"Date: {date_str} | models: {len(products)} | pincodes: {len(cities)} | checks: {total} "
        f"| {MAX_PARALLEL_CITIES} sessions in parallel")
    for city, pin in cities:
        log(f"   - {city}: {pin}")

    results: Dict[Tuple[str, str], str] = {}
    t0 = time.time()
    run_checks([(c, pin, products) for c, pin in cities], [p.url for p in products], results,
               MAX_PARALLEL_CITIES)
    for rnd in range(1, RECHECK_ROUNDS + 1):
        # a model without an answer at every pincode has a dead link: checking again does not help
        alive = [p for p in products
                 if any(sheet_value(results.get((p.model, pin))) != "Check" for _, pin in cities)] or products
        jobs = [(c, pin, [p for p in alive if sheet_value(results.get((p.model, pin))) == "Check"])
                for c, pin in cities]
        jobs = [j for j in jobs if j[2]]
        if not jobs:
            break
        log(f"Recheck round {rnd}: {sum(len(j[2]) for j in jobs)} checks without an answer in {len(jobs)} pincodes")
        time.sleep(20 * rnd)
        run_checks(jobs, [p.url for p in alive], results, 2)
    elapsed = time.time() - t0

    counts = {"Yes": 0, "No": 0, "Check": 0}
    for res in results.values():
        counts[sheet_value(res)] += 1
    counts["Check"] += total - len(results)
    problems = sorted({r[:70] for r in results.values() if sheet_value(r) == "Check"})
    log("=" * 60)
    log(f"Done in {elapsed / 60:.1f} min | Yes={counts['Yes']} No={counts['No']} Check={counts['Check']} "
        f"of {total} checks (Check = no answer, not counted as Yes)")
    for p in problems[:10]:
        log(f"   Check reason: {p}")
    if total:
        log(f"FK in-stock rate (all models, all pincodes): {counts['Yes'] / total:.1%}")
    if os.getenv("GITHUB_ACTIONS") == "true":
        print(f"::notice title=FK stock results::Yes={counts['Yes']} No={counts['No']} "
              f"Check={counts['Check']} of {total} checks ({elapsed / 60:.1f} min)")
        if problems:
            print(f"::warning title=Check reasons::{' | '.join(problems[:8])}")

    if counts["Check"] > total * MAX_CHECK_SHARE:
        raise SystemExit(f"{counts['Check']} of {total} checks have no answer - Flipkart is probably refusing "
                         f"this machine. Nothing was written.")
    if DRY_RUN:
        log("DRY_RUN: nothing written.")
        return
    if ws is not None:
        write_google_sheet(ws, sh, values, date_str, products, cities, results)
    else:
        write_excel(wb, xws, cities, products, results)


if __name__ == "__main__":
    main()

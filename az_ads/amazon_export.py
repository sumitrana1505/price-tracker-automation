"""
Downloads the Amazon Ads  Campaign manager > Products  export for one day.

Login is NOT done here. It re-uses the cookies saved by save_login.py:
  * locally : amazon_state.json
  * GitHub  : secret AMAZON_ADS_STORAGE_STATE (base64 of that file)
If Amazon no longer accepts the cookies the run stops with LoginExpired -
run save_login.py again and update the secret.
"""
import base64
import json
import os
import re
from datetime import date
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
STATE_FILE = HERE / "amazon_state.json"
OUT = HERE / "out"
PRODUCTS = "https://advertising.amazon.in/cm/products"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")


class LoginExpired(RuntimeError):
    pass


def load_state():
    raw = os.environ.get("AMAZON_ADS_STORAGE_STATE", "").strip()
    if raw:
        try:
            if not raw.startswith("{"):
                raw = base64.b64decode("".join(raw.split())).decode("utf-8")
            state = json.loads(raw)
            assert state.get("cookies")
            return state
        except Exception:
            raise LoginExpired("The AMAZON_ADS_STORAGE_STATE secret is not valid - paste the WHOLE "
                               "content of amazon_state.b64.txt into it, nothing else.")
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    if os.environ.get("GITHUB_ACTIONS"):
        raise LoginExpired("The AMAZON_ADS_STORAGE_STATE secret is missing or empty in this repository "
                           "(Settings > Secrets and variables > Actions > Repository secrets).")
    raise LoginExpired("No saved Amazon login. Run:  python save_login.py")


def _check_signed_in(page):
    if "/ap/signin" in page.url or "/ap/mfa" in page.url or "/ap/cvf" in page.url:
        raise LoginExpired("Amazon asked for sign-in / OTP - saved cookies are no longer accepted. "
                           "Run save_login.py again and update the AMAZON_ADS_STORAGE_STATE secret.")
    if "validateCaptcha" in page.url or page.locator("form[action*='validateCaptcha']").count():
        raise LoginExpired("Amazon showed a CAPTCHA to this machine - cannot continue automatically.")


def _open_products(page, products_url, log):
    # The side-menu "Products" entry is just this URL: /cm/products?entityId=<account>
    m = re.search(r"entityId=[^&#]+", products_url or "")
    url = PRODUCTS + ("?" + m.group(0) if m else "")
    page.goto(url, wait_until="domcontentloaded", timeout=90_000)
    date_btn = page.locator("[id='products_view:products_view:dateRangeFilter:openContainer']")
    export = page.locator("[id='products_view:products_view:export']")
    try:
        date_btn.wait_for(state="visible", timeout=90_000)
    except PWTimeout:
        _check_signed_in(page)
        raise RuntimeError("Products page did not load (date-range button not found). "
                           "See out/failure.png - Amazon may have changed the page.")
    _check_signed_in(page)
    export.wait_for(state="visible", timeout=60_000)
    return date_btn, export


_MONTHS = {m.lower(): i for i, m in enumerate(
    ["january", "february", "march", "april", "may", "june", "july",
     "august", "september", "october", "november", "december"], 1)}
_MON = r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?"
_ORD = r"(?:st|nd|rd|th)?"


def label_date(label: str):
    """The calendar day an aria-label names, in any of the usual wordings, else None.
    'Thursday, December 17, 2026' / 'Choose Thursday, December 17th, 2026' /
    'Thursday, 17 December 2026' / 'Dec 17, 2026. Not available' / '2026-12-17'"""
    s = (label or "").lower()
    for rx, order in ((rf"\b{_MON}\s+(\d{{1,2}}){_ORD},?\s+(\d{{4}})\b", "mdy"),
                      (rf"\b(\d{{1,2}}){_ORD}\s+(?:of\s+)?{_MON},?\s+(\d{{4}})\b", "dmy"),
                      (r"\b(\d{4})-(\d{2})-(\d{2})\b", "ymd")):
        m = re.search(rx, s)
        if not m:
            continue
        try:
            if order == "ymd":
                return date(int(m[1]), int(m[2]), int(m[3]))
            mon, d, y = (m[1], m[2], m[3]) if order == "mdy" else (m[2], m[1], m[3])
            month = next(v for k, v in _MONTHS.items() if k.startswith(mon[:3]))
            return date(int(y), month, int(d))
        except (ValueError, StopIteration):
            continue
    return None


def button_day(text: str):
    """The single day the date-range button shows, or None when it shows a range or nothing."""
    s = re.sub(r"^[^:]*:\s*", "", re.sub(r"\s+", " ", text or "")).strip()
    if re.search(r"[-–—]|\bto\b", s, re.I) or len(re.findall(r"\d{4}", s)) != 1:
        return None
    d = label_date(s)
    # every number in the text must belong to that one date (no "1 12 Nov 2026" style ranges)
    if d and sorted(int(n) for n in re.findall(r"\d+", s)) == sorted([d.day, d.year]):
        return d
    return None


# visible aria-labelled things inside a calendar grid (not the date-range button itself)
_CAL_LABELS_JS = """() => Array.from(document.querySelectorAll(
      'td[aria-label], [role=gridcell][aria-label], table [aria-label], [role=grid] [aria-label]'))
  .filter(e => { const r = e.getBoundingClientRect(), cs = getComputedStyle(e);
                 return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none'; })
  .filter(e => !e.closest('[id$="dateRangeFilter:openContainer"]'))
  .map(e => [e.getAttribute('aria-label'), e.getAttribute('aria-disabled') || ''])"""


def _find_day_cell(page, day: date, want: str):
    """Locate the day's cell in the open date picker, paging months as needed."""
    labels = []
    for _ in range(14):
        page.wait_for_timeout(700)
        labels = page.evaluate(_CAL_LABELS_JS)
        dated = [(label_date(lbl), lbl, dis) for lbl, dis in labels]
        dated = [x for x in dated if x[0]]
        hit = next((x for x in dated if x[0] == day), None)
        if hit:
            _, lbl, dis = hit
            if "not available" in lbl.lower() or dis == "true":
                raise RuntimeError(f"Amazon's calendar does not allow {want}")
            return page.locator(f"[aria-label={json.dumps(lbl)}]:visible").first
        if not dated:
            break
        go = "previous" if min(x[0] for x in dated) > day else "next"
        btn = page.locator(f"[aria-label*='{go} month' i]:visible, [aria-label*='{go}' i][class*='nav' i]:visible").first
        if not btn.count():
            break
        btn.click(timeout=10_000)
    sample = "; ".join(lbl for lbl, _ in labels[:4]) or "none"
    raise RuntimeError(f"Day {want} not found in Amazon's date picker "
                       f"({len(labels)} calendar labels seen, e.g. {sample[:160]})")


def _set_date(page, date_btn, day: date, log):
    """Pick a single day in the date-range picker and confirm the button shows it."""
    want = f"{day:%b} {day.day}, {day.year}"                     # Nov 12, 2026
    shown = lambda: re.sub(r"\s+", " ", date_btn.inner_text())
    # exactly one day: "Date range: Nov 12, 2026" or "Date range: 12 Nov 2026";
    # a range such as "Nov 1 - Nov 12, 2026" / "1 Nov 2026 - 12 Nov 2026" must NOT pass
    single = lambda: button_day(shown()) == day
    if single():
        log(f"Date range already: {shown()}")
        return
    date_btn.click()
    cell = _find_day_cell(page, day, want)
    cell.click(timeout=15_000)          # one click = start and end on the same day
    page.wait_for_timeout(700)
    page.locator("button", has_text=re.compile(r"^\s*Apply\s*$")).first.click(timeout=15_000)
    for _ in range(20):                        # the table reloads after Apply
        page.wait_for_timeout(500)
        if single():
            break
    if not single():
        raise RuntimeError(f"Date range shows '{shown()}' but '{want}' was expected - "
                           "not exporting the wrong day")
    log(f"Date range set: {shown()}")


def download_products(day: date, headless=True, log=print) -> Path:
    OUT.mkdir(exist_ok=True)
    state = load_state()
    products_url = state.pop("products_url", "") or os.environ.get("AMAZON_ADS_PRODUCTS_URL", "")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless,
                                    args=["--disable-blink-features=AutomationControlled"])
        ctx = browser.new_context(storage_state=state, accept_downloads=True, user_agent=UA,
                                  locale="en-IN", timezone_id="Asia/Kolkata",
                                  viewport={"width": 1680, "height": 950})
        page = ctx.new_page()
        try:
            date_btn, export = _open_products(page, products_url, log)
            _set_date(page, date_btn, day, log)
            page.wait_for_timeout(5000)                    # let the table finish reloading
            with page.expect_download(timeout=120_000) as dl:
                export.click()
            suffix = Path(dl.value.suggested_filename).suffix or ".csv"
            dest = OUT / f"products_{day.isoformat()}{suffix}"
            dl.value.save_as(dest)
            log(f"Export saved: {dest.name}")
            return dest
        except Exception:
            try:                                   # evidence for the failed run (kept as artifact)
                page.screenshot(path=str(OUT / "failure.png"), full_page=False)
                (OUT / "failure_url.txt").write_text(page.url.split("?")[0], encoding="utf-8")
            except Exception:
                pass
            raise
        finally:
            ctx.close()
            browser.close()

"""
Scraper Module for Flipkart and Amazon India Product Pages
Extracts: Price, Bank Offers / Cashback, Coupons, Ratings, and Ratings Count.
"""

import copy
import json
import logging
import os
import random
import re
import sys
import time
from dataclasses import asdict, dataclass
from datetime import datetime, timedelta, timezone
from typing import Optional, Tuple, List, Dict, Any, Union

from bs4 import BeautifulSoup

try:
    from curl_cffi import requests as curl_requests
except ImportError:
    curl_requests = None

import requests

from config import (
    DEFAULT_PINCODE,
    AMAZON_PINCODES,
    REQUEST_TIMEOUT,
    DELAY_MIN,
    DELAY_MAX,
    MAX_RETRIES,
)

logger = logging.getLogger("PriceTrackerScraper")


@dataclass
class ProductScrapedData:
    """Structured data returned for a product page"""
    model: str = ""
    channel: str = ""
    url: str = ""
    in_stock: bool = True
    price: Optional[Any] = None  # int or "OOS"
    bank_offer: Optional[int] = None
    coupon: Optional[int] = 0
    rating: Optional[float] = None
    rating_count: Optional[int] = None
    error_msg: str = ""
    fetch_error: bool = False  # True = could not be fetched (blocked/timeout), NOT a confirmed OOS
    ncemi: Optional[str] = None  # longest No Cost EMI tenure: "0m" / "3m" / "6m" / ...; None = unknown


# ─────────────────────────────────────────────────────────────
# Helper Utilities
# ─────────────────────────────────────────────────────────────

def clean_digits(val: Any) -> Optional[int]:
    """Extract clean integer from text or number"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(round(val))
    text = str(val).replace("₹", "").replace(",", "").strip()
    match = re.search(r'\d+', text)
    if match:
        try:
            return int(match.group(0))
        except ValueError:
            return None
    return None


def clean_float(val: Any) -> Optional[float]:
    """Extract float from text (e.g. '4.2 out of 5' -> 4.2)"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val).strip()
    match = re.search(r'\d+\.?\d*', text)
    if match:
        try:
            return float(match.group(0))
        except ValueError:
            return None
    return None


def normalize_amazon_url(url: str) -> str:
    """Cleans and canonicalizes Amazon product URLs, repairing malformed hostnames and extracting ASIN"""
    if not url:
        return ""
    raw_url = str(url).strip()
    if raw_url and "://" not in raw_url:
        raw_url = "https://" + raw_url

    # Fix broken hostnames from Excel replacements (e.g. amazon.iNonecer -> amazon.in)
    if "amazon.in" not in raw_url and "amazon" in raw_url:
        raw_url = re.sub(r'https?://(?:www\.)?amazon\.[a-zA-Z0-9_\.-]+', 'https://www.amazon.in', raw_url)

    # Extract canonical product URL if ASIN is present
    asin_m = re.search(r'/(?:dp|gp/product)/([A-Z0-9]{10})', raw_url)
    if asin_m:
        return f"https://www.amazon.in/dp/{asin_m.group(1)}?th=1&psc=1"

    return raw_url


# ─────────────────────────────────────────────────────────────
# Flipkart Scraper
# ─────────────────────────────────────────────────────────────

class FlipkartScraper:
    """High-reliability scraper for Flipkart product pages"""

    HEADERS = {
        'User-Agent': (
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
            'AppleWebKit/537.36 (KHTML, like Gecko) '
            'Chrome/124.0.0.0 Safari/537.36'
        ),
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
        'Accept-Language': 'en-IN,en;q=0.9',
    }

    # A product page is asked for in up to three ways, in this order, until one gives a page
    # with product data:
    #   "www"     - the normal desktop page (curl_cffi, Chrome fingerprint)
    #   "dl"      - the same page via Flipkart's dl.flipkart.com host, as an Android browser
    #   "browser" - a real headless Chromium (Playwright), when it is installed
    # Flipkart sometimes refuses every request from GitHub's servers (HTTP 429 on all products,
    # e.g. 18 Dec): a way that has failed on the first BREAKER_AFTER products it was tried on,
    # without a single success, is switched off for the rest of the run, so a blocked day does
    # not make the run take long. Every product still gets exactly one pass.
    # FLIPKART_PROXY (optional, e.g. http://user:pass@host:port - an Indian proxy) sends every
    # Flipkart request through that proxy: the dependable fix when GitHub's IPs are blocked.
    METHODS = ("www", "dl", "browser")
    BREAKER_AFTER = 6
    BROWSER_TIMEOUT_MS = 45000

    def __init__(self, pincode: str = DEFAULT_PINCODE):
        self.pincode = pincode
        self._cache: Dict[str, ProductScrapedData] = {}
        self.proxy = os.getenv("FLIPKART_PROXY", "").strip() or None
        self._stats = {m: [0, 0] for m in self.METHODS}     # method -> [ok, failed]
        self._disabled: Dict[str, str] = {}                  # method -> why it was switched off
        self._dl_session = None
        self._pw = self._browser = self._page = None
        # FLIPKART_SAVED (optional file path): today's good readings are kept there, so a later
        # run of the same day can still use them when Flipkart refuses it (see prefetch).
        self.saved_path = os.getenv("FLIPKART_SAVED", "").strip() or None
        self.from_saved: Dict[str, str] = {}                 # url -> time (IST) it was read today
        self._new_session()

    def _new_session(self):
        if curl_requests:
            self.session = curl_requests.Session(impersonate="chrome120")
        else:
            self.session = requests.Session()
            self.session.headers.update(self.HEADERS)
        if self.proxy:
            self.session.proxies = {"http": self.proxy, "https": self.proxy}

    # ---- the ways of fetching a page; each returns (HTTP status or None, page text or "", error)

    @staticmethod
    def _clean_url(url: str) -> str:
        """Product URL without the search-tracking parameters (keeps pid / lid)."""
        from urllib.parse import urlparse, parse_qs, urlencode
        p = urlparse(url)
        q = parse_qs(p.query)
        keep = {k: q[k][0] for k in ("pid", "lid", "marketplace") if k in q}
        return f"https://www.flipkart.com{p.path}" + (f"?{urlencode(keep)}" if keep else "")

    def _get_www(self, url: str) -> Tuple[Optional[int], str, str]:
        if curl_requests:
            resp = self.session.get(url, headers=self.HEADERS, timeout=REQUEST_TIMEOUT, impersonate="chrome120")
        else:
            resp = self.session.get(url, headers=self.HEADERS, timeout=REQUEST_TIMEOUT)
        return resp.status_code, resp.text if resp.status_code == 200 else "", ""

    def _get_dl(self, url: str) -> Tuple[Optional[int], str, str]:
        if not curl_requests:
            return None, "", "curl_cffi not installed"
        if self._dl_session is None:
            self._dl_session = curl_requests.Session(impersonate="chrome131_android")
            if self.proxy:
                self._dl_session.proxies = {"http": self.proxy, "https": self.proxy}
        dl_url = self._clean_url(url).replace("https://www.flipkart.com/", "https://dl.flipkart.com/dl/", 1)
        resp = self._dl_session.get(dl_url, headers={"Accept-Language": "en-IN,en;q=0.9"},
                                    timeout=REQUEST_TIMEOUT)
        return resp.status_code, resp.text if resp.status_code == 200 else "", ""

    def _get_browser(self, url: str) -> Tuple[Optional[int], str, str]:
        if self._page is None:
            try:
                from playwright.sync_api import sync_playwright
            except ImportError:
                return None, "", "playwright not installed"
            self._pw = sync_playwright().start()
            launch = {"headless": True, "args": ["--disable-blink-features=AutomationControlled"]}
            if self.proxy:
                launch["proxy"] = {"server": self.proxy}
            try:
                self._browser = self._pw.chromium.launch(**launch)
            except Exception as e:          # browser not downloaded (playwright install chromium)
                self.close()
                return None, "", f"no browser ({type(e).__name__})"
            ctx = self._browser.new_context(locale="en-IN", viewport={"width": 1366, "height": 900})
            ctx.route("**/*", lambda route: route.abort()
                      if route.request.resource_type in ("image", "media", "font") else route.continue_())
            self._page = ctx.new_page()
        resp = self._page.goto(self._clean_url(url), wait_until="domcontentloaded",
                               timeout=self.BROWSER_TIMEOUT_MS)
        if resp is None:
            return None, "", "no response"
        # the HTML exactly as served (holds window.__INITIAL_STATE__); fall back to the DOM
        try:
            text = resp.text()
        except Exception:
            text = self._page.content()
        return resp.status, text if resp.status == 200 else "", ""

    def close(self) -> None:
        """Shuts the headless browser down, if one was started."""
        for obj, how in ((self._browser, "close"), (self._pw, "stop")):
            try:
                if obj is not None:
                    getattr(obj, how)()
            except Exception:
                pass
        self._pw = self._browser = self._page = None

    def _method_failed(self, method: str, why: str) -> None:
        ok, failed = self._stats[method]
        self._stats[method][1] = failed + 1
        if ok == 0 and failed + 1 >= self.BREAKER_AFTER and method not in self._disabled:
            self._disabled[method] = why
            logger.warning(f"[Flipkart] '{method}' failed on the first {failed + 1} products ({why}) - "
                           f"not using it for the rest of this run.")
            if method == "browser":
                self.close()

    def method_summary(self) -> str:
        parts = []
        for m in self.METHODS:
            ok, failed = self._stats[m]
            if ok or failed:
                parts.append(f"{m} {ok} ok/{failed} failed" + (" (switched off)" if m in self._disabled else ""))
        return ", ".join(parts) or "nothing fetched"

    def scrape(self, url: str, model: str = "") -> ProductScrapedData:
        """Result for one product: from prefetch() when it was fetched there, else fetched now."""
        cached = self._cache.get(url)
        if cached is not None:
            data = copy.copy(cached)
            data.model = model
            return data
        return self._scrape_live(url, model)

    # ---- today's good readings, kept between runs of the same day

    @staticmethod
    def _now_ist() -> datetime:
        return datetime.now(timezone(timedelta(hours=5, minutes=30)))

    def _load_saved(self) -> Dict[str, Any]:
        """{clean url: {"at": "14:20", "data": {...}}} read earlier today; {} if none."""
        if not self.saved_path or not os.path.exists(self.saved_path):
            return {}
        try:
            with open(self.saved_path, encoding="utf-8") as f:
                saved = json.load(f)
            if saved.get("date") == f"{self._now_ist():%Y-%m-%d}":     # never another day's price
                return dict(saved["items"])
        except Exception as e:
            logger.warning(f"[Flipkart] Could not read {self.saved_path}: {e}")
        return {}

    def _use_and_save(self, urls: List[str]) -> None:
        """Products refused now get the reading from earlier today, if there is one; then every
        good reading of this run is added to the saved ones."""
        if not self.saved_path:
            return
        items = self._load_saved()
        now = f"{self._now_ist():%H:%M}"
        for u in urls:
            key, data = self._clean_url(u), self._cache[u]
            if not data.fetch_error:
                items[key] = {"at": now, "data": asdict(data)}
            elif key in items:
                try:
                    self._cache[u] = ProductScrapedData(**{**items[key]["data"], "url": u})
                    self.from_saved[u] = items[key]["at"]
                except (KeyError, TypeError) as e:
                    logger.warning(f"[Flipkart] Unusable saved reading for {key}: {e}")
        try:
            with open(self.saved_path, "w", encoding="utf-8") as f:
                json.dump({"date": f"{self._now_ist():%Y-%m-%d}", "items": items}, f, ensure_ascii=False)
        except OSError as e:
            logger.warning(f"[Flipkart] Could not write {self.saved_path}: {e}")
        if self.from_saved:
            logger.warning(f"[Flipkart] {len(self.from_saved)} products refused now: "
                           f"using their readings from earlier today.")

    def prefetch(self, urls: List[str]) -> None:
        """
        Fetches all given Flipkart links up front, one by one, once each, and keeps the results
        for scrape(). A product that comes back with any error is not checked again; if an
        earlier run of the same day did read it, that reading is used.
        """
        todo = [u for u in dict.fromkeys(urls) if u and u not in self._cache]
        if not todo:
            return
        t0 = time.time()
        logger.info(f"[Flipkart] Fetching {len(todo)} products"
                    + (" through FLIPKART_PROXY" if self.proxy else "") + "...")
        try:
            for url in todo:
                self._cache[url] = self._scrape_live(url)
        finally:
            self.close()
        ok = sum(1 for u in todo if not self._cache[u].fetch_error)
        logger.info(f"[Flipkart] Fetched {ok} of {len(todo)} products in {time.time() - t0:.0f}s "
                    f"({self.method_summary()})")
        self._use_and_save(todo)

    def failure_report(self, urls: List[str]) -> Tuple[int, int, Dict[str, int]]:
        """(products, not fetched, {reason: count}) for the given links."""
        urls = [u for u in dict.fromkeys(urls) if u]
        reasons: Dict[str, int] = {}
        for u in urls:
            d = self._cache.get(u)
            if d is not None and d.fetch_error:
                reasons[d.error_msg or "unknown"] = reasons.get(d.error_msg or "unknown", 0) + 1
        return len(urls), sum(reasons.values()), reasons

    def _scrape_live(self, url: str, model: str = "") -> ProductScrapedData:
        data = ProductScrapedData(model=model, channel="Flipkart", url=url)
        
        # Jitter delay before request
        time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

        getters = {"www": self._get_www, "dl": self._get_dl, "browser": self._get_browser}
        errors: List[str] = []
        for method in self.METHODS:
            if method in self._disabled:
                continue
            try:
                status, text, err = getters[method](url)
            except Exception as e:
                status, text, err = None, "", type(e).__name__
                logger.warning(f"[Flipkart] {method}: request failed for {url}: {e}")
            if status == 404:
                self._stats[method][0] += 1           # Flipkart answered: the way works
                data.in_stock = False
                data.error_msg = "Product 404 Not Found"
                return data
            if status != 200:
                why = f"HTTP {status}" if status is not None else f"No response ({err or 'unknown'})"
                errors.append(f"{method}: {why}")
                self._method_failed(method, why)
                continue
            parsed = self._parse_page(text, url, copy.copy(data))
            if parsed.price is None and parsed.rating is None and parsed.in_stock:
                # page came back but holds no product data (block / captcha / error page)
                why = parsed.error_msg or "page had no product data"
                errors.append(f"{method}: {why}")
                self._method_failed(method, why)
                continue
            self._stats[method][0] += 1
            if method != "www":
                logger.info(f"[Flipkart] read via '{method}' ({'; '.join(errors) or 'www switched off'})")
            return parsed

        # Flipkart refused / never answered in every way: NOT an out-of-stock product.
        # The reason shown is the first way's (normally the plain page request); once every way
        # is switched off, it is the reason the first way was switched off for.
        data.in_stock = False
        data.fetch_error = True
        data.error_msg = (errors[0].split(": ", 1)[1] if errors else
                          next(iter(self._disabled.values()), "unknown error"))
        return data

    def _parse_page(self, page_text: str, url: str, data: ProductScrapedData) -> ProductScrapedData:

        # Extract __INITIAL_STATE__
        m = re.search(r'window\.__INITIAL_STATE__\s*=\s*(\{.*?\});\s*(?:</script>|\n)', page_text)
        if not m:
            m = re.search(r'window\.__INITIAL_STATE__\s*=\s*(\{.*?\});', page_text)
            
        if not m:
            logger.warning(f"[Flipkart] No __INITIAL_STATE__ found for {url}")
            data.error_msg = "Initial state not found"
            # Fallback to HTML parsing
            self._parse_flipkart_html_fallback(page_text, data)
            return data

        try:
            state_json = re.sub(r'\bundefined\b', 'null', m.group(1))
            state = json.loads(state_json)
        except Exception as e:
            logger.error(f"[Flipkart] JSON decode error: {e}")
            self._parse_flipkart_html_fallback(page_text, data)
            return data

        # 1. Price
        try:
            p_val = state['multiWidgetState']['pageDataResponse']['pageContext']['fdpEventTracking']['events']['psi']['ppd']['finalPrice']
            data.price = clean_digits(p_val)
        except Exception:
            pass

        slots = state.get('multiWidgetState', {}).get('widgetsData', {}).get('slots', [])
        
        # Check ATLAS_NEP_V2 for price fallback
        if data.price is None:
            for slot in slots:
                w = slot.get('slotData', {}).get('widget', {})
                if w.get('type') == 'ATLAS_NEP_V2':
                    nep_ctx_str = w.get('data', {}).get('nepContext')
                    if nep_ctx_str:
                        try:
                            nep_ctx = json.loads(nep_ctx_str) if isinstance(nep_ctx_str, str) else nep_ctx_str
                            if 'fktp' in nep_ctx and nep_ctx['fktp']:
                                data.price = clean_digits(nep_ctx['fktp'])
                                break
                            elif 'lp' in nep_ctx and nep_ctx['lp']:
                                data.price = clean_digits(nep_ctx['lp'])
                                break
                        except Exception:
                            pass

        # 2. Bank Offers
        max_bank_offer = 0
        for slot in slots:
            w = slot.get('slotData', {}).get('widget', {})
            if w.get('type') == 'ATLAS_NEP_V2':
                offers = w.get('data', {}).get('offers', [])
                for offer in offers:
                    for sum_rc in offer.get('value', {}).get('offerSummariesRC', []):
                        tracking = sum_rc.get('tracking', {})
                        label_key = tracking.get('metaInfoLabelKey')
                        content_type = tracking.get('contentType')
                        content_title = tracking.get('contentTitle')

                        # Target bank offer items
                        if (label_key == 'Bank offers' or 
                            content_type in ['OfferDetails:PBO', 'OfferDetails:Bank offers'] or 
                            content_title == 'Bank offers'):

                            grid = sum_rc.get('value', {}).get('bankOfferGrid', [])
                            for g in grid:
                                g_val = g.get('value', {})
                                d_text = g_val.get('discountedPriceText', '')
                                if 'off' in d_text.lower():
                                    amt = clean_digits(d_text)
                                    if amt and amt > max_bank_offer and amt < 100000:
                                        max_bank_offer = amt

                            meta_val = tracking.get('metaInfoLabelValue', '')
                            if 'off' in meta_val.lower():
                                meta_amt = clean_digits(meta_val)
                                if meta_amt and meta_amt > max_bank_offer and meta_amt < 100000:
                                    max_bank_offer = meta_amt

        if max_bank_offer > 0:
            data.bank_offer = max_bank_offer
        else:
            data.bank_offer = None

        # 2b. Longest No Cost EMI tenure
        months = flipkart_max_ncemi(slots)
        data.ncemi = f"{months}m" if months is not None else None

        # 3. Rating & Rating Count
        try:
            page_data = state.get("multiWidgetState", {}).get("pageDataResponse", {})
            pr = (page_data.get("pageContext", {})
                           .get("fdpEventTracking", {})
                           .get("events", {})
                           .get("psi", {})
                           .get("pr", {}))
            
            # Overall rating
            for key in ("overallRating", "rating", "averageRating"):
                val = pr.get(key)
                if val is not None:
                    data.rating = clean_float(val)
                    break

            # Ratings count
            for key in ("ratingsCount", "ratingCount"):
                val = pr.get(key)
                if val is not None:
                    data.rating_count = clean_digits(val)
                    break
        except Exception:
            pass

        # Check stock status
        try:
            availability = state.get('multiWidgetState', {}).get('pageDataResponse', {}).get('pageContext', {}).get('trackingDataV2', {}).get('productAvailability')
            if availability and 'out_of_stock' in str(availability).lower():
                data.in_stock = False
        except Exception:
            pass

        # A product that is not on sale ("Notify Me", sold out, coming soon) shows every price
        # as 0: that is an out-of-stock product, not a price of Rs.0.
        if not data.price:
            data.price = None
            if data.in_stock and re.search(r'Notify Me|Sold Out|Coming Soon|Currently Unavailable',
                                           page_text, re.I):
                data.in_stock = False
            elif data.in_stock and data.rating is not None:
                data.in_stock = False       # real product page (it has ratings) without a price

        return data

    def _parse_flipkart_html_fallback(self, html_text: str, data: ProductScrapedData):
        """HTML regex / BeautifulSoup fallback if JSON is obfuscated"""
        soup = BeautifulSoup(html_text, 'html.parser')
        
        # Price fallback
        for price_el in soup.find_all(class_=re.compile(r'_30jeq3|_16Jk6d|Nx9bqj')):
            txt = price_el.get_text()
            val = clean_digits(txt)
            if val and val > 1000:
                data.price = val
                break

        # Rating fallback
        for rating_el in soup.find_all(class_=re.compile(r'_3LWZlK|XQDdHH')):
            val = clean_float(rating_el.get_text())
            if val and 1.0 <= val <= 5.0:
                data.rating = val
                break

        # Rating count fallback
        rc_match = re.search(r'([\d,]+)\s+Ratings\b', html_text)
        if rc_match:
            data.rating_count = clean_digits(rc_match.group(1))


FLIPKART_EMI_CARDS_SHOWN = 12     # the product page draws only the first 12 "EMI offers" cards
# Banks whose No Cost EMI is not counted in Max NCEMI (both competitor sheets): Bajaj Finance.
# Matched on the card's bank code (contentTitle "BAJAJFINSERV_...") or on its shown name.
FLIPKART_NCEMI_SKIP_BANKS: Tuple[str, ...] = ("BAJAJFINSERV",)
FLIPKART_NCEMI_SKIP_NAMES: Tuple[str, ...] = ("bajaj",)


def flipkart_max_ncemi(slots: List[Dict[str, Any]],
                       skip_banks: Optional[Tuple[str, ...]] = None) -> Optional[int]:
    """
    Longest No Cost EMI tenure (months) on a Flipkart product page, from the product's own
    offers widget (ATLAS_NEP_V2) - never from "Similar products", which carry their own
    "with No Cost EMI offer" labels.

    Looks where a person would: the "EMI offers" cards the page shows, one per bank, e.g.
    "₹8,540/m (6 months)" + "Credit Card • No Cost EMI". Cards without "No Cost EMI" (plain EMI
    with a discount), cards of the skipped banks (Bajaj Finance) and other sections (Bank
    offers, Instant loan offers, Exchange) are not counted.
    The EMI panel's header ("₹8,540 x 6m" + "... No Cost EMI") does not say which bank it is,
    so it is only used when the page shows no EMI offer cards at all.
    Returns 0 when nothing is No Cost EMI, None when the page has no offers widget at all.
    """
    if skip_banks is None:
        skip, skip_names = FLIPKART_NCEMI_SKIP_BANKS, FLIPKART_NCEMI_SKIP_NAMES
    else:
        skip, skip_names = skip_banks, ()
    skip = tuple(b.upper() for b in skip)
    found = False
    cards_seen = False
    best = 0
    header_best = 0
    for slot in slots:
        w = (slot.get('slotData') or {}).get('widget') or {}
        if w.get('type') != 'ATLAS_NEP_V2':
            continue
        found = True
        for offer in (w.get('data') or {}).get('offers') or []:
            v = offer.get('value') or {}
            head = f"{v.get('title') or ''} {v.get('subtitle') or ''}"
            if 'no cost emi' in head.lower():
                m = re.search(r'x\s*(\d+)\s*m\b', head, re.I)
                if m:
                    header_best = max(header_best, int(m.group(1)))
            for section in v.get('offerSummariesRC') or []:
                tr = section.get('tracking') or {}
                if not (tr.get('metaInfoLabelKey') == 'EMI offers' or tr.get('contentType') == 'OfferDetails:PBO_EMI'):
                    continue
                cards = ((section.get('value') or {}).get('bankOfferGrid') or [])[:FLIPKART_EMI_CARDS_SHOWN]
                cards_seen = cards_seen or bool(cards)
                for card in cards:
                    cv = card.get('value') or {}
                    ct = card.get('tracking') or {}
                    sub = " ".join(c.get('contentValue') or '' for c in
                                   ((cv.get('offerSubTitleRC') or {}).get('value') or {}).get('contentList') or [])
                    if 'no cost emi' not in f"{sub} {ct.get('contentTitle') or ''}".lower():
                        continue
                    bank = str(ct.get('contentTitle') or '').split('_')[0].upper()
                    name = str(cv.get('offerTitle') or '').lower()
                    if bank in skip or any(n in name for n in skip_names):
                        continue
                    m = re.search(r'(\d+)\s*months?', f"{cv.get('tenure') or ''} {ct.get('metaInfoLabelValue') or ''}", re.I)
                    if m:
                        best = max(best, int(m.group(1)))
    if found and not cards_seen:
        best = header_best
    return best if found else None


def report_flipkart_failures(fk: "FlipkartScraper", urls: List[str], sheet_title: str) -> bool:
    """
    Logs how many Flipkart products could not be fetched and why - also as a warning/error
    box on the GitHub run page. Returns True when none of them could be fetched.
    """
    total, failed, reasons = fk.failure_report(urls)
    if fk.from_saved:
        times = sorted(fk.from_saved.values())
        text = (f"[{sheet_title}] Flipkart refused {len(fk.from_saved)} of {total} products in this run; "
                f"their values are the ones read earlier today ({times[0]}-{times[-1]} IST).")
        logger.warning(text)
        if os.getenv("GITHUB_ACTIONS"):
            print(f"::warning title=Flipkart values from earlier today::{text}", flush=True)
    if not total or not failed:
        return False
    why = ", ".join(f"{k} x{v}" for k, v in sorted(reasons.items(), key=lambda kv: -kv[1]))
    whole = failed == total
    text = (f"[{sheet_title}] Flipkart: {failed} of {total} products could not be fetched ({why}). "
            f"Their Price cells were left blank (or kept from an earlier run today), not marked OOS. "
            f"Ways tried: {fk.method_summary()}.")
    if whole and not fk.proxy:
        text += (" Flipkart is refusing GitHub's servers. To fill these rows now, double-click "
                 "fill_blanks_local.bat on a PC in India (fills only blank rows). The retry runs later "
                 "today try again; for a lasting cloud fix set the FLIPKART_PROXY secret (an Indian proxy).")
    (logger.error if whole else logger.warning)(text)
    if os.getenv("GITHUB_ACTIONS"):
        print(f"::{'error' if whole else 'warning'} title=Flipkart not fetched::{text}", flush=True)
    return whole


# ─────────────────────────────────────────────────────────────
# Amazon India Scraper
# ─────────────────────────────────────────────────────────────

class AmazonScraper:
    """
    Amazon India scraper backed by amazon_mobile.py (mobile site, async, pincode aware).

    Pincode order: Mumbai first; if out of stock -> Bangalore, Delhi, Hyderabad in parallel;
    still out of stock -> all remaining pincodes in parallel. Failed pincodes are retried.
    'OOS' is returned only when no pincode has stock (or the product page is gone).

    Call prefetch(links) once with every Amazon link of the sheet: all products are then
    fetched concurrently and scrape() just returns the stored result.
    """

    def __init__(self, pincode: str = DEFAULT_PINCODE):
        self._results: Dict[str, Dict[str, Any]] = {}

    @staticmethod
    def _asin(url: str) -> str:
        m = re.search(r'/(?:dp|gp/product|gp/aw/d)/([A-Z0-9]{10})', normalize_amazon_url(url) or "")
        return m.group(1) if m else ""

    def prefetch(self, urls: List[str]) -> None:
        """Fetch all given Amazon product links concurrently and keep the results."""
        import amazon_mobile
        asins = [a for a in dict.fromkeys(self._asin(u) for u in urls) if a and a not in self._results]
        if not asins:
            return
        logger.info(f"[Amazon] Fetching {len(asins)} products concurrently (mobile site, 15 pincodes)...")
        t0 = time.time()
        try:
            self._results.update(amazon_mobile.fetch_many(asins, log=logger.info))
        except Exception as e:
            logger.error(f"[Amazon] Concurrent fetch failed: {e}")
        logger.info(f"[Amazon] Fetched {len(asins)} products in {time.time() - t0:.1f}s")

    def scrape(self, url: str, model: str = "") -> ProductScrapedData:
        clean_url = normalize_amazon_url(url)
        data = ProductScrapedData(model=model, channel="Amazon", url=clean_url)
        asin = self._asin(url)
        if not asin:
            data.in_stock = False
            data.error_msg = "No ASIN found in link"
            return data

        if asin not in self._results:
            self.prefetch([url])
        res = self._results.get(asin)
        if not res:
            data.in_stock = False
            data.fetch_error = True
            data.error_msg = "Fetch failed"
            return data

        status = str(res.get("status", ""))
        data.rating = res.get("rating")
        data.rating_count = res.get("reviews")

        if status == "In Stock" and isinstance(res.get("price"), int):
            price = res["price"]
            data.in_stock = True
            data.price = price
            # highest of bank discount and cashback (same as the Bank Offer column of primary_fetch)
            data.bank_offer = res.get("max_offer") or None
            coupon = res.get("coupon") or 0
            if isinstance(coupon, str):                       # e.g. "5%"
                pct = clean_float(coupon)
                coupon = int(round(price * pct / 100.0)) if pct else 0
            data.coupon = int(coupon) if 0 < coupon < price else 0
            months = res.get("ncemi")          # from the "EMI options" popup
            data.ncemi = f"{months}m" if isinstance(months, int) else None
            if res.get("city"):
                logger.info(f"  [Amazon] In stock at {res['city']} ({res.get('pincode')})")
        elif status.startswith("OOS"):
            data.in_stock = False
            data.price = "OOS"
            data.bank_offer = None
            data.coupon = 0
            data.error_msg = status
        else:
            # every pincode failed (blocked / timeout) - this is NOT a confirmed out-of-stock
            data.in_stock = False
            data.fetch_error = True
            data.error_msg = status or "Fetch failed"
            logger.warning(f"  [Amazon] {asin}: {data.error_msg}")
        return data


class AmazonDesktopScraper:
    """Previous desktop-page scraper (sequential, 20 pincodes). Kept for reference; not used."""

    HEADERS = {
        'User-Agent': (
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
            'AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'
        ),
        'Accept-Language': 'en-IN,en;q=0.9',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
    }

    MOBILE_HEADERS = {
        'User-Agent': (
            'Mozilla/5.0 (iPhone; CPU iPhone OS 17_4_1 like Mac OS X) '
            'AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4.1 Mobile/15E148 Safari/604.1'
        ),
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'en-IN,en-GB;q=0.9,en;q=0.8',
    }

    def __init__(self, pincode: str = DEFAULT_PINCODE):
        self.default_pincode = str(pincode or DEFAULT_PINCODE)
        self.current_pincode = None
        self.csrf_token = ""
        self._init_session()

    def _init_session(self):
        """Initializes a browser-impersonated session with default Delhi pincode set"""
        if curl_requests:
            self.session = curl_requests.Session(impersonate="chrome124")
        else:
            self.session = requests.Session()
            self.session.headers.update(self.HEADERS)
        self.current_pincode = None
        self.csrf_token = ""
        self._ensure_pincode(self.default_pincode)

    def _extract_csrf_token(self, soup: BeautifulSoup) -> str:
        """Extracts CSRF / glow validation token from page DOM or embedded scripts"""
        for inp in soup.find_all('input'):
            n = inp.get('name', '').lower()
            i = inp.get('id', '').lower()
            if any(k in n or k in i for k in ['anti-csrftoken-a2z', 'glow-validation-token', 'glowvalidationtoken', 'anti-csrf']):
                val = inp.get('value', '').strip()
                if val:
                    return val
        for s in soup.find_all('script'):
            if s.string:
                m = re.search(r'anti-csrftoken-a2z["\']?\s*[:=]\s*["\']([^"\']+)["\']', s.string)
                if m:
                    return m.group(1)
        return ""

    def _set_pincode(self, soup: Optional[BeautifulSoup], referer_url: str, pincode: str) -> bool:
        """Sets delivery pincode on Amazon via glow endpoint (with token caching for high speed)"""
        if soup and not self.csrf_token:
            self.csrf_token = self._extract_csrf_token(soup)

        # If token was not found on product page, harvest from search page with desktop headers
        if not self.csrf_token:
            try:
                r0 = self.session.get("https://www.amazon.in/s?k=tv", headers=self.HEADERS, timeout=12)
                if r0.status_code == 200:
                    soup0 = BeautifulSoup(r0.text, 'html.parser')
                    self.csrf_token = self._extract_csrf_token(soup0)
            except Exception:
                pass

        token = self.csrf_token

        post_data = {
            'locationType': 'LOCATION_INPUT',
            'zipCode': str(pincode),
            'storeContext': 'generic',
            'deviceType': 'desktop',
            'pageType': 'Detail',
            'actionSource': 'glow',
        }
        post_headers = {
            'User-Agent': self.HEADERS['User-Agent'],
            'Accept': 'application/json, text/javascript, */*; q=0.01',
            'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
            'Referer': referer_url or 'https://www.amazon.in/',
            'x-requested-with': 'XMLHttpRequest',
            'anti-csrftoken-a2z': token,
        }
        try:
            url = 'https://www.amazon.in/portal-migration/hz/glow/address-change?actionSource=glow'
            res = self.session.post(url, data=post_data, headers=post_headers, timeout=12)
            if res.status_code == 200:
                data = res.json()
                if data.get('successful') == 1 or data.get('isAddressUpdated') == 1:
                    self.current_pincode = str(pincode)
                    logger.debug(f"[Amazon] Successfully set delivery pincode to {pincode}")
                    return True
        except Exception as e:
            logger.debug(f"[Amazon] Pincode change failed for {pincode}: {e}")
        return False

    def _ensure_pincode(self, pincode: str) -> bool:
        """Ensures the session has the requested pincode active"""
        if self.current_pincode == str(pincode):
            return True
        return self._set_pincode(None, 'https://www.amazon.in/', str(pincode))

    def _get_current_location_text(self, soup: BeautifulSoup) -> str:
        """Extracts current delivery location label displayed on page"""
        loc_el = soup.select_one(
            '#glow-ingress-line2, .glow-toaster-sub-title, #glow-ingress-block, '
            '#glow-ingress-single-line, #contextFreeAddress, #nav-global-location-slot'
        )
        return loc_el.get_text(' ', strip=True) if loc_el else ""

    def _fetch_page(self, url: str) -> Optional[Any]:
        """Fetches product page with retries and CAPTCHA handling"""
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                if curl_requests:
                    resp = self.session.get(url, headers=self.HEADERS, timeout=REQUEST_TIMEOUT, impersonate="chrome124")
                else:
                    resp = self.session.get(url, headers=self.HEADERS, timeout=REQUEST_TIMEOUT)

                if resp.status_code == 200:
                    if "captcha" in resp.text.lower() or "type the characters" in resp.text.lower():
                        logger.warning(f"[Amazon] CAPTCHA detected on attempt {attempt}")
                        self._init_session()
                        time.sleep(attempt * 2)
                        continue
                    return resp
                elif resp.status_code == 404:
                    return resp
                elif resp.status_code in (429, 503):
                    time.sleep(attempt * 2)
            except Exception as e:
                logger.warning(f"[Amazon] Attempt {attempt} failed: {e}")
                time.sleep(attempt * 1.5)
        return None

    def scrape(self, url: str, model: str = "") -> ProductScrapedData:
        clean_url = normalize_amazon_url(url)
        data = ProductScrapedData(model=model, channel="Amazon", url=clean_url)

        # 1. Start with Default Delhi Pincode (110001)
        if self.current_pincode != self.default_pincode:
            self._ensure_pincode(self.default_pincode)

        time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

        resp = self._fetch_page(clean_url)
        if not resp or resp.status_code != 200:
            if resp and resp.status_code == 404:
                data.in_stock = False
                data.price = "OOS"
                data.error_msg = "Product 404 Not Found"
                return data
            data.in_stock = False
            data.price = "OOS"
            data.error_msg = f"HTTP {resp.status_code if resp else 'No response'} (Blocked/CAPTCHA)"
            return data

        soup = BeautifulSoup(resp.text, 'html.parser')

        # 2. Check current delivery location on page
        # If page does not reflect Delhi delivery, re-apply Delhi pincode and reload
        loc_text = self._get_current_location_text(soup)
        if self.default_pincode not in loc_text and "delhi" not in loc_text.lower():
            logger.info(f"  [Amazon] Initial page location was '{loc_text}'. Setting Delhi ({self.default_pincode})...")
            self._set_pincode(soup, clean_url, self.default_pincode)
            time.sleep(0.4)
            resp_delhi = self._fetch_page(clean_url)
            if resp_delhi and resp_delhi.status_code == 200:
                resp = resp_delhi
                soup = BeautifulSoup(resp.text, 'html.parser')

        # 3. Always extract rating and review count from available page
        self._extract_rating_and_reviews(soup, resp.text, data)

        # 4. Check Pincode 1/20 (Delhi): Is it in stock?
        price_delhi = self._extract_price(soup)
        oos_delhi = self._is_out_of_stock(soup)

        if price_delhi is not None and not oos_delhi:
            logger.info(f"  [Amazon] IN STOCK at Delhi ({self.default_pincode}) [1/20] | Price: Rs.{price_delhi:,}")
            data.price = price_delhi
            data.in_stock = True
            data.bank_offer = self._extract_bank_offers(soup, clean_url, price=data.price)
            data.coupon = self._extract_coupon(soup, price=data.price, page_text=resp.text)
            return data

        # 5. OOS at Delhi -> Check across ALL remaining 19 pincodes (Total 20 pincodes)
        alternate_pins = [p for p in AMAZON_PINCODES if str(p) != str(self.default_pincode)]
        logger.info(
            f"  [Amazon] Unavailable in Delhi ({self.default_pincode}) [1/20]. "
            f"Checking across all {len(alternate_pins)} remaining pincodes (Total: 20)..."
        )
        found_stock = False

        checked_count = 1
        for pin in alternate_pins:
            checked_count += 1
            changed = self._set_pincode(soup, clean_url, str(pin))
            if not changed:
                continue
            time.sleep(0.35)
            resp_retry = self._fetch_page(clean_url)
            if not resp_retry or resp_retry.status_code != 200:
                continue

            soup_retry = BeautifulSoup(resp_retry.text, 'html.parser')
            soup = soup_retry  # update soup for next token
            if not data.rating or not data.rating_count:
                self._extract_rating_and_reviews(soup_retry, resp_retry.text, data)
            p_retry = self._extract_price(soup_retry)
            oos_retry = self._is_out_of_stock(soup_retry)

            if p_retry and not oos_retry:
                logger.info(f"    [Amazon] IN STOCK found at Pincode {pin} ({checked_count}/20 checked)! Price: Rs.{p_retry:,}")
                data.price = p_retry
                data.in_stock = True
                data.bank_offer = self._extract_bank_offers(soup_retry, clean_url, price=p_retry)
                data.coupon = self._extract_coupon(soup_retry, price=p_retry, page_text=resp_retry.text)
                self._extract_rating_and_reviews(soup_retry, resp_retry.text, data)
                found_stock = True
                break
            else:
                logger.debug(f"    [Amazon] Checked {checked_count}/20 (Pincode {pin}): Unavailable/OOS")

        # 6. Only write 'OOS' if all 20 pincodes were checked and product was unavailable across all of them
        if not found_stock:
            logger.info(f"  [Amazon] Confirmed UNAVAILABLE across all {checked_count}/20 checked pincodes. Marked as 'OOS'.")
            data.in_stock = False
            data.price = "OOS"
            data.bank_offer = None
            data.coupon = 0

        # Switch session back to default Delhi pincode for subsequent products
        if self.current_pincode != self.default_pincode:
            self._set_pincode(soup, clean_url, self.default_pincode)

        return data

    def _is_out_of_stock(self, soup: BeautifulSoup) -> bool:
        """Detects whether product is explicitly marked as unavailable/out of stock for current location"""
        # 1. Direct out of stock container
        oos_el = soup.find(id='outOfStock')
        if oos_el:
            txt = oos_el.get_text().lower()
            if any(term in txt for term in ['currently unavailable', 'out of stock', "don't know when", 'temporarily unavailable', 'temporarily out of stock']):
                return True

        # 2. Availability element
        avail_el = soup.find(id='availability')
        if avail_el:
            txt = avail_el.get_text().lower()
            if any(term in txt for term in [
                'currently unavailable', 'out of stock', "don't know when",
                'cannot be dispatched', 'temporarily unavailable', 'temporarily out of stock',
                'cannot be shipped', 'not deliverable'
            ]):
                return True
            if any(term in txt for term in ['in stock', 'usually dispatched', 'only', 'order soon', 'left in stock']):
                return False

        # 3. Delivery block restrictions / location delivery message
        delivery_selectors = [
            '#deliveryBlockMessage',
            '#mir-layout-DELIVERY_BLOCK',
            '.delivery-message',
            '#delivery-block',
            '#desktop_buybox .a-alert-error',
            '#desktop_buybox .a-alert-warning',
            '#buybox .a-alert-error',
            '#buybox .a-alert-warning',
        ]
        for sel in delivery_selectors:
            for alert in soup.select(sel):
                t = alert.get_text().lower()
                if any(term in t for term in [
                    'cannot be dispatched to your selected delivery location',
                    'cannot be delivered',
                    'cannot be shipped',
                    'not deliverable',
                    'select a different delivery location',
                    'choose a different delivery location',
                    'no featured offers available',
                    "can't be delivered",
                    'delivery is not available',
                    'delivery not available',
                ]):
                    return True

        return False

    def _extract_price(self, soup: BeautifulSoup) -> Optional[int]:
        # 1. Standard corePrice containers
        cp = (soup.find(id='corePriceDisplay_mobile_feature_div') or 
              soup.find(id='corePrice_desktop') or 
              soup.find(id='corePriceDisplay_desktop_feature_div'))
        if cp:
            ptp = cp.find(class_='priceToPay') or cp.find(class_='apex-pricetopay-value') or cp
            whole = ptp.find(class_='a-price-whole')
            if whole:
                w_text = whole.get_text(strip=True).replace(',', '').rstrip('.')
                val = clean_digits(w_text)
                if val:
                    return val
            off = ptp.select_one('.a-price .a-offscreen') or cp.select_one('.a-offscreen')
            if off:
                val = clean_digits(off.get_text())
                if val:
                    return val
            m = re.search(r'₹\s*([\d,]+(?:\.\d+)?)', cp.get_text())
            if m:
                return clean_digits(m.group(1))

        # 2. priceToPay anywhere in DOM
        ptp = soup.find(class_='priceToPay')
        if ptp:
            whole = ptp.find(class_='a-price-whole')
            if whole:
                val = clean_digits(whole.get_text(strip=True))
                if val:
                    return val
            off = ptp.select_one('.a-offscreen')
            if off:
                val = clean_digits(off.get_text())
                if val:
                    return val

        # 3. apex desktop / mobile
        apex = soup.find(id='apex_desktop') or soup.find(id='apex_mobile')
        if apex:
            off = apex.select_one('.a-price .a-offscreen')
            if off:
                val = clean_digits(off.get_text())
                if val:
                    return val

        return None

    def _extract_bank_offers(self, soup: BeautifulSoup, url: str = "", price: Optional[int] = None) -> Optional[Union[int, float]]:
        """
        Extracts authentic maximum bank offer discount applicable to this product.
        - Parses the official PDP headline bank offer ('Upto ₹X discount') displayed by Amazon.
        - Parses modal offers with strict per-bank grouping (Axis, ICICI, HDFC, SBI, AllBanks).
        - Discards any offer where product price is less than required minimum purchase value.
        - Excludes No Cost EMI interest savings, cashbacks, coupons, and partner offers.
        """
        # 1. Extract official PDP Headline Bank Offer
        pdp_headline_offer = 0.0
        box = soup.find(id='itembox-InstantBankDiscount')
        if not box:
            for title_el in soup.find_all(class_=re.compile(r'offers-items-title|title')):
                if title_el.get_text().strip().lower() == 'bank offer':
                    box = title_el.find_parent(class_=re.compile(r'offers-items|itembox'))
                    if box:
                        break

        if box:
            card_text = box.get_text(' ', strip=True)
            m_pdp = re.search(r'(?:upto|flat|discount of|off)\s*(?:₹|Rs\.?|INR)?\s*([\d,]+(?:\.\d+)?)', card_text, re.I)
            if m_pdp:
                try:
                    val = float(m_pdp.group(1).replace(',', ''))
                    if 0 < val < 100000:
                        pdp_headline_offer = val
                except ValueError:
                    pass

        # 2. Extract detailed vsxOffersSecondaryView modal offers
        modal_offers = []
        if box:
            # Extract ASIN from URL or page
            asin = ""
            if url:
                asin_m = re.search(r'/(?:dp|gp/product)/([A-Z0-9]{10})', url)
                if asin_m:
                    asin = asin_m.group(1)
            if not asin:
                asin_inp = soup.find('input', id='ASIN')
                if asin_inp and asin_inp.get('value'):
                    asin = asin_inp.get('value').strip()

            span = box.find(attrs={'data-side-sheet': True})
            if span and asin:
                try:
                    side_sheet_data = json.loads(span['data-side-sheet'])
                    enc_merchant = side_sheet_data.get('encryptedMerchantId', '')
                    buying_idx = side_sheet_data.get('buyingOptionIndex', 0)
                    sr = side_sheet_data.get('sr', '')
                    smid = side_sheet_data.get('smid', '')

                    ajax_url = (
                        f'https://www.amazon.in/gp/product/ajax/vsxOffersSecondaryView?'
                        f'asin={asin}&deviceType=web&offerType=InstantBankDiscount&buyingOptionIndex={buying_idx}&'
                        f'additionalParams=merchantId%3A{enc_merchant}&smid={smid}&encryptedMerchantId={enc_merchant}&'
                        f'sr={sr}&experienceId=vsxOffersSecondaryView&showFeatures=vsxoffers&'
                        f'featureParams=OfferType%3AInstantBankDiscount%2CDeviceType%3Aweb'
                    )
                    headers = dict(self.HEADERS)
                    headers['x-requested-with'] = 'XMLHttpRequest'
                    headers['Referer'] = f'https://www.amazon.in/dp/{asin}'
                    resp = self.session.get(ajax_url, headers=headers, timeout=10)
                    if resp.status_code == 200:
                        sub_soup = BeautifulSoup(resp.text, 'html.parser')
                        for el in sub_soup.find_all(['h4', 'div', 'p', 'span']):
                            t = el.get_text(' ', strip=True)
                            if any(k in t.lower() for k in ['instant discount', 'flat inr', 'additional inr', 'additional flat inr', 'discount of inr', 'upto inr']):
                                if len(t) < 300 and not any(t in o for o in modal_offers):
                                    modal_offers.append(t)
                except Exception as e:
                    logger.debug(f"[Amazon] Error fetching bank offer modal: {e}")

        # 3. Calculate per-bank discounts enforcing minimum transaction amounts
        bank_totals = {}
        for o in modal_offers:
            o_clean = ' '.join(o.split())

            # Check minimum purchase requirement
            m_min = re.search(r'(?:min(?:imum)?\s*(?:purchase|trxn)?\s*(?:value|is)?\s*(?:inr|rs\.?|₹)?)\s*([\d,]+(?:\.\d+)?)', o_clean, re.I)
            if m_min and price:
                min_val = float(m_min.group(1).replace(',', ''))
                if price < min_val:
                    # Ineligible: product price does not satisfy minimum order threshold
                    continue

            # Identify target bank
            b_name = 'Other'
            o_lower = o_clean.lower()
            if 'axis' in o_lower:
                b_name = 'Axis'
            elif 'icici' in o_lower:
                b_name = 'ICICI'
            elif 'hdfc' in o_lower:
                b_name = 'HDFC'
            elif 'sbi' in o_lower:
                b_name = 'SBI'
            elif 'all banks' in o_lower or 'all bank' in o_lower:
                b_name = 'AllBanks'

            is_add = bool(re.search(r'additional\s*(?:flat\s*)?inr', o_clean, re.I))
            is_emi = bool(re.search(r'\bemi\b', o_clean, re.I) and not re.search(r'\bnon[- ]?emi\b', o_clean, re.I))

            # Extract discount amount
            amt = 0.0
            m_amt = re.search(r'(?:additional\s*(?:flat\s*)?inr|flat\s*inr|up\s*to\s*inr|discount\s*of\s*inr)\s*([\d,]+(?:\.\d+)?)', o_clean, re.I)
            if m_amt:
                amt = float(m_amt.group(1).replace(',', ''))
            else:
                m_num = re.search(r'inr\s*([\d,]+(?:\.\d+)?)', o_clean, re.I)
                if m_num:
                    amt = float(m_num.group(1).replace(',', ''))

            # Percentage discount (e.g. 10% instant discount up to 1750)
            m_pct = re.search(r'(\d+(?:\.\d+)?)\s*%\s*instant discount', o_clean, re.I)
            if m_pct and price:
                pct_val = (float(m_pct.group(1)) / 100.0) * price
                amt = min(amt, pct_val) if amt > 0 else pct_val

            if amt <= 0:
                continue

            key = (b_name, 'EMI' if is_emi else 'NonEMI')
            if key not in bank_totals:
                bank_totals[key] = {'base': 0.0, 'add': 0.0}

            if is_add:
                bank_totals[key]['add'] = max(bank_totals[key]['add'], amt)
            else:
                bank_totals[key]['base'] = max(bank_totals[key]['base'], amt)

        best_bank_offer = pdp_headline_offer
        for key, vals in bank_totals.items():
            tot = vals['base'] + vals['add']
            # Cap: Bank discount shouldn't exceed 40% of item price or headline+1500
            if tot > best_bank_offer:
                if price is None or tot < (price * 0.40):
                    best_bank_offer = tot

        # 4. Fallback: check mobile swatch cards if no offer found yet
        if best_bank_offer <= 0:
            cards = soup.find_all(class_='cardification-combo-swatch-card')
            for card in cards:
                c_text = card.get_text(' ', strip=True).lower()
                if any(term in c_text for term in ['coupon', 'cashback', 'no cost emi', 'interest savings', 'partner offer', 'gst invoice']):
                    continue
                if 'bank' not in c_text and 'card' not in c_text:
                    continue
                for m in re.findall(r'(?:discount of|upto|flat|off).*?₹\s*([\d,]+(?:\.\d+)?)', c_text, re.IGNORECASE):
                    try:
                        val = float(m.replace(',', ''))
                        if 0 < val < 100000:
                            best_bank_offer = max(best_bank_offer, val)
                    except ValueError:
                        pass

        if best_bank_offer > 0:
            return int(best_bank_offer) if best_bank_offer == int(best_bank_offer) else round(best_bank_offer, 2)

        return None

    def _extract_coupon(self, soup: BeautifulSoup, price: Optional[int] = None, page_text: Optional[str] = None) -> int:
        """
        Extracts authentic coupon discount explicitly applicable to this product.
        - Strictly scoped to current buybox and coupon feature containers.
        - Strictly prevents leakage from sibling product variations (e.g. other TV sizes).
        - Excludes 'You pay' summary labels.
        """
        detected_coupons = []

        target_selectors = [
            '#promoPriceBlockMessage_feature_div',
            '#couponsInBuybox_feature_div',
            '#couponBadge',
            '#couponBadgeVpc',
            '.vpcButton',
            '#unclippedCouponSection',
            '.couponLabelText',
            '#applicable_coupons',
            '#coupons-card-sub-heading-before-apply',
            '#coupons-card-sub-heading-after-apply'
        ]

        candidate_texts = []
        for selector in target_selectors:
            for el in soup.select(selector):
                txt = el.get_text(' ', strip=True)
                if txt:
                    candidate_texts.append(txt)

        for el in soup.find_all('span', id=re.compile(r'^couponText', re.I)):
            txt = el.get_text(' ', strip=True)
            if txt:
                candidate_texts.append(txt)

        for text in candidate_texts:
            t_lower = text.lower()
            if 'coupon' not in t_lower or 'you pay' in t_lower:
                continue

            # Percentage coupon e.g. 'Apply 5% coupon' or 'Save 10% with coupon'
            m_pct = re.search(r'(?:apply|save)?\s*(\d+)\s*%\s*(?:off|with)?\s*coupon', text, re.I)
            if m_pct and price:
                pct = int(m_pct.group(1))
                val = int(round(price * pct / 100.0))
                if 0 < val < price:
                    detected_coupons.append(val)

            # Rupee coupon e.g. 'Apply ₹2250 coupon', 'Save ₹2,000 with coupon'
            m_amt = re.search(r'(?:apply|save)\s*(?:₹|Rs\.?|INR)?\s*([\d,]+(?:\.\d+)?)\s*(?:off|with|now)?\s*coupon', text, re.I)
            if m_amt:
                amt_str = m_amt.group(1).split('.')[0]
                val = clean_digits(amt_str)
                if val and (price is None or 0 < val < price):
                    detected_coupons.append(val)

            m_amt2 = re.search(r'coupon\s*(?:for|of|worth)?\s*(?:₹|Rs\.?|INR)?\s*([\d,]+(?:\.\d+)?)', text, re.I)
            if m_amt2:
                amt_str = m_amt2.group(1).split('.')[0]
                val = clean_digits(amt_str)
                if val and (price is None or 0 < val < price):
                    detected_coupons.append(val)

        if detected_coupons:
            return max(detected_coupons)

        return 0

    def _extract_rating_and_reviews(self, soup: BeautifulSoup, page_text: str, data: ProductScrapedData):
        # 1. Rating
        for sel in [
            '#acrPopover span.a-icon-alt',
            '#acrCustomerReviewLink span.a-icon-alt',
            '[data-hook="rating-out-of-text"]',
            '#pqv-ratings'
        ]:
            el = soup.select_one(sel)
            if el:
                r = clean_float(el.get_text())
                if r and 1.0 <= r <= 5.0:
                    data.rating = r
                    break

        if not data.rating:
            m = re.search(r'([1-5]\.\d)\s+out of\s+5', page_text)
            if m:
                data.rating = clean_float(m.group(1))

        if not data.rating:
            for script in soup.find_all("script", type="application/ld+json"):
                try:
                    obj = json.loads(script.string or "")
                    if isinstance(obj, dict):
                        rv = (obj.get("aggregateRating") or {}).get("ratingValue")
                        if rv:
                            data.rating = clean_float(rv)
                            break
                except Exception:
                    pass

        # 2. Rating Count / Reviews Count
        # (a) Check data-hook="total-rating-count" (standard across Amazon product reviews header)
        el_hook = soup.select_one('[data-hook="total-rating-count"]')
        if el_hook:
            rc = clean_digits(el_hook.get_text())
            if rc and rc > 0:
                data.rating_count = rc

        # (b) Check #acrCustomerReviewLink (mobile header rating link e.g. "(1,050)")
        if not data.rating_count:
            acr_link = soup.select_one('#acrCustomerReviewLink')
            if acr_link:
                for span in acr_link.find_all('span'):
                    aria = span.get('aria-label', '')
                    if 'review' in aria.lower() or 'rating' in aria.lower():
                        rc = clean_digits(aria)
                        if rc and rc > 0:
                            data.rating_count = rc
                            break
                if not data.rating_count:
                    m = re.search(r'\(([\d,]+)\)', acr_link.get_text())
                    if m:
                        rc = clean_digits(m.group(1))
                        if rc and rc > 0:
                            data.rating_count = rc

        # (c) Check #acrCustomerReviewText (desktop review text)
        if not data.rating_count:
            rc_el = soup.select_one('#acrCustomerReviewText')
            if rc_el:
                rc = clean_digits(rc_el.get_text())
                if rc and rc > 0:
                    data.rating_count = rc

        # (d) Check #pqv-ratings e.g. '4.1 out of 5 stars, 1,318 ratings'
        if not data.rating_count:
            pqv = soup.select_one('#pqv-ratings')
            if pqv:
                m = re.search(r'out of 5 stars,?\s*([\d,]+)\s+ratings?', pqv.get_text(), re.I)
                if m:
                    rc = clean_digits(m.group(1))
                    if rc and rc > 0:
                        data.rating_count = rc

        # (e) Product Details table row: Customer Reviews
        if not data.rating_count:
            for th in soup.find_all(class_=re.compile(r'prodDetSectionEntry')):
                if 'customer reviews' in th.get_text().lower():
                    td = th.find_next_sibling('td')
                    if td:
                        a_tag = td.find('a')
                        if a_tag:
                            rc = clean_digits(a_tag.get_text())
                            if rc and rc > 0:
                                data.rating_count = rc
                                break

        # (f) Regex on raw HTML for global ratings: e.g. '1,318 global ratings'
        if not data.rating_count:
            m = re.search(r'([\d,]+)\s+global\s+ratings?', page_text, re.I)
            if m:
                rc = clean_digits(m.group(1))
                if rc and rc > 0:
                    data.rating_count = rc

        # (g) Regex for aria-label="X,XXX Reviews"
        if not data.rating_count:
            m = re.search(r'aria-label=["\']([\d,]+)\s+Reviews?["\']', page_text, re.I)
            if m:
                rc = clean_digits(m.group(1))
                if rc and rc > 0:
                    data.rating_count = rc

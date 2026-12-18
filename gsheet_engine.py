"""
Direct Google Sheets Brain & Synchronization Engine
====================================================
Uses gspread to directly read competitor links from your Google Sheet,
fetch live price/offer/rating data from Flipkart & Amazon,
and write today's 6-column block directly to the live Google Sheet in real time.
"""

import json
import logging
import os
import sys
import time
from datetime import datetime
from typing import Optional, List, Dict, Any

# Windows console UTF-8 output configuration
if sys.platform == "win32":
    os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    if sys.stdout and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if sys.stderr and hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import gspread
import requests
from gspread.exceptions import APIError
from gspread.http_client import HTTPClient
from google.oauth2 import service_account

from config import (
    SHEET_NAME,
    FIRST_DATA_ROW,
    LAST_DATA_ROW,
    COL_CHANNEL,
    COL_MODEL,
    COL_LINK,
    BLOCK_FIELDS,
    SUB_HEADERS,
    block_fields_for,
    previous_price_col,
    format_today_header,
)
from scrapers import FlipkartScraper, AmazonScraper, ProductScrapedData, report_flipkart_failures

logger = logging.getLogger("GoogleSheetsBrain")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
    handlers=[logging.StreamHandler(sys.stdout)]
)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def col_to_letter(col_idx: int) -> str:
    """Converts 1-based column index to A1 notation letter (e.g., 1->A, 27->AA)"""
    result = ""
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


# Google Sheets palette colours used to flag day-on-day price moves
LIGHT_RED_3 = {"red": 0.957, "green": 0.8, "blue": 0.8}        # #f4cccc  price went UP
LIGHT_GREEN_3 = {"red": 0.851, "green": 0.918, "blue": 0.827}  # #d9ead3  price went DOWN
NO_FILL = {"red": 1.0, "green": 1.0, "blue": 1.0}


def to_number(val: Any) -> Optional[float]:
    """'26,000' / '₹26000' / 26000 -> 26000.0 ; 'OOS' / '' -> None"""
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val or "").replace("₹", "").replace(",", "").replace("Rs.", "").strip()
    try:
        return float(text)
    except ValueError:
        return None


def gh_annotation(level: str, title: str, text: str) -> None:
    """Shows a notice / warning / error box on the GitHub run page (no-op outside GitHub)."""
    if os.getenv("GITHUB_ACTIONS"):
        print(f"::{level} title={title}::{text}", flush=True)


class RetryingHTTPClient(HTTPClient):
    """
    Retries a Google Sheets request that was refused for quota ('429 Quota exceeded': the
    service account may make only 60 write requests per minute, shared by every job using it),
    timed out, failed with a server error (5xx) or lost its connection - a few times, with
    growing pauses, then gives up. (gspread's own BackOffHTTPClient never stops retrying a
    request that keeps failing, so a job would hang until its timeout.)
    """
    PAUSES = (5, 15, 30, 60, 65)        # seconds, ~3 minutes in all

    def request(self, *args: Any, **kwargs: Any):
        for attempt, pause in enumerate(self.PAUSES + (None,), start=1):
            try:
                return super().request(*args, **kwargs)
            except APIError as e:
                if pause is None or not (e.code in (408, 429) or e.code >= 500):
                    raise
                why = f"HTTP {e.code}"
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
                if pause is None:
                    raise
                why = type(e).__name__
            logger.warning(f"Google Sheets request failed ({why}); retry {attempt}/{len(self.PAUSES)} in {pause}s...")
            time.sleep(pause)


def get_gspread_client() -> Optional[gspread.Client]:
    """
    Authenticates gspread client using Service Account JSON (Env var or local file).
    Requests refused for quota / server errors are retried (see RetryingHTTPClient).
    """
    env_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON")
    if env_json:
        try:
            info = json.loads(env_json)
            creds = service_account.Credentials.from_service_account_info(info, scopes=SCOPES)
            return gspread.authorize(creds, http_client=RetryingHTTPClient)
        except Exception as e:
            logger.error(f"Failed to parse credentials from GDRIVE_SERVICE_ACCOUNT_JSON: {e}")

    file_path = os.getenv("GDRIVE_CREDENTIALS_FILE", "service_account.json")
    if os.path.exists(file_path):
        try:
            creds = service_account.Credentials.from_service_account_file(file_path, scopes=SCOPES)
            return gspread.authorize(creds, http_client=RetryingHTTPClient)
        except Exception as e:
            logger.error(f"Failed to load credentials from file {file_path}: {e}")

    logger.warning("No Google Service Account credentials found.")
    return None


class GoogleSheetPriceTrackerBrain:
    """Automates daily price fetching directly inside a Google Sheet"""

    def __init__(self, spreadsheet_id: str, date_header: Optional[str] = None, only_missing: bool = False):
        self.spreadsheet_id = spreadsheet_id
        self.date_header = date_header or format_today_header()
        # only_missing: fetch only the products whose Price cell in today's block is still blank
        # (the retry runs later in the day); every other row of the block is left as it is.
        self.only_missing = only_missing
        self.client = get_gspread_client()
        self.fk_scraper = FlipkartScraper()
        self.channel_failed = False     # True when a whole channel could not be fetched
        self.write_failed = False       # True when today's block could not be written / verified
        self.amz_scraper = AmazonScraper()

    def run_sheet(self, sh, ws, test_limit: Optional[int] = None):
        """Processes a single worksheet in Google Sheets"""
        logger.info(f"Connected to worksheet '{ws.title}' ({ws.row_count} rows, {ws.col_count} cols)")

        # Read row 1 and row 2 headers to find or create the date block
        row1 = ws.row_values(1)
        row2 = ws.row_values(2)

        # 1. Search for existing date block in row 1
        start_col = None
        fields = BLOCK_FIELDS
        for idx, val in enumerate(row1):
            if str(val).strip().lower() == self.date_header.strip().lower():
                start_col = idx + 1
                logger.info(f"[{ws.title}] Found existing date block for '{self.date_header}' at Col {start_col} ({col_to_letter(start_col)})")
                fields = block_fields_for(row2[idx:idx + 2])
                if fields is not BLOCK_FIELDS:
                    logger.warning(f"[{ws.title}] Today's block was created earlier in the old 6-column "
                                   f"layout - keeping it, so Max NCEMI is not written today.")
                break

        # 2. If not found, find last column in row 2 with data
        if start_col is None:
            last_used_col = 20
            for idx, val in enumerate(row2):
                if val is not None and str(val).strip() != "":
                    last_used_col = idx + 1
            start_col = last_used_col + 1
            logger.info(f"[{ws.title}] Creating NEW date block for '{self.date_header}' starting at Col {start_col} ({col_to_letter(start_col)})")

            # Check if worksheet needs more columns (room for ~10 more days at a time, so the
            # sheet is resized rarely - resizing needs full Editor rights on the worksheet)
            needed_cols = start_col + len(fields) - 1
            if needed_cols > ws.col_count:
                extra = needed_cols - ws.col_count + 10 * len(fields)
                try:
                    ws.add_cols(extra)
                except APIError as e:
                    if e.code != 403:
                        raise
                    who = getattr(getattr(self.client, "http_client", None), "auth", None)
                    who = getattr(who, "service_account_email", "the service account")
                    msg = (f"Google refused to add {extra} columns to '{ws.title}' (403: no permission). "
                           f"{who} must be an Editor of the spreadsheet, and '{ws.title}' must not be "
                           f"protected against it (Data > Protect sheets and ranges). Fix that and run again - "
                           f"or add the columns by hand (right-click the last column > Insert columns).")
                    logger.error(msg)
                    gh_annotation("error", "No permission to change the sheet", msg)
                    raise

            # Write Date in Row 1 and Sub-headers in Row 2
            ws.update_cell(1, start_col, self.date_header)
            sub_header_cells = [
                gspread.Cell(2, start_col + i, sub)
                for i, sub in enumerate(SUB_HEADERS)
            ]
            ws.update_cells(sub_header_cells, value_input_option="USER_ENTERED")

        block_size = len(fields)
        start_letter = col_to_letter(start_col)
        end_letter = col_to_letter(start_col + block_size - 1)

        # 3. Format Date Header: White text, blue fill, Arial 8, Bold, Merge and Center
        try:
            ws.merge_cells(f"{start_letter}1:{end_letter}1", merge_type="MERGE_ALL")
            ws.format(f"{start_letter}1:{end_letter}1", {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "textFormat": {
                    "fontFamily": "Arial",
                    "fontSize": 8,
                    "bold": True,
                    "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}
                },
                "backgroundColor": {"red": 0.239, "green": 0.522, "blue": 0.776}
            })
            logger.info(f"[{ws.title}] Merged and centered date header at {start_letter}1:{end_letter}1")
        except Exception as e:
            logger.warning(f"Note on date merge/format: {e}")

        # 4. Format Sub-headers in Row 2: White text, blue fill, Arial 8, Bold, Center and Wrap Text
        try:
            ws.format(f"{start_letter}2:{end_letter}2", {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP",
                "textFormat": {
                    "fontFamily": "Arial",
                    "fontSize": 8,
                    "bold": True,
                    "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}
                },
                "backgroundColor": {"red": 0.239, "green": 0.522, "blue": 0.776}
            })
        except Exception as e:
            logger.warning(f"Note on sub-headers format: {e}")

        # 5. Read all product rows dynamically
        logger.info(f"[{ws.title}] Discovering product rows...")
        all_rows = ws.get_all_values()

        active_row_indices = []
        for r_idx, row_vals in enumerate(all_rows[FIRST_DATA_ROW - 1:], start=FIRST_DATA_ROW):
            ch = row_vals[COL_CHANNEL - 1].strip() if len(row_vals) >= COL_CHANNEL else ""
            m = row_vals[COL_MODEL - 1].strip() if len(row_vals) >= COL_MODEL else ""
            l = row_vals[COL_LINK - 1].strip() if len(row_vals) >= COL_LINK else ""
            if ch or m or l:
                active_row_indices.append(r_idx)

        last_data_row = max(active_row_indices) if active_row_indices else ws.row_count
        logger.info(f"[{ws.title}] Found {len(active_row_indices)} active rows (Rows {FIRST_DATA_ROW} to {last_data_row})")

        # 6. Apply All Borders to the entire date block (Row 1 to last_data_row)
        try:
            border_req = {
                "updateBorders": {
                    "range": {
                        "sheetId": ws.id,
                        "startRowIndex": 0,
                        "endRowIndex": last_data_row,
                        "startColumnIndex": start_col - 1,
                        "endColumnIndex": start_col + block_size - 1,
                    },
                    "top": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                    "bottom": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                    "left": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                    "right": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                    "innerHorizontal": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                    "innerVertical": {"style": "SOLID", "width": 1, "color": {"red": 0, "green": 0, "blue": 0}},
                }
            }
            sh.batch_update({"requests": [border_req]})
            logger.info(f"[{ws.title}] Applied all borders to range {start_letter}1:{end_letter}{last_data_row}")
        except Exception as e:
            logger.warning(f"Note on applying borders: {e}")

        # 7. Format all data rows: Black text, Arial 8, Center aligned
        try:
            ws.format(f"{start_letter}3:{end_letter}{last_data_row}", {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "textFormat": {
                    "fontFamily": "Arial",
                    "fontSize": 8,
                    "bold": False,
                    "foregroundColor": {"red": 0.0, "green": 0.0, "blue": 0.0}
                }
            })
        except Exception as e:
            logger.warning(f"Note on data rows alignment: {e}")

        col = {f: start_col + i for i, f in enumerate(fields)}      # field -> column number
        col_price = col["price"]
        col_price_letter = col_to_letter(col["price"])
        col_bank_letter = col_to_letter(col["bank"])
        col_coupon_letter = col_to_letter(col["coupon"])

        def block_cells(r: int, **vals: Any) -> List[gspread.Cell]:
            """Today's cells of row r, in the block's column order."""
            return [gspread.Cell(r, col[f], vals.get(f, "")) for f in fields]

        cells_to_update = []
        today_prices = {}       # row -> today's price (numbers only, no OOS)
        filled_rows = []        # rows that get a Price or 'OOS' today (checked after the write)
        not_fetched = {}        # row -> (channel, reason) for products that could not be read
        kept_rows = []          # rows whose Price from an earlier run today was kept as it is
        oos_count = 0
        processed_count = 0
        success_count = 0
        fail_count = 0
        t0 = time.time()

        def existing_price(r: int) -> str:
            """Today's Price cell of row r as the sheet holds it now (an earlier run today)."""
            row_vals = all_rows[r - 1] if (r - 1) < len(all_rows) else []
            return str(row_vals[col_price - 1]).strip() if len(row_vals) >= col_price else ""

        if self.only_missing:
            blank = sum(1 for r in active_row_indices if not existing_price(r))
            logger.info(f"[{ws.title}] Fill-missing run: only the {blank} rows whose Price for "
                        f"'{self.date_header}' is still blank are fetched.")

        # Fetch every Amazon product of this sheet concurrently up front (mobile site,
        # Mumbai -> Bangalore/Delhi/Hyderabad -> remaining pincodes). The loop below then
        # only reads the stored results.
        # Flipkart products are fetched up front as well (one pass, with fallback ways).
        amazon_links = []
        flipkart_links = []
        counted = 0
        for r in range(FIRST_DATA_ROW, min(last_data_row + 1, len(all_rows) + 1)):
            row_data = all_rows[r - 1]
            ch_l = row_data[COL_CHANNEL - 1].strip().lower() if len(row_data) >= COL_CHANNEL else ""
            lnk = row_data[COL_LINK - 1].strip() if len(row_data) >= COL_LINK else ""
            if not lnk.startswith("http"):
                continue
            if self.only_missing and existing_price(r):
                continue
            if test_limit and counted >= test_limit:
                break
            counted += 1
            if "flipkart" in ch_l or "flipkart" in lnk:
                flipkart_links.append(lnk)
            elif "amazon" in ch_l or "amazon" in lnk:
                amazon_links.append(lnk)
        if amazon_links and hasattr(self.amz_scraper, "prefetch"):
            self.amz_scraper.prefetch(amazon_links)
        if flipkart_links and hasattr(self.fk_scraper, "prefetch"):
            self.fk_scraper.prefetch(flipkart_links)

        for r in range(FIRST_DATA_ROW, min(last_data_row + 1, len(all_rows) + 1)):
            row_data = all_rows[r - 1] if (r - 1) < len(all_rows) else []
            channel = row_data[COL_CHANNEL - 1].strip() if len(row_data) >= COL_CHANNEL else ""
            model = row_data[COL_MODEL - 1].strip() if len(row_data) >= COL_MODEL else ""
            link = row_data[COL_LINK - 1].strip() if len(row_data) >= COL_LINK else ""

            if not channel and not model and not link:
                continue

            nep_formula = f"=IFERROR({col_price_letter}{r}-{col_bank_letter}{r}-{col_coupon_letter}{r},0)"
            earlier = existing_price(r)

            if self.only_missing and (earlier or not link.startswith("http")):
                if earlier:             # already filled earlier today: leave the row alone
                    kept_rows.append(r)
                    if to_number(earlier) is not None:
                        today_prices[r] = to_number(earlier)
                continue

            if not link or not link.startswith("http"):
                cells_to_update.extend(block_cells(r, coupon=0, nep=nep_formula))
                continue

            if test_limit and processed_count >= test_limit:
                logger.info(f"[{ws.title}] Reached test limit ({test_limit} products). Stopping sheet scrape.")
                break

            processed_count += 1
            logger.info(f"[{ws.title}][{processed_count}] Row {r} | {channel.capitalize()} | Model: {model}")

            scraped = None
            ch_lower = channel.lower()
            ch_name = ("Flipkart" if "flipkart" in ch_lower or "flipkart" in link
                       else "Amazon" if "amazon" in ch_lower or "amazon" in link else channel or "?")
            try:
                if ch_name == "Flipkart":
                    scraped = self.fk_scraper.scrape(link, model=model)
                elif ch_name == "Amazon":
                    scraped = self.amz_scraper.scrape(link, model=model)
                else:
                    scraped = ProductScrapedData(model=model, url=link, in_stock=False, fetch_error=True,
                                                 error_msg=f"unknown channel '{channel}'")
            except Exception as e:
                logger.error(f"  Scrape error on row {r}: {e}")
                # an error in our own code is not an out-of-stock product
                scraped = ProductScrapedData(model=model, url=link, in_stock=False, fetch_error=True,
                                             error_msg=f"scrape error ({type(e).__name__})")

            if scraped and isinstance(scraped.price, int):
                today_prices[r] = scraped.price
                filled_rows.append(r)
                cells_to_update.extend(block_cells(
                    r,
                    price=scraped.price,
                    ncemi=scraped.ncemi or "",          # blank = could not be read
                    bank=scraped.bank_offer if scraped.bank_offer else "",
                    coupon=scraped.coupon or 0,
                    nep=nep_formula,
                    rating=scraped.rating if scraped.rating else "",
                    rc=scraped.rating_count if scraped.rating_count else "",
                ))
                nep_val = scraped.price - (scraped.bank_offer or 0) - (scraped.coupon or 0)
                logger.info(
                    f"  [SUCCESS] Price: Rs.{scraped.price:,} | "
                    f"Max NCEMI: {scraped.ncemi or '-'} | "
                    f"Bank Offer: Rs.{scraped.bank_offer or 0:,} | "
                    f"Coupon: Rs.{scraped.coupon or 0:,} | "
                    f"NEP: Rs.{nep_val:,} | "
                    f"Rating: {scraped.rating} ({scraped.rating_count or 0})"
                )
                success_count += 1
            elif scraped and getattr(scraped, "fetch_error", False) and earlier:
                # could not be read now, but an earlier run today did read it: keep that
                # (a re-run must never wipe data that is already in today's block)
                kept_rows.append(r)
                if to_number(earlier) is not None:
                    today_prices[r] = to_number(earlier)
                logger.warning(f"  [FETCH ERROR] {scraped.error_msg} - kept the value from an earlier run today ({earlier})")
            elif scraped and getattr(scraped, "fetch_error", False):
                # could not be fetched at any pincode (blocked / timeout): leave the price
                # blank instead of writing a false 'OOS'
                cells_to_update.extend(block_cells(
                    r, coupon=0, nep=nep_formula,
                    rating=scraped.rating if scraped.rating else "",
                    rc=scraped.rating_count if scraped.rating_count else "",
                ))
                logger.warning(f"  [FETCH ERROR] {scraped.error_msg} - price left blank")
                not_fetched[r] = (ch_name, scraped.error_msg or "unknown error")
                fail_count += 1
            elif scraped and (scraped.price == "OOS" or not scraped.in_stock):
                filled_rows.append(r)
                oos_count += 1
                cells_to_update.extend(block_cells(
                    r, price="OOS", coupon=0, nep=nep_formula,
                    rating=scraped.rating if scraped.rating else "",
                    rc=scraped.rating_count if scraped.rating_count else "",
                ))
                logger.info(f"  [OOS] Marked as OOS across all pincodes | Rating: {scraped.rating} ({scraped.rating_count or 0})")
                fail_count += 1
            else:
                cells_to_update.extend(block_cells(
                    r, price="OOS", coupon=0, nep=nep_formula,
                    rating=scraped.rating if scraped and scraped.rating else "",
                    rc=scraped.rating_count if scraped and scraped.rating_count else "",
                ))
                filled_rows.append(r)
                oos_count += 1
                fail_count += 1

        # Write the whole block in one request. All products are fetched before the loop, so
        # the loop takes well under a second: writing every 5 rows (as before) fired ~85 write
        # requests within a minute, above Google's limit of 60 per minute, and every row after
        # that point stayed empty while the run still ended green.
        write_ok = True
        if cells_to_update:
            try:
                ws.update_cells(cells_to_update, value_input_option="USER_ENTERED")
                logger.info(f"  [{ws.title}][SYNC] Saved {len(cells_to_update)} cells to Google Sheet.")
            except Exception as e:
                write_ok = False
                self.write_failed = True
                logger.error(f"  [{ws.title}] Could not write today's block: {e}")
                gh_annotation("error", "Sheet write failed",
                              f"[{ws.title}] Could not write today's block ({self.date_header}) to the "
                              f"sheet: {type(e).__name__}. Re-run the workflow.")

        # Products that could not be read keep a blank Price; a note on the cell says why.
        if write_ok:
            try:
                self._mark_not_fetched(sh, ws, col_price, last_data_row, not_fetched)
            except Exception as e:
                logger.warning(f"Note on marking not-fetched products: {e}")

        # Read the Price column back: every row that got a price or 'OOS' must show it now.
        missing: List[int] = []
        if write_ok and filled_rows:
            try:
                missing = self._missing_in_sheet(ws, col_price, filled_rows, last_data_row)
            except Exception as e:
                logger.warning(f"Could not read the sheet back to check the write: {e}")
            if missing:
                self.write_failed = True

        # Highlight today's Price cells against the previous day's Price column
        try:
            self.highlight_price_changes(sh, ws, start_col, row2, all_rows, today_prices, last_data_row)
        except Exception as e:
            logger.warning(f"Note on price-change highlighting: {e}")

        elapsed = time.time() - t0
        logger.info("=" * 60)
        logger.info(f"  GOOGLE SHEET [{ws.title}] CRAWL COMPLETE")
        logger.info(f"  Total Processed: {processed_count}")
        logger.info(f"  Successful: {success_count} | OOS/Failed: {fail_count}")
        logger.info(f"  Elapsed: {elapsed:.1f}s ({elapsed/60:.1f} mins)")
        logger.info("=" * 60)

        # One summary box on the run page (counts only, no prices)
        if write_ok:
            by_channel: Dict[str, int] = {}
            for ch_name, _ in not_fetched.values():
                by_channel[ch_name] = by_channel.get(ch_name, 0) + 1
            nf_text = (f"{len(not_fetched)} not fetched (" +
                       ", ".join(f"{k} {v}" for k, v in sorted(by_channel.items())) +
                       "; Price left blank with a note on the cell)") if not_fetched else "0 not fetched"
            check = (f"Read back from the sheet: {len(filled_rows) - len(missing)} of {len(filled_rows)} "
                     f"Price/OOS cells present" + (f", MISSING rows {missing[:20]}" if missing else "") + ".")
            kept_text = (f" {len(kept_rows)} rows already filled by an earlier run today were kept as they were."
                         if kept_rows else "")
            what = "blank rows fetched (fill-missing run)" if self.only_missing else "rows with a product link"
            summary = (f"[{ws.title}] {self.date_header}: {processed_count} {what} - "
                       f"{success_count} prices, {oos_count} OOS, {nf_text}. {check}{kept_text}")
            logger.info(summary)
            level = "error" if missing else ("warning" if not_fetched else "notice")
            gh_annotation(level, "Sheet update", summary)

        if flipkart_links and report_flipkart_failures(self.fk_scraper, flipkart_links, ws.title):
            self.channel_failed = True

    def _mark_not_fetched(self, sh, ws, col: int, last_row: int, not_fetched: Dict[int, Any]) -> None:
        """
        Clears old notes in today's Price column and puts a note on the Price cell of every
        product that could not be read, saying why (the cell itself stays blank).
        """
        def rng(first: int, last: int) -> Dict[str, int]:
            return {"sheetId": ws.id, "startRowIndex": first - 1, "endRowIndex": last,
                    "startColumnIndex": col - 1, "endColumnIndex": col}

        reqs = [{"repeatCell": {"range": rng(FIRST_DATA_ROW, last_row), "cell": {}, "fields": "note"}}]
        for r, (ch_name, reason) in sorted(not_fetched.items()):
            note = (f"{self.date_header}: {ch_name} page could not be read ({reason}). "
                    f"Price left blank - this is not an out-of-stock result.")
            reqs.append({"updateCells": {"range": rng(r, r), "rows": [{"values": [{"note": note}]}],
                                         "fields": "note"}})
        sh.batch_update({"requests": reqs})
        if not_fetched:
            logger.info(f"[{ws.title}] Noted {len(not_fetched)} products that could not be read "
                        f"(rows {sorted(not_fetched)[:30]})")

    def _missing_in_sheet(self, ws, col: int, rows: List[int], last_row: int) -> List[int]:
        """Rows of `rows` whose cell in column `col` is empty in the live sheet."""
        letter = col_to_letter(col)
        values = ws.get(f"{letter}{FIRST_DATA_ROW}:{letter}{last_row}")
        missing = []
        for r in rows:
            i = r - FIRST_DATA_ROW
            val = values[i][0] if i < len(values) and values[i] else ""
            if str(val).strip() == "":
                missing.append(r)
        return missing

    def highlight_price_changes(self, sh, ws, start_col: int, row2: List[str], all_rows: List[List[str]],
                                today_prices: Dict[int, int], last_data_row: int):
        """
        Compares today's Price with the Price of the previous date block (7 columns to the left,
        or 6 for a block written before the Max NCEMI column existed):
          price increased -> Light Red 3 fill, price decreased -> Light Green 3 fill.
        Unchanged prices, OOS (either day) and rows without a previous price get no fill.
        """
        prev_col = previous_price_col(start_col, lambda c: row2[c - 1] if 0 < c <= len(row2) else "")
        if prev_col is None:
            logger.info(f"[{ws.title}] No previous-day Price column found - skipping price-change highlighting.")
            return

        colours = {}            # row -> fill colour
        up = down = 0
        for r, price_now in today_prices.items():
            row_vals = all_rows[r - 1] if (r - 1) < len(all_rows) else []
            price_prev = to_number(row_vals[prev_col - 1]) if len(row_vals) >= prev_col else None
            if price_prev is None:
                continue
            if price_now > price_prev:
                colours[r] = LIGHT_RED_3
                up += 1
            elif price_now < price_prev:
                colours[r] = LIGHT_GREEN_3
                down += 1

        def cell_range(first_row: int, last_row: int) -> Dict[str, int]:
            return {"sheetId": ws.id, "startRowIndex": first_row - 1, "endRowIndex": last_row,
                    "startColumnIndex": start_col - 1, "endColumnIndex": start_col}

        def fill(first_row: int, last_row: int, colour: Dict[str, float]) -> Dict[str, Any]:
            return {"repeatCell": {
                "range": cell_range(first_row, last_row),
                "cell": {"userEnteredFormat": {"backgroundColor": colour}},
                "fields": "userEnteredFormat.backgroundColor",
            }}

        # The sheet's own formatting (e.g. grey row shading) must stay untouched: cells whose
        # price did not go up or down keep / get back the background of the cell next to them
        # in the same row. Only if that cannot be read are they simply left alone.
        try:
            base = self._row_backgrounds(sh, ws, start_col + 1, FIRST_DATA_ROW, last_data_row)
            for r, colour in base.items():
                colours.setdefault(r, colour)
        except Exception as e:
            logger.warning(f"Note on reading row shading (unchanged cells left as they are): {e}")

        # neighbouring rows with the same colour share one request
        requests = []
        run_start = prev_row = run_colour = None
        for r in sorted(colours):
            if run_colour is not None and r == prev_row + 1 and colours[r] == run_colour:
                prev_row = r
                continue
            if run_colour is not None:
                requests.append(fill(run_start, prev_row, run_colour))
            run_start = prev_row = r
            run_colour = colours[r]
        if run_colour is not None:
            requests.append(fill(run_start, prev_row, run_colour))

        if requests:
            sh.batch_update({"requests": requests})
        logger.info(f"[{ws.title}] Price change vs {col_to_letter(prev_col)} column: "
                    f"{up} increased (light red), {down} decreased (light green)")

    def _row_backgrounds(self, sh, ws, col: int, first_row: int, last_row: int) -> Dict[int, Dict[str, float]]:
        """Returns {row: background colour} as currently displayed in one column of the sheet."""
        letter = col_to_letter(col)
        title = ws.title.replace("'", "''")
        meta = sh.fetch_sheet_metadata(params={
            "ranges": [f"'{title}'!{letter}{first_row}:{letter}{last_row}"],
            "fields": "sheets(data(rowData(values(effectiveFormat(backgroundColor)))))",
        })
        row_data = meta["sheets"][0]["data"][0].get("rowData", [])
        out = {}
        for r in range(first_row, last_row + 1):
            i = r - first_row
            values = row_data[i].get("values", []) if i < len(row_data) else []
            bg = (values[0].get("effectiveFormat", {}).get("backgroundColor") if values else None) or {}
            # the API leaves out channels that are 0; an empty cell means plain white
            out[r] = ({"red": bg.get("red", 0.0), "green": bg.get("green", 0.0), "blue": bg.get("blue", 0.0)}
                      if bg else dict(NO_FILL))
        return out

    def run(self, target_sheets: Optional[List[str]] = None, test_limit: Optional[int] = None):
        """Processes all requested worksheets in Google Sheets"""
        if not self.client:
            raise RuntimeError(
                "Google Service Account credentials missing. Please set GDRIVE_SERVICE_ACCOUNT_JSON "
                "or place 'service_account.json' in this folder."
            )

        logger.info(f"Opening Google Sheet with ID: {self.spreadsheet_id}")
        sh = self.client.open_by_key(self.spreadsheet_id)

        from config import DEFAULT_SHEETS, find_matching_sheet_name
        sheets = target_sheets or DEFAULT_SHEETS

        available_titles = [w.title for w in sh.worksheets()]
        logger.info(f"Available worksheets in Google Sheet: {available_titles}")

        for sheet_req in sheets:
            matched_name = find_matching_sheet_name(sheet_req, available_titles)
            try:
                ws = sh.worksheet(matched_name)
            except Exception:
                logger.warning(f"Could not open worksheet '{sheet_req}' (matched as '{matched_name}'). Skipping.")
                continue

            logger.info("=" * 60)
            logger.info(f"  PROCESSING WORKSHEET: {ws.title}")
            logger.info("=" * 60)
            self.run_sheet(sh, ws, test_limit=test_limit)

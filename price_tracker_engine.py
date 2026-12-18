"""
Price Tracker Brain - Daily Execution & Cloud-Enabled Engine
=============================================================
Reads competitor links from 'Competitor price monitoring',
scrapes live Price, Bank Offers, Coupons, Ratings, and Ratings Count,
and writes them into today's 6-column block in the workbook.
Supports local execution and cloud execution via Google Drive sync.
"""

import argparse
import copy
import logging
import os
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Optional, Dict, Any, List

# Windows console UTF-8 output configuration
if sys.platform == "win32":
    os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    if sys.stdout and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if sys.stderr and hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import (
    DEFAULT_WORKBOOK,
    FALLBACK_WORKBOOK,
    SHEET_NAME,
    FIRST_DATA_ROW,
    LAST_DATA_ROW,
    COL_CHANNEL,
    COL_MODEL,
    COL_LINK,
    BLOCK_SIZE,
    BLOCK_FIELDS,
    SUB_HEADERS,
    block_fields_for,
    previous_price_col,
    format_today_header,
)
from scrapers import FlipkartScraper, AmazonScraper, ProductScrapedData, report_flipkart_failures
from gdrive_sync import GoogleDriveSync

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
    ]
)
logger = logging.getLogger("PriceTrackerBrain")


class PriceTrackerBrain:
    def __init__(self, file_path: str, date_header: Optional[str] = None):
        self.file_path = file_path
        self.date_header = date_header or format_today_header()
        self.wb = None
        self.fk_scraper = FlipkartScraper()
        self.amz_scraper = AmazonScraper()

    def load_workbook(self):
        """Loads target Excel workbook safely"""
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"Workbook not found at: {self.file_path}")
        
        logger.info(f"Loading workbook: {self.file_path}")
        self.wb = openpyxl.load_workbook(self.file_path)

    def find_or_create_date_columns(self, ws, last_row: int):
        """
        Locates the existing block for today's date, or appends a new 7-column block.
        Returns (1-based start column, the block's field layout).
        """
        max_col = ws.max_column

        # Search existing Row 1 headers for target date
        for c in range(21, max_col + 1):
            val = ws.cell(1, c).value
            if val is not None and str(val).strip().lower() == self.date_header.strip().lower():
                logger.info(f"[{ws.title}] Found existing column block for '{self.date_header}' at Col {c} ({get_column_letter(c)})")
                fields = block_fields_for([ws.cell(2, c).value, ws.cell(2, c + 1).value])
                if fields is not BLOCK_FIELDS:
                    logger.warning(f"[{ws.title}] Today's block was created earlier in the old 6-column "
                                   f"layout - keeping it, so Max NCEMI is not written today.")
                return c, fields

        # Block does not exist; determine last used column in row 2
        last_used_col = 20
        for c in range(21, max_col + 30):
            val = ws.cell(2, c).value
            if val is not None and str(val).strip() != "":
                last_used_col = c

        new_start_col = last_used_col + 1
        end_col = new_start_col + BLOCK_SIZE - 1
        logger.info(f"[{ws.title}] Creating NEW column block for '{self.date_header}' at Col {new_start_col}-{end_col} ({get_column_letter(new_start_col)}-{get_column_letter(end_col)})")

        thin_side = Side(border_style="thin", color="000000")
        all_borders = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)
        header_font = Font(name="Arial", size=8, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="3D85C6", end_color="3D85C6", fill_type="solid")
        prev_price_col = previous_price_col(new_start_col, lambda c: ws.cell(2, c).value)
        prev_date_cell = ws.cell(1, prev_price_col) if prev_price_col else None
        if prev_date_cell is not None and prev_date_cell.fill and prev_date_cell.fill.fill_type:
            header_fill = copy.copy(prev_date_cell.fill)

        # 1. Header Row 1: Date label (White text, blue fill, Arial 8, bold, Merge and Center with All Borders)
        for c in range(new_start_col, end_col + 1):
            c_cell = ws.cell(1, c)
            c_cell.border = all_borders
            c_cell.fill = header_fill
            c_cell.font = header_font

        date_cell = ws.cell(1, new_start_col, self.date_header)
        date_cell.alignment = Alignment(horizontal="center", vertical="center")
        date_cell.font = header_font
        ws.merge_cells(start_row=1, start_column=new_start_col, end_row=1, end_column=end_col)

        # 2. Header Row 2: Sub-headers (White text, blue fill, Arial 8, bold, Centered with All Borders)
        for i, sub in enumerate(SUB_HEADERS):
            c_idx = new_start_col + i
            sub_cell = ws.cell(2, c_idx, sub)
            sub_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            sub_cell.font = header_font
            sub_cell.border = all_borders
            sub_cell.fill = header_fill

        # 3. Format All Borders, Black Font, Arial 8, Center Alignment for all data rows
        data_font = Font(name="Arial", size=8, bold=False, color="000000")
        data_align = Alignment(horizontal="center", vertical="center")
        for r in range(FIRST_DATA_ROW, last_row + 1):
            for c in range(new_start_col, end_col + 1):
                data_c = ws.cell(r, c)
                data_c.border = all_borders
                data_c.alignment = data_align
                data_c.font = data_font

        return new_start_col, BLOCK_FIELDS

    def execute_sheet(self, ws, test_limit: Optional[int] = None, skip_existing: bool = False):
        """Executes price tracking on a single worksheet"""
        # Dynamically discover all active product rows in this sheet
        rows_to_process = []
        for r in range(FIRST_DATA_ROW, ws.max_row + 1):
            channel = str(ws.cell(r, COL_CHANNEL).value or "").strip()
            model = str(ws.cell(r, COL_MODEL).value or "").strip()
            link = str(ws.cell(r, COL_LINK).value or "").strip()

            if not channel and not model and not link:
                continue

            rows_to_process.append({
                "row": r,
                "channel": channel,
                "model": model,
                "link": link
            })

        if not rows_to_process:
            logger.warning(f"[{ws.title}] No product rows found.")
            return

        last_row = max(item["row"] for item in rows_to_process)
        start_col, fields = self.find_or_create_date_columns(ws, last_row)
        col = {f: start_col + i for i, f in enumerate(fields)}      # field -> column number

        col_price = col["price"]
        col_bank = col["bank"]
        col_coupon = col["coupon"]
        col_nep = col["nep"]
        col_rating = col["rating"]
        col_rc = col["rc"]
        col_ncemi = col.get("ncemi")        # None for a block in the old 6-column layout

        col_price_letter = get_column_letter(col_price)
        col_bank_letter = get_column_letter(col_bank)
        col_coupon_letter = get_column_letter(col_coupon)

        def put_ncemi(r: int, value) -> None:
            if col_ncemi:
                ws.cell(r, col_ncemi, value)

        logger.info(f"[{ws.title}] Total rows to monitor: {len(rows_to_process)} (Rows {FIRST_DATA_ROW} to {last_row})")

        today_prices = {}       # row -> price fetched today (numbers only, no OOS)
        processed_count = 0
        success_count = 0
        fail_count = 0
        t0 = time.time()

        # Fetch every Amazon product of this sheet concurrently up front (mobile site,
        # Mumbai -> Bangalore/Delhi/Hyderabad -> remaining pincodes). The loop below then
        # only reads the stored results.
        # Flipkart products are fetched up front as well, with retry rounds for refused ones.
        amazon_links = []
        flipkart_links = []
        counted = 0
        for item in rows_to_process:
            lnk = item["link"]
            if not lnk.startswith("http"):
                continue
            if skip_existing and ws.cell(item["row"], col_price).value is not None:
                continue
            if test_limit and counted >= test_limit:
                break
            counted += 1
            ch_l = item["channel"].lower()
            if "flipkart" in ch_l or "flipkart" in lnk:
                flipkart_links.append(lnk)
            elif "amazon" in ch_l or "amazon" in lnk:
                amazon_links.append(lnk)
        if amazon_links and hasattr(self.amz_scraper, "prefetch"):
            self.amz_scraper.prefetch(amazon_links)
        if flipkart_links and hasattr(self.fk_scraper, "prefetch"):
            self.fk_scraper.prefetch(flipkart_links)

        for item in rows_to_process:
            r = item["row"]
            ch = item["channel"].lower()
            model = item["model"]
            link = item["link"]

            # Check if row already has price and skip_existing is True
            existing_price = ws.cell(r, col_price).value
            if skip_existing and existing_price is not None:
                continue

            # Always write NEP formula
            nep_formula = f"=IFERROR({col_price_letter}{r}-{col_bank_letter}{r}-{col_coupon_letter}{r},0)"
            ws.cell(r, col_nep, nep_formula)

            # Check if link is empty / placeholder
            if not link or not link.startswith("http"):
                ws.cell(r, col_price, None)
                put_ncemi(r, None)
                ws.cell(r, col_bank, None)
                ws.cell(r, col_coupon, 0)
                ws.cell(r, col_rating, None)
                ws.cell(r, col_rc, None)
                continue

            if test_limit and processed_count >= test_limit:
                logger.info(f"[{ws.title}] Reached test limit ({test_limit} products). Stopping sheet crawl.")
                break

            processed_count += 1
            logger.info(f"[{ws.title}][{processed_count}] Row {r} | {ch.capitalize()} | Model: {model}")

            scraped_data = None
            try:
                if "flipkart" in ch or "flipkart" in link:
                    scraped_data = self.fk_scraper.scrape(link, model=model)
                elif "amazon" in ch or "amazon" in link:
                    scraped_data = self.amz_scraper.scrape(link, model=model)
                else:
                    logger.warning(f"  Unknown channel '{ch}' for row {r}")
            except Exception as e:
                logger.error(f"  Scrape exception on row {r}: {e}")

            if scraped_data and isinstance(scraped_data.price, int):
                today_prices[r] = scraped_data.price
                ws.cell(r, col_price, scraped_data.price)
                put_ncemi(r, scraped_data.ncemi)            # None (blank) = could not be read
                ws.cell(r, col_bank, scraped_data.bank_offer)
                ws.cell(r, col_coupon, scraped_data.coupon or 0)
                ws.cell(r, col_rating, scraped_data.rating)
                ws.cell(r, col_rc, scraped_data.rating_count)

                nep_calc = scraped_data.price - (scraped_data.bank_offer or 0) - (scraped_data.coupon or 0)
                logger.info(
                    f"  [SUCCESS] Price: Rs.{scraped_data.price:,} | "
                    f"Max NCEMI: {scraped_data.ncemi or '-'} | "
                    f"Bank Offer: Rs.{scraped_data.bank_offer or 0:,} | "
                    f"Coupon: Rs.{scraped_data.coupon or 0:,} | "
                    f"NEP: Rs.{nep_calc:,} | "
                    f"Rating: {scraped_data.rating} ({scraped_data.rating_count or 0})"
                )
                success_count += 1
            elif scraped_data and getattr(scraped_data, "fetch_error", False) and existing_price not in (None, ""):
                # could not be read now, but an earlier run today did: keep what is there
                logger.warning(f"  [FETCH ERROR] {scraped_data.error_msg} - kept the value from an earlier run today")
                fail_count += 1
            elif scraped_data and getattr(scraped_data, "fetch_error", False):
                # could not be fetched at any pincode (blocked / timeout): leave the price
                # blank instead of writing a false 'OOS'
                logger.warning(f"  [FETCH ERROR] {scraped_data.error_msg} - price left blank")
                ws.cell(r, col_price, None)
                put_ncemi(r, None)
                ws.cell(r, col_bank, None)
                ws.cell(r, col_coupon, 0)
                ws.cell(r, col_rating, scraped_data.rating)
                ws.cell(r, col_rc, scraped_data.rating_count)
                fail_count += 1
            elif scraped_data and (scraped_data.price == "OOS" or not scraped_data.in_stock):
                logger.info(f"  [OOS] Marked as OOS across all pincodes | Rating: {scraped_data.rating} ({scraped_data.rating_count or 0})")
                ws.cell(r, col_price, "OOS")
                put_ncemi(r, None)
                ws.cell(r, col_bank, None)
                ws.cell(r, col_coupon, 0)
                ws.cell(r, col_rating, scraped_data.rating)
                ws.cell(r, col_rc, scraped_data.rating_count)
                fail_count += 1
            else:
                err = scraped_data.error_msg if scraped_data else "Failed to fetch"
                logger.warning(f"  [OOS / ERROR] {err}")
                ws.cell(r, col_price, "OOS")
                put_ncemi(r, None)
                ws.cell(r, col_bank, None)
                ws.cell(r, col_coupon, 0)
                if scraped_data:
                    ws.cell(r, col_rating, scraped_data.rating)
                    ws.cell(r, col_rc, scraped_data.rating_count)
                fail_count += 1

            # Auto-save every 5 products
            if processed_count % 5 == 0:
                self.save_workbook()

        self.highlight_price_changes(ws, col_price, today_prices, last_row)

        elapsed = time.time() - t0
        logger.info(f"[{ws.title}] CRAWL COMPLETE: Processed {processed_count} (Success: {success_count}, Failed/OOS: {fail_count}) in {elapsed:.1f}s")
        if flipkart_links:
            report_flipkart_failures(self.fk_scraper, flipkart_links, ws.title)

    def highlight_price_changes(self, ws, col_price: int, today_prices: Dict[int, int], last_row: int):
        """
        Compares today's Price with the Price of the previous date block (7 columns to the left,
        or 6 for a block written before the Max NCEMI column existed):
          price increased -> Light Red 3 fill, price decreased -> Light Green 3 fill.
        Unchanged prices, OOS (either day) and rows without a previous price get no fill.
        """
        prev_col = previous_price_col(col_price, lambda c: ws.cell(2, c).value)
        if prev_col is None:
            logger.info(f"[{ws.title}] No previous-day Price column found - skipping price-change highlighting.")
            return

        light_red_3 = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
        light_green_3 = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
        up = down = 0
        # keep the sheet's own formatting (e.g. grey row shading): a Price cell that is not
        # red/green takes the fill of the cell next to it in the same row
        for r in range(FIRST_DATA_ROW, last_row + 1):
            ws.cell(r, col_price).fill = copy.copy(ws.cell(r, col_price + 1).fill)
        for r, price_now in today_prices.items():
            prev_val = ws.cell(r, prev_col).value
            if isinstance(prev_val, str):
                try:
                    prev_val = float(prev_val.replace("₹", "").replace(",", "").strip())
                except ValueError:
                    prev_val = None
            if not isinstance(prev_val, (int, float)):
                continue
            if price_now > prev_val:
                ws.cell(r, col_price).fill = light_red_3
                up += 1
            elif price_now < prev_val:
                ws.cell(r, col_price).fill = light_green_3
                down += 1
        logger.info(f"[{ws.title}] Price change vs {get_column_letter(prev_col)} column: "
                    f"{up} increased (light red), {down} decreased (light green)")

    def execute(self, sheet_names: Optional[List[str]] = None, test_limit: Optional[int] = None, skip_existing: bool = False):
        """
        Runs the data fetching and Excel updating process across specified sheets.
        """
        self.load_workbook()

        from config import DEFAULT_SHEETS, find_matching_sheet_name
        target_sheets = sheet_names or DEFAULT_SHEETS

        for sheet_req in target_sheets:
            matched_name = find_matching_sheet_name(sheet_req, self.wb.sheetnames)
            if matched_name not in self.wb.sheetnames:
                logger.warning(f"Sheet '{sheet_req}' not found in workbook {self.wb.sheetnames}. Skipping.")
                continue

            ws = self.wb[matched_name]
            logger.info("=" * 60)
            logger.info(f"  PROCESSING SHEET: {ws.title}")
            logger.info("=" * 60)
            self.execute_sheet(ws, test_limit=test_limit, skip_existing=skip_existing)
            self.save_workbook()

    def save_workbook(self):
        """Safe workbook save handling Windows file locks"""
        for attempt in range(1, 4):
            try:
                self.wb.save(self.file_path)
                logger.info(f"Auto-saved progress to '{self.file_path}'")
                return
            except PermissionError:
                logger.warning(f"File locked by Excel! Attempt {attempt}/3...")
                time.sleep(2)
            except Exception as e:
                logger.error(f"Save failed: {e}")
                break


def resolve_default_file() -> str:
    """Finds available workbook in workspace"""
    for candidate in [DEFAULT_WORKBOOK, FALLBACK_WORKBOOK]:
        if os.path.exists(candidate):
            return candidate
    for f in os.listdir("."):
        if f.lower().startswith("pricetracker") and f.endswith(".xlsx"):
            return f
    return DEFAULT_WORKBOOK


def main():
    parser = argparse.ArgumentParser(description="Price Tracker Automation Brain")
    parser.add_argument("--file", default=None, help="Path to PriceTracker Excel file")
    parser.add_argument("--date", default=None, help="Custom date header (e.g. '16th - Oct')")
    parser.add_argument("--test", type=int, default=None, help="Run test on first N products")
    parser.add_argument("--skip-existing", "--only-missing", dest="skip_existing", action="store_true",
                        help="Fetch only rows whose Price for the date is still blank (retry runs); "
                             "also set by ONLY_MISSING=true")
    parser.add_argument("--sync-gdrive", action="store_true", help="Download from and upload back to Google Drive")
    parser.add_argument("--gsheet", default=None, help="Direct Google Sheet Spreadsheet ID")
    parser.add_argument("--sheet", default=None, help="Specific sheet name to process (or 'all')")
    args = parser.parse_args()

    # Read from CLI flags or environment variables
    spreadsheet_id = args.gsheet or os.getenv("GSHEET_SPREADSHEET_ID")
    if not spreadsheet_id and os.path.exists("sheet_id.txt"):
        # local runs (fill_blanks_local.bat): the Google Sheet ID kept in sheet_id.txt (git-ignored)
        with open("sheet_id.txt", encoding="utf-8") as f:
            spreadsheet_id = f.read().strip() or None
    target_date = args.date or os.getenv("CUSTOM_DATE") or format_today_header()
    # Strip any accidental wrapping quotes
    target_date = target_date.strip().strip("'\"") if target_date else format_today_header()
    
    only_missing = args.skip_existing or os.getenv("ONLY_MISSING", "").strip().lower() in ("1", "true", "yes")

    test_limit = args.test
    if test_limit is None and os.getenv("TEST_LIMIT"):
        try:
            test_limit = int(os.getenv("TEST_LIMIT").strip())
        except ValueError:
            test_limit = None

    from config import DEFAULT_SHEETS, PRIMARY_SHEET, SECONDARY_SHEET, ARCHIVE_SHEET

    sheet_env = os.getenv("TARGET_SHEET")
    sheet_param = args.sheet or sheet_env or PRIMARY_SHEET
    sheet_clean = sheet_param.strip().lower()

    if sheet_clean in ["all", "both"]:
        target_sheets = [PRIMARY_SHEET, SECONDARY_SHEET]
    elif "archive" in sheet_clean or "oldsheet" in sheet_clean or "2026-08-25" in sheet_clean:
        target_sheets = [ARCHIVE_SHEET]
    elif "secondary" in sheet_clean:
        target_sheets = [SECONDARY_SHEET]
    elif sheet_clean in ["competitor", "primary", "competitor price monitoring", "competitor_price_monitoring"]:
        target_sheets = [PRIMARY_SHEET]
    else:
        target_sheets = [sheet_param.strip()]

    if spreadsheet_id:
        from gsheet_engine import GoogleSheetPriceTrackerBrain
        logger.info("=" * 60)
        logger.info("  DIRECT GOOGLE SHEETS MODE")
        logger.info(f"  Spreadsheet ID: {spreadsheet_id}")
        logger.info(f"  Date Header: {target_date}")
        logger.info(f"  Target Sheet(s): {target_sheets}")
        if test_limit:
            logger.info(f"  Test Limit: {test_limit} products")
        if only_missing:
            logger.info("  Mode: fill missing rows only (rows already filled today are left as they are)")
        logger.info("=" * 60)
        gsheet_brain = GoogleSheetPriceTrackerBrain(spreadsheet_id=spreadsheet_id, date_header=target_date,
                                                    only_missing=only_missing)
        gsheet_brain.run(target_sheets=target_sheets, test_limit=test_limit)
        if gsheet_brain.write_failed:
            # make the GitHub run show as failed instead of ending green with empty rows
            sys.exit("Today's block could not be fully written to the Google Sheet - see the error above.")
        if gsheet_brain.channel_failed:
            # Flipkart refused every product (e.g. it is blocking GitHub's servers today). The rest
            # of the block was written and the Flipkart cells carry a note, so the run does not
            # fail for this - the "Flipkart not fetched" error box on the run page says so.
            logger.error("No Flipkart product could be fetched today - see the error above. "
                         "Everything else was written to the sheet.")
        return

    target_file = args.file or resolve_default_file()

    logger.info("=" * 60)
    logger.info("  PRICE TRACKER AUTOMATION BRAIN")
    logger.info(f"  Target File: {target_file}")
    logger.info(f"  Date Header: {target_date}")
    logger.info(f"  Target Sheet(s): {target_sheets}")
    logger.info(f"  Google Drive Sync: {'Enabled' if args.sync_gdrive else 'Disabled'}")
    if test_limit:
        logger.info(f"  Test Limit: {test_limit} products")
    logger.info("=" * 60)

    gdrive = GoogleDriveSync()
    if args.sync_gdrive and gdrive.is_configured():
        logger.info("Syncing latest version from Google Drive before crawl...")
        gdrive.download_file(target_file)

    brain = PriceTrackerBrain(file_path=target_file, date_header=target_date)
    brain.execute(sheet_names=target_sheets, test_limit=test_limit, skip_existing=only_missing)

    if args.sync_gdrive and gdrive.is_configured():
        logger.info("Uploading updated workbook to Google Drive...")
        gdrive.upload_file(target_file)


if __name__ == "__main__":
    main()

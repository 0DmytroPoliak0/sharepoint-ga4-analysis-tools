# -*- coding: utf-8 -*-
# ga4_homepage_app_clicks_prev_month.py
# Two-sheet Excel: Pulse (first) + Management Center (second)
# Tracks homepage "app tile" popularity using GA4 Enhanced Measurement click events.
# Requires: pip install google-analytics-data pandas openpyxl

import os
import math
import time
import shutil
import logging
from logging.handlers import RotatingFileHandler
from datetime import date, timedelta
from urllib.parse import urlparse

from google.analytics.data_v1beta.types import FilterExpressionList


import pandas as pd
import openpyxl

from google.analytics.data_v1beta import BetaAnalyticsDataClient
from google.analytics.data_v1beta.types import (
    DateRange,
    Dimension,
    Metric,
    RunReportRequest,
    Filter,
    FilterExpression,
)

# ----------------------- FOLDERS -----------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OPTIONAL_DIR = os.path.join(BASE_DIR, "Optional")
os.makedirs(OPTIONAL_DIR, exist_ok=True)

LOG_DIR = os.path.join(BASE_DIR, "Logs")
os.makedirs(LOG_DIR, exist_ok=True)

# ----------------------- LOGGING -----------------------
today_str = date.today().strftime("%Y%m%d")
LOG_PATH = os.path.join(LOG_DIR, f"generate_AppClicks-{today_str}.log")

logger = logging.getLogger("pulse_ga4_appclicks")
logger.setLevel(logging.INFO)
fmt = logging.Formatter("%(asctime)s %(levelname)s: %(message)s")

fh = RotatingFileHandler(LOG_PATH, maxBytes=2 * 1024 * 1024, backupCount=5, encoding="utf-8")
fh.setFormatter(fmt)
ch = logging.StreamHandler()
ch.setFormatter(fmt)

if not logger.handlers:
    logger.addHandler(fh)
    logger.addHandler(ch)

# ----------------------- CONFIG -----------------------
PROPERTIES = [
    ("351132775", "Pulse"),
    ("351122778", "Management Center"),
]

OUTPUT_BASENAME = "Pulse-homepage-app-clicks"
PAGE_SIZE = 100000  # API max rows per request

# Homepage filter (adjust if needed)
# Examples you might use:
#   "/Pages/default.aspx" (classic)
#   "/search/Pages/default.aspx" (your screenshot)
HOMEPAGE_PATH_CONTAINS = "/Pages/default.aspx"

# Optional: map domains/URL fragments to friendly app names
# Add/adjust as you discover more tile destinations
APP_MAP = {
    "intranet.example.org": "myFHinfo",
    "intranet.example.org": "MySchedule",
    "intranet.example.org": "Shifts",
    "outlook.com": "Webmail",
    "intranet.example.org": "LearningHub",
    "intranet.example.org": "iTracker",
    "oncallscheduling": "OnCall scheduling",
    "pacs": "PACS FH",
    "pdtm": "PDTM",
    "upToDate".lower(): "UpToDate",
    # add more as needed...
}

# ----------------------- DATE RANGE: previous full calendar month -----------------------
today = date.today()
first_of_this_month = today.replace(day=1)
last_of_prev_month = first_of_this_month - timedelta(days=1)
first_of_prev_month = last_of_prev_month.replace(day=1)
start_date = first_of_prev_month.strftime("%Y-%m-%d")
end_date = last_of_prev_month.strftime("%Y-%m-%d")
date_tag = f"{first_of_prev_month:%Y%m%d}-{last_of_prev_month:%Y%m%d}"

# ----------------------- Client -----------------------
# Uses Application Default Credentials (ADC) or SA JSON via env var
client = BetaAnalyticsDataClient()

# ----------------------- Dimensions & metrics -----------------------
# We use GA4 enhanced measurement "click" event parameters:
# - linkUrl, linkText (dimension names are linkUrl / linkText in GA Data API)
# We also include pagePathPlusQueryString so we can filter to homepage
dimensions = [
    Dimension(name="pagePathPlusQueryString"),
    Dimension(name="linkUrl"),
    Dimension(name="linkText"),
]
metrics = [
    Metric(name="eventCount"),
]

# ----------------------- FILTERS -----------------------
# Filter to web only
platform_filter = FilterExpression(
    filter=Filter(
        field_name="platform",
        string_filter=Filter.StringFilter(
            value="Web",
            match_type=Filter.StringFilter.MatchType.EXACT
        ),
    )
)

# def _and(*expressions: FilterExpression) -> FilterExpression:
#     """Convenience: AND group of filter expressions."""
#     return FilterExpression(and_group=FilterExpression.AndGroup(expressions=list(expressions)))

def _and(*expressions: FilterExpression) -> FilterExpression:
    return FilterExpression(
        and_group=FilterExpressionList(expressions=list(expressions))
    )


def build_dimension_filter() -> FilterExpression:
    """Filter to web click events on the Pulse homepage."""
    event_filter = FilterExpression(
        filter=Filter(
            field_name="eventName",
            string_filter=Filter.StringFilter(
                value="click",
                match_type=Filter.StringFilter.MatchType.EXACT
            ),
        )
    )

    homepage_filter = FilterExpression(
        filter=Filter(
            field_name="pagePath",
            string_filter=Filter.StringFilter(
                value="/Pages/default.aspx",
                match_type=Filter.StringFilter.MatchType.EXACT
            ),
        )
    )

    return _and(platform_filter, event_filter, homepage_filter)

dimension_filter = build_dimension_filter()

# ----------------------- HELPERS -----------------------
def app_from_url(url: str) -> str:
    """Map a destination URL to a friendly app name."""
    if not url:
        return "Unknown"

    s = url.strip().lower()

    # Try matching known fragments/domains
    for frag, name in APP_MAP.items():
        if frag.lower() in s:
            return name

    # Otherwise fallback to hostname
    try:
        host = urlparse(url).netloc.lower()
        return host if host else "Other"
    except Exception:
        return "Other"

def run_paginated(property_id: str):
    """Run GA4 paginated report and return (dim_headers, metric_headers, rows)."""
    logger.info("Running GA4 app-clicks report for property_id=%s, %s→%s", property_id, start_date, end_date)
    all_rows = []

    first_req = RunReportRequest(
        property=f"properties/{property_id}",
        date_ranges=[DateRange(start_date=start_date, end_date=end_date)],
        dimensions=dimensions,
        metrics=metrics,
        limit=PAGE_SIZE,
        dimension_filter=dimension_filter,
    )
    first_resp = client.run_report(first_req)
    all_rows.extend(first_resp.rows)

    row_count = first_resp.row_count
    pages = math.ceil(row_count / PAGE_SIZE) if row_count else 1
    logger.info("Initial page returned %s rows (row_count=%s, pages=%s)", len(first_resp.rows), row_count, pages)

    for page in range(1, pages):
        req = RunReportRequest(
            property=f"properties/{property_id}",
            date_ranges=[DateRange(start_date=start_date, end_date=end_date)],
            dimensions=dimensions,
            metrics=metrics,
            limit=PAGE_SIZE,
            offset=page * PAGE_SIZE,
            dimension_filter=dimension_filter,
        )
        resp = client.run_report(req)
        all_rows.extend(resp.rows)
        logger.info("Fetched page %s/%s (+%s rows)", page + 1, pages, len(resp.rows))

    return first_resp.dimension_headers, first_resp.metric_headers, all_rows

def to_dataframe(dim_headers, metric_headers, rows) -> pd.DataFrame:
    """Convert GA4 rows to a report table: App name + link + clicks."""
    dim_names = [h.name for h in dim_headers]
    metric_names = [h.name for h in metric_headers]

    records = []
    for r in rows:
        rec = {}
        for i, d in enumerate(dim_names):
            rec[d] = r.dimension_values[i].value
        for i, m in enumerate(metric_names):
            val = r.metric_values[i].value
            rec[m] = float(val) if val not in (None, "", "null") else 0.0
        records.append(rec)

    df = pd.DataFrame.from_records(records)
    if df.empty:
        return df

    # Normalize fields
    df["linkUrl"] = df["linkUrl"].fillna("").astype(str)
    df["linkText"] = df["linkText"].fillna("").astype(str)

    # Friendly app name
    df["App name"] = df["linkUrl"].apply(app_from_url)

    # Aggregate (case-insensitive URLs/text)
    df["linkUrl_norm"] = df["linkUrl"].str.lower()
    df["linkText_norm"] = df["linkText"].str.strip()

    df = (
        df.groupby(["App name", "linkText_norm", "linkUrl_norm"], as_index=False)
          .agg({"eventCount": "sum"})
          .rename(columns={
              "linkText_norm": "Link text",
              "linkUrl_norm": "Link URL",
              "eventCount": "Clicks",
          })
          .sort_values(by="Clicks", ascending=False)
    )

    # Clean-up Link URL display (optional: keep as normalized is fine)
    # If you want original-cased URL, you could store a representative value; for now we keep normalized for grouping.
    return df

def autosize_and_freeze(ws):
    """Adjust column widths; freeze top row (NO autofilter)."""
    ws.auto_filter.ref = None
    ws.auto_filter = None
    ws.freeze_panes = ws["A2"]
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 12), 90)

def main():
    logger.info("====== START: GA4 homepage app-clicks report (%s→%s) ======", start_date, end_date)
    logger.info("Homepage filter: pagePathPlusQueryString CONTAINS '%s'", HOMEPAGE_PATH_CONTAINS)

    results = {}  # sheet_name -> df
    for pid, sheet_name in PROPERTIES:
        dim_headers, metric_headers, rows = run_paginated(pid)
        logger.info("Converting rows to DataFrame for %s (rows=%s)", sheet_name, len(rows))
        df = to_dataframe(dim_headers, metric_headers, rows)
        results[sheet_name] = df

        # Save per-property CSV in Optional/
        csv_path = os.path.join(OPTIONAL_DIR, f"{OUTPUT_BASENAME}-{sheet_name}-{date_tag}.csv")
        df.to_csv(csv_path, index=False, encoding="utf-8")
        logger.info("Saved optional CSV: %s", csv_path)

    # Write temp workbook in Optional first
    temp_excel = os.path.join(OPTIONAL_DIR, f"{OUTPUT_BASENAME}-{date_tag}.xlsx")
    logger.info("Writing temp workbook: %s", temp_excel)
    with pd.ExcelWriter(temp_excel, engine="openpyxl") as writer:
        for sheet_name in ["Pulse", "Management Center"]:
            df = results.get(sheet_name, pd.DataFrame())
            if df.empty:
                # Ensure sheet exists even if no data
                pd.DataFrame({"Message": [f"No homepage click data found for {sheet_name} in {start_date}→{end_date}."]}) \
                    .to_excel(writer, index=False, sheet_name=sheet_name)
            else:
                df.to_excel(writer, index=False, sheet_name=sheet_name)

    # Copy temp -> root (handle locks)
    excel_root = os.path.join(BASE_DIR, f"{OUTPUT_BASENAME}-{date_tag}.xlsx")
    copied = False
    for attempt in range(20):  # ~60s total
        try:
            shutil.copy2(temp_excel, excel_root)
            copied = True
            logger.info("Copied temp → root on attempt %d: %s", attempt + 1, excel_root)
            break
        except PermissionError as e:
            logger.warning("Copy attempt %d failed (locked): %s", attempt + 1, e)
            time.sleep(3)

    workbook_path = excel_root if copied else temp_excel
    if not copied:
        logger.warning("Root folder locked; keeping Excel in Optional: %s", workbook_path)

    # Format (freeze + autosize; NO filters)
    wb = openpyxl.load_workbook(workbook_path)
    for sheet_name in ["Pulse", "Management Center"]:
        ws = wb[sheet_name]
        autosize_and_freeze(ws)
    wb.save(workbook_path)

    logger.info("✅ Excel saved: %s (sheets: Pulse, Management Center)", workbook_path)
    logger.info("====== DONE: GA4 homepage app-clicks report ======")
    print(f"✅ Excel file saved as {workbook_path} (sheets: Pulse, Management Center)")
    print(f"Date range: {start_date} to {end_date}")
    print(f"Homepage filter contains: {HOMEPAGE_PATH_CONTAINS}")
    print(f"Log file: {LOG_PATH}")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        logger.exception("FAILED run: %s", e)
        raise


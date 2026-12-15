# -*- coding: utf-8 -*-
# ga4_homepage_link_clicks_last_6_months.py
# One-sheet Excel: Pulse (Link URL + Event count) matching GA4 Explore filters:
#   - Page path + query string contains /Pages/default.aspx
#   - Event name contains click
# Requires: pip install google-analytics-data pandas openpyxl

import os
import math
import time
import shutil
import logging
from logging.handlers import RotatingFileHandler
from datetime import date, timedelta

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
    FilterExpressionList,
)

# ----------------------- FOLDERS -----------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OPTIONAL_DIR = os.path.join(BASE_DIR, "Optional")
os.makedirs(OPTIONAL_DIR, exist_ok=True)

LOG_DIR = os.path.join(BASE_DIR, "Logs")
os.makedirs(LOG_DIR, exist_ok=True)

# ----------------------- LOGGING -----------------------
today_str = date.today().strftime("%Y%m%d")
LOG_PATH = os.path.join(LOG_DIR, f"generate_HomepageLinkClicks-{today_str}.log")

logger = logging.getLogger("pulse_ga4_homepage_link_clicks")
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
]

OUTPUT_BASENAME = "Pulse-homepage-link-clicks"
PAGE_SIZE = 100000  # API max rows per request

# Report from April 16 through the day the script runs.
today = date.today()
start_dt = date(2026, 4, 16)

start_date = start_dt.isoformat()
end_date = today.isoformat()

date_tag = f"{start_dt:%Y%m%d}-{today:%Y%m%d}"

# Homepage filter to match your Explore screenshot
HOMEPAGE_PATH_CONTAINS = "/Pages/default.aspx"

# If you want to match Explore exactly: "Event name contains click"
# Count the standard click event, excluding other event names containing "click".
EVENT_NAME_VALUE = "click"
EVENT_NAME_MATCH_TYPE = Filter.StringFilter.MatchType.EXACT
# If you ever want stricter matching, change to:
# EVENT_NAME_MATCH_TYPE = Filter.StringFilter.MatchType.EXACT

client = BetaAnalyticsDataClient()

# Output dimensions/metrics (same as Explore)
dimensions = [Dimension(name="linkUrl")]
metrics = [Metric(name="eventCount")]

def _and(*expressions: FilterExpression) -> FilterExpression:
    return FilterExpression(and_group=FilterExpressionList(expressions=list(expressions)))

def _or(*expressions: FilterExpression) -> FilterExpression:
    return FilterExpression(or_group=FilterExpressionList(expressions=list(expressions)))

def build_dimension_filter() -> FilterExpression:
    platform_filter = FilterExpression(
        filter=Filter(
            field_name="platform",
            string_filter=Filter.StringFilter(
                value="Web",
                match_type=Filter.StringFilter.MatchType.EXACT,
            ),
        )
    )

    event_filter = FilterExpression(
        filter=Filter(
            field_name="eventName",
            string_filter=Filter.StringFilter(
                value=EVENT_NAME_VALUE,
                match_type=EVENT_NAME_MATCH_TYPE,
            ),
        )
    )

    # Match Explore: "Page path + query string contains /Pages/default.aspx"
    # Match the homepage path exactly, including capitalization variants.
    # pagePath excludes query strings, so homepage URLs with parameters still match.
    homepage_filter = FilterExpression(
        filter=Filter(
            field_name="pagePath",
            string_filter=Filter.StringFilter(
                value=HOMEPAGE_PATH_CONTAINS,
                match_type=Filter.StringFilter.MatchType.EXACT,
                case_sensitive=False
                ),
            )
        )
    

    return _and(platform_filter, event_filter, homepage_filter)

dimension_filter = build_dimension_filter()

def run_paginated(property_id: str, dims, mets, dim_filter: FilterExpression):
    logger.info("Running GA4 report for property_id=%s, %s→%s", property_id, start_date, end_date)
    all_rows = []

    first_req = RunReportRequest(
        property=f"properties/{property_id}",
        date_ranges=[DateRange(start_date=start_date, end_date=end_date)],
        dimensions=dims,
        metrics=mets,
        limit=PAGE_SIZE,
        dimension_filter=dim_filter,
    )
    first_resp = client.run_report(first_req)
        # Record sampling and data-quality information for each report.
    logger.info(
        "GA4 metadata for %s:\n%s",
        ", ".join(d.name for d in dims),
        first_resp.metadata,
    )
    all_rows.extend(first_resp.rows)

    row_count = first_resp.row_count
    pages = math.ceil(row_count / PAGE_SIZE) if row_count else 1
    logger.info("Initial page returned %s rows (row_count=%s, pages=%s)", len(first_resp.rows), row_count, pages)

    for page in range(1, pages):
        req = RunReportRequest(
            property=f"properties/{property_id}",
            date_ranges=[DateRange(start_date=start_date, end_date=end_date)],
            dimensions=dims,
            metrics=mets,
            limit=PAGE_SIZE,
            offset=page * PAGE_SIZE,
            dimension_filter=dim_filter,
        )
        resp = client.run_report(req)
        all_rows.extend(resp.rows)
        logger.info("Fetched page %s/%s (+%s rows)", page + 1, pages, len(resp.rows))

    return first_resp.dimension_headers, first_resp.metric_headers, all_rows

def coverage_check(property_id: str):
    """
    Proves whether the API returned the full requested date range or got truncated.
    Logs earliest date, latest date, #days, and total eventCount for the same filters.
    """
    dims = [Dimension(name="date")]
    mets = [Metric(name="eventCount")]

    dim_headers, metric_headers, rows = run_paginated(property_id, dims, mets, dimension_filter)

    if not rows:
        logger.warning("Coverage check: no rows returned for date dimension.")
        return

    dates = []
    total = 0
    for r in rows:
        d = r.dimension_values[0].value  # YYYYMMDD
        dates.append(d)
        total += int(r.metric_values[0].value or 0)

    min_d = min(dates)
    max_d = max(dates)

    def fmt_date(yyyymmdd: str) -> str:
        return f"{yyyymmdd[0:4]}-{yyyymmdd[4:6]}-{yyyymmdd[6:8]}"

    returned_start = fmt_date(min_d)
    returned_end = fmt_date(max_d)

    logger.info(
        "Coverage check: requested=%s→%s | returned=%s→%s | days=%s | total_events=%s",
        start_date, end_date, returned_start, returned_end, len(set(dates)), total
    )

    if returned_start > start_date:
        logger.warning(
            "⚠️ Returned data starts at %s (later than requested %s). This suggests truncation/retention or missing older data.",
            returned_start, start_date
        )

def to_dataframe(dim_headers, metric_headers, rows) -> pd.DataFrame:
    dim_names = [h.name for h in dim_headers]
    metric_names = [h.name for h in metric_headers]

    records = []
    for r in rows:
        rec = {}
        for i, d in enumerate(dim_names):
            rec[d] = r.dimension_values[i].value
        for i, m in enumerate(metric_names):
            rec[m] = r.metric_values[i].value
        records.append(rec)

    df = pd.DataFrame.from_records(records)
    if df.empty:
        return pd.DataFrame(columns=["Link URL", "Event count"])

    # Remove blank linkUrl (prevents that giant "(blank)" bucket)
    df["linkUrl"] = df["linkUrl"].fillna("").astype(str)
    df = df[df["linkUrl"].str.len() > 0]

    df["eventCount"] = pd.to_numeric(df["eventCount"], errors="coerce").fillna(0).astype(int)

    out = (
        df.groupby("linkUrl", as_index=False)["eventCount"].sum()
          .sort_values(by="eventCount", ascending=False)
          .rename(columns={"linkUrl": "Link URL", "eventCount": "Event count"})
    )
    return out

def fetch_page_views(property_id: str) -> pd.DataFrame:
    # Collect views across the site, without the homepage-click filters.
    web_filter = FilterExpression(
        filter=Filter(
            field_name="platform",
            string_filter=Filter.StringFilter(
                value="Web",
                match_type=Filter.StringFilter.MatchType.EXACT,
            ),
        )
    )

    _, _, rows = run_paginated(
        property_id,
        [Dimension(name="hostName"), Dimension(name="pagePath")],
        [Metric(name="screenPageViews")],
        web_filter,
    )

    records = [
        {
            "Hostname": row.dimension_values[0].value,
            "Page path": row.dimension_values[1].value,
            "Views": int(row.metric_values[0].value),
        }
        for row in rows
    ]

    df = pd.DataFrame(
        records, columns=["Hostname", "Page path", "Views"]
    )
    if df.empty:
        return df

    # Combine capitalization variants while keeping different hosts separate.
    df["_host_key"] = df["Hostname"].str.casefold()
    df["_path_key"] = df["Page path"].str.casefold()

    return (
        df.groupby(["_host_key", "_path_key"], as_index=False)
        .agg({
            "Hostname": "first",
            "Page path": "first",
            "Views": "sum",
        })
        [["Hostname", "Page path", "Views"]]
        .sort_values("Views", ascending=False)
        .reset_index(drop=True)
    )

def autosize_and_freeze(ws):
    ws.auto_filter.ref = None
    ws.auto_filter = None
    ws.freeze_panes = ws["A2"]
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 12), 110)

def main():
    logger.info("====== START: GA4 Homepage Link Clicks (%s→%s) ======", start_date, end_date)

    results = {}
    for pid, sheet_name in PROPERTIES:
        # 1) Coverage check first (proves 6mo vs 2mo)
        coverage_check(pid)

        # 2) Actual output table
        dim_headers, metric_headers, rows = run_paginated(pid, dimensions, metrics, dimension_filter)
        logger.info("Converting rows to DataFrame for %s (rows=%s)", sheet_name, len(rows))
        out = to_dataframe(dim_headers, metric_headers, rows)
        results[f"{sheet_name} clicks"] = out

        # Add the page-view report to a separate workbook tab.
        page_views = fetch_page_views(pid)
        results[f"{sheet_name} pages"] = page_views

        csv_path = os.path.join(OPTIONAL_DIR, f"{OUTPUT_BASENAME}-{sheet_name}-{date_tag}.csv")
        out.to_csv(csv_path, index=False, encoding="utf-8")
        logger.info("Saved optional CSV: %s", csv_path)

    # 3) Write temp in Optional first, then copy to root
    temp_excel = os.path.join(OPTIONAL_DIR, f"{OUTPUT_BASENAME}-{date_tag}.xlsx")
    logger.info("Writing temp workbook: %s", temp_excel)

    with pd.ExcelWriter(temp_excel, engine="openpyxl") as writer:
        for sheet_name, df in results.items():
            df.to_excel(writer, index=False, sheet_name=sheet_name)

    excel_root = os.path.join(BASE_DIR, f"{OUTPUT_BASENAME}-{date_tag}.xlsx")
    copied = False
    for attempt in range(20):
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

    wb = openpyxl.load_workbook(workbook_path)
    for sheet_name in results.keys():
        autosize_and_freeze(wb[sheet_name])
    wb.save(workbook_path)

    logger.info("✅ Excel saved: %s", workbook_path)
    logger.info("====== DONE: GA4 Homepage Link Clicks ======")
    print(f"✅ Excel file saved as {workbook_path}")
    print(f"Date range requested: {start_date} to {end_date}")
    print(f"Log file: {LOG_PATH}")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        logger.exception("FAILED run: %s", e)
        raise
    finally:
        # Release the GA4 connection when the script finishes.
        client.transport.close()
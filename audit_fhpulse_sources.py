from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from urllib.parse import urlsplit
import csv
import json

import openpyxl
from google.analytics.data_v1beta import BetaAnalyticsDataClient
from google.analytics.data_v1beta.types import (
    DateRange, Dimension, Metric, RunReportRequest,
    Filter, FilterExpression, FilterExpressionList,
)

BASE = Path(__file__).resolve().parent
START, END = date(2026, 4, 16), date(2026, 10, 16)
TAG = "20260416-20261016"
PROPERTY = "properties/351132775"
metadata = []


def string_filter(field, value, match):
    return FilterExpression(filter=Filter(
        field_name=field,
        string_filter=Filter.StringFilter(
            value=value, match_type=match, case_sensitive=False,
        ),
    ))


# Keep the original report's scope and isolate fhpulse destinations.
scope = FilterExpression(and_group=FilterExpressionList(expressions=[
    string_filter("platform", "Web", Filter.StringFilter.MatchType.EXACT),
    string_filter("eventName", "click", Filter.StringFilter.MatchType.EXACT),
    string_filter("pagePath", "/Pages/default.aspx",
                  Filter.StringFilter.MatchType.EXACT),
    string_filter("linkUrl", r"^https?://fhpulse/",
                  Filter.StringFilter.MatchType.PARTIAL_REGEXP),
]))


def fetch(client, start, end, names):
    print(f"Requesting {start} to {end}: {', '.join(names)}", flush=True)
    response = client.run_report(request=RunReportRequest(
        property=PROPERTY,
        date_ranges=[DateRange(start_date=str(start), end_date=str(end))],
        dimensions=[Dimension(name=name) for name in names],
        metrics=[Metric(name="eventCount")],
        dimension_filter=scope,
        limit=100000,
    ), timeout=60, retry=None)

    info = response.metadata
    metadata.append({
        "start": str(start), "end": str(end),
        "dimensions": names, "metadata": str(info),
    })
    sampled = any(
        int(s.samples_read_count) < int(s.sampling_space_size)
        for s in info.sampling_metadatas
    )

    # Retry smaller periods if GA4 reports sampling or an aggregated other row.
    if sampled or info.data_loss_from_other_row:
        if start == end:
            raise RuntimeError(f"GA4 still reports reduced data for {start}.")
        middle = start + (end - start) // 2
        return (
            fetch(client, start, middle, names)
            + fetch(client, middle + timedelta(days=1), end, names)
        )

    if response.row_count > len(response.rows):
        raise RuntimeError("More rows exist than this diagnostic retrieved.")
    if info.subject_to_thresholding:
        print("NOTICE: GA4 marks this query as subject to thresholding.",
              flush=True)

    rows = [
        [value.value for value in row.dimension_values]
        + [int(row.metric_values[0].value)]
        for row in response.rows
    ]
    print(f"  Returned {len(rows)} rows; {sum(r[-1] for r in rows)} clicks",
          flush=True)
    return rows


def counts(rows, url_column):
    result = Counter()
    for row in rows:
        result[row[url_column]] += row[-1]
    return result


def main():
    original = Counter()

    # Read the frozen export for comparison.
    workbook = openpyxl.load_workbook(
        BASE / f"Pulse-homepage-link-clicks-{TAG}.xlsx",
        read_only=True, data_only=True,
    )
    try:
        for url, count, *_ in workbook["Pulse clicks"].iter_rows(
            min_row=2, values_only=True):
            if url and urlsplit(str(url)).hostname == "fhpulse":
                original[str(url)] += int(count or 0)
    finally:
        workbook.close()

    # pageLocation already contains the source hostname.
    names = ["date", "pageLocation", "linkUrl",
             "outbound", "linkId", "linkClasses"]
    detail = []

    with BetaAnalyticsDataClient() as client:
        control = counts(fetch(client, START, END, ["linkUrl"]), 0)
        start = START

        # Short windows reduce sampling risk and show regular progress.
        while start <= END:
            end = min(start + timedelta(days=13), END)
            detail.extend(fetch(client, start, end, names))
            start = end + timedelta(days=1)

        # Derive the hostname so the existing CSV columns stay aligned.
    for row in detail:
        row.insert(2, urlsplit(row[1]).hostname or "")

    actual = counts(detail, 3)
    if actual != control:
        raise RuntimeError(
            "Source details do not match the current destination totals. "
            "Share the console output before drawing conclusions."
        )

    output = BASE / f"fhpulse-click-sources-{TAG}.csv"
    with output.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow([
            "Date", "Recorded source page URL", "Source hostname",
            "Destination URL", "GA4 outbound flag", "Link ID",
            "Link classes", "Clicks",
        ])
        writer.writerows(sorted(detail))

    comparison = BASE / f"fhpulse-count-check-{TAG}.csv"
    with comparison.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Destination URL", "Original report clicks",
                         "Current GA4 clicks", "Source detail clicks"])
        for url in sorted(set(original) | set(control)):
            writer.writerow([url, original[url], control[url], actual[url]])

    print(f"Original report: {sum(original.values())} clicks", flush=True)
    print(f"Current GA4:    {sum(control.values())} clicks", flush=True)
    print(f"Source details: {sum(actual.values())} clicks", flush=True)
    print(f"Matches original report by URL: {actual == original}", flush=True)
    print(f"Saved: {output}", flush=True)
    print(f"Saved: {comparison}", flush=True)


if __name__ == "__main__":
    try:
        main()
    finally:
        (BASE / f"fhpulse-query-metadata-{TAG}.json").write_text(
            json.dumps(metadata, indent=2), encoding="utf-8",
        )
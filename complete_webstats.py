"""Refresh the fixed six-month webstats period and build the report with sources."""
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urlsplit, unquote
import ast
import hashlib
import json
import subprocess
import time
import zipfile

import pandas as pd
from google.analytics.data_v1beta import BetaAnalyticsDataClient
from google.analytics.data_v1beta.types import (
    DateRange, Dimension, Metric, RunReportRequest, Filter,
    FilterExpression, FilterExpressionList, OrderBy,
)

BASE = Path(__file__).resolve().parent
START, END = date(2026, 4, 16), date(2026, 10, 16)
TAG = "20260416-20261016"
PROPERTY = "properties/351132775"
WORK = BASE / "Optional" / f"complete-webstats-{TAG}"
NODE = Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin/node.exe"


def log(message):
    print(message, flush=True)


def key(url):
    return str(url).strip().casefold()


def page_key(host, path):
    return str(host).casefold(), unquote(str(path)).casefold()


def eq(field, value):
    return FilterExpression(filter=Filter(
        field_name=field,
        string_filter=Filter.StringFilter(
            value=value, match_type=Filter.StringFilter.MatchType.EXACT,
            case_sensitive=False,
        ),
    ))


WEB = eq("platform", "Web")
CLICKS = FilterExpression(and_group=FilterExpressionList(expressions=[
    WEB, eq("eventName", "click"), eq("pagePath", "/Pages/default.aspx"),
]))


class Collector:
    def __init__(self, client, work):
        self.client = client
        self.cache = work / "cache" / date.today().isoformat()
        self.cache.mkdir(parents=True, exist_ok=True)
        self.metadata = []

    def fetch(self, label, start, end, dimensions, metric, scope):
        signature = json.dumps([PROPERTY, label, str(start), str(end), dimensions, metric, str(scope)])
        cache_file = self.cache / (hashlib.sha256(signature.encode()).hexdigest()[:20] + ".json")
        if cache_file.exists():
            saved = json.loads(cache_file.read_text(encoding="utf-8"))
            self.metadata.extend(saved["metadata"])
            log(f"  Cached {label}: {start} to {end}; {len(saved['rows']):,} rows")
            return saved["rows"]

        log(f"  Requesting {label}: {start} to {end}")
        rows, response_notes, offset = [], [], 0
        while True:
            response = self.client.run_report(request=RunReportRequest(
                property=PROPERTY,
                date_ranges=[DateRange(start_date=str(start), end_date=str(end))],
                dimensions=[Dimension(name=n) for n in dimensions],
                metrics=[Metric(name=metric)], dimension_filter=scope,
                limit=100000, offset=offset,
                order_bys=[OrderBy(dimension=OrderBy.DimensionOrderBy(dimension_name=n)) for n in dimensions],
            ), timeout=90, retry=None)
            info = response.metadata
            note = {
                "query": label, "start": str(start), "end": str(end),
                "dimensions": dimensions, "offset": offset,
                "metadata": str(info), "subject_to_thresholding": bool(info.subject_to_thresholding),
            }
            sampled = any(int(s.samples_read_count) < int(s.sampling_space_size)
                          for s in info.sampling_metadatas)
            if sampled or info.data_loss_from_other_row:
                if start == end:
                    raise RuntimeError(f"{label}: GA4 still reports reduced data on {start}; report not published.")
                log(f"    Splitting {label} into smaller date windows for complete data")
                middle = start + (end - start) // 2
                return (self.fetch(label, start, middle, dimensions, metric, scope)
                        + self.fetch(label, middle + timedelta(days=1), end, dimensions, metric, scope))
            if getattr(info, "data_truncation_reasons", []):
                raise RuntimeError(f"{label}: GA4 reports truncated data: {info}")
            response_notes.append(note)
            batch = [[v.value for v in r.dimension_values] + [int(r.metric_values[0].value)]
                     for r in response.rows]
            rows.extend(batch)
            offset += len(batch)
            if offset >= response.row_count:
                break
            if not batch:
                raise RuntimeError(f"{label}: pagination ended before all rows were returned")

        self.metadata.extend(response_notes)
        payload = {"rows": rows, "metadata": response_notes}
        temporary = cache_file.with_suffix(".tmp")
        temporary.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        temporary.replace(cache_file)
        log(f"    Returned {len(rows):,} rows; {sum(r[-1] for r in rows):,} events")
        return rows


def reconcile(control, detail, label):
    differences = {str(k): [control[k], detail[k]] for k in set(control) | set(detail)
                   if control[k] != detail[k]}
    if differences:
        path = WORK / (label.replace(" ", "-") + "-differences.json")
        path.write_text(json.dumps(differences, indent=2), encoding="utf-8")
        raise RuntimeError(f"{label}: {len(differences)} totals do not reconcile. Details saved to {path}. Report not published.")
    log(f"Verified {label}: {sum(control.values()):,} events across {len(control):,} destinations")


def prepare_with_existing_mappings(clicks, pages, note):
    """Reuse the existing naming and matching rules without editing its script or outputs."""
    path = BASE / "prepare_webstats.py"
    tree = ast.parse(path.read_text(encoding="utf-8-sig"))
    replacements = {"clicks": "_new_clicks.copy()", "pages": "_new_pages.copy()",
                    "period_note": "_new_note"}
    replaced, body = set(), []
    for node in tree.body:
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            name = node.targets[0].id
            if name in {"clicks", "pages"} and isinstance(node.value, ast.Call) and isinstance(node.value.func, ast.Attribute) and node.value.func.attr == "read_excel":
                node.value = ast.parse(replacements[name], mode="eval").body
                replaced.add(name)
            elif name == "period_note":
                node.value = ast.Name(id="_new_note", ctx=ast.Load())
                replaced.add(name)
            elif name == "OUTPUT_FILE":
                continue
        if isinstance(node, ast.Expr) and isinstance(node.value, ast.Call):
            function = node.value.func
            if isinstance(function, ast.Name) and function.id == "print":
                continue
            if isinstance(function, ast.Attribute) and isinstance(function.value, ast.Name) and function.value.id == "OUTPUT_FILE":
                continue
        body.append(node)
    if replaced != set(replacements):
        raise RuntimeError("The preparation script changed; its input adapter needs review.")
    tree.body = body
    namespace = {"__file__": str(path), "__name__": "_complete_webstats_mapping",
                 "_new_clicks": clicks, "_new_pages": pages, "_new_note": note}
    exec(compile(ast.fix_missing_locations(tree), str(path), "exec"), namespace)
    return namespace["data"], namespace["page_name"], namespace["page_url"]


def source_summary(values):
    values = sorted(values)
    if not values:
        return ""
    if len(values) == 1:
        return values[0] or "Not recorded"
    return f"Multiple recorded sources ({len(values):,}); see source tab"


def assemble(click_control_rows, click_detail_rows, page_control_rows, page_detail_rows, notes):
    click_controls, page_controls = Counter(), Counter()
    click_sources, page_sources = Counter(), Counter()
    click_display, page_display = {}, {}
    for url, count in click_control_rows:
        if str(url).strip():
            click_controls[key(url)] += count
            click_display.setdefault(key(url), url)
    for host, path, count in page_control_rows:
        pk = page_key(host, path)
        page_controls[pk] += count
        page_display.setdefault(pk, (host, path))

    click_source_totals, page_source_totals = Counter(), Counter()
    clicks_from, pages_from = defaultdict(set), defaultdict(set)
    for source, url, outbound, link_id, classes, count in click_detail_rows:
        if str(url).strip():
            ck = key(url)
            click_sources[(ck, source, outbound, link_id, classes)] += count
            click_source_totals[ck] += count
            clicks_from[ck].add(source)
    for host, path, referrer, count in page_detail_rows:
        pk = page_key(host, path)
        page_sources[(pk, referrer)] += count
        page_source_totals[pk] += count
        pages_from[pk].add(referrer)
    reconcile(click_controls, click_source_totals, "Click sources")
    reconcile(page_controls, page_source_totals, "Page sources")

    clicks = pd.DataFrame([[click_display[k], n] for k, n in click_controls.items()],
                          columns=["Link URL", "Event count"])
    pages = pd.DataFrame([[*page_display[k], n] for k, n in page_controls.items()],
                         columns=["Hostname", "Page path", "Views"])
    period_note = ("Fixed reporting period 16 Apr to 16 Oct 2026, refreshed from GA4. "
                   "Source tabs contain recorded click pages and page-view referrers. "
                   "Page URLs use HTTPS with recorded host/path; query strings were not collected for page totals.")
    data, make_page_name, make_page_url = prepare_with_existing_mappings(clicks, pages, period_note)
    combined, click_sheet, page_sheet = data["sheets"]
    click_names = {key(r[1]): r[0] for r in click_sheet["rows"]}

    def pk_from_url(url):
        if not url:
            return page_key("(other)", "(other)")
        parsed = urlsplit(url)
        return page_key(parsed.hostname or "", parsed.path)

    page_names = {k: (make_page_name(*display), make_page_url(*display))
                  for k, display in page_display.items()}

    def referrers_for_url(url):
        if url:
            return pages_from.get(pk_from_url(url), set())
        values = set()
        for pk, (_, page_url) in page_names.items():
            if not page_url:
                values.update(pages_from.get(pk, set()))
        return values
    click_sheet["headers"].append("Recorded click source page")
    for row in click_sheet["rows"]:
        row.append(source_summary(clicks_from[key(row[1])]))
    page_sheet["headers"].append("Referring page for views")
    for row in page_sheet["rows"]:
        row.append(source_summary(referrers_for_url(row[1])))
    combined["headers"].extend(["Recorded click source page", "Referring page for views"])
    for row in combined["rows"]:
        sources = set()
        for url in row[4].split(" ; "):
            sources.update(clicks_from.get(key(url), set()))
        referrals = referrers_for_url(row[5]) if row[3] is not None else set()
        row.extend([source_summary(sources), source_summary(referrals)])

    click_rows = [[click_names[k], click_display[k], source or "Not recorded", n,
                   outbound, link_id, classes]
                  for (k, source, outbound, link_id, classes), n in click_sources.items()]
    click_rows.sort(key=lambda r: (-r[3], r[0].casefold(), r[2]))
    page_rows = [[*page_names[k], referrer or "Not recorded", n, *page_display[k]]
                 for (k, referrer), n in page_sources.items()]
    page_rows.sort(key=lambda r: (-r[3], r[0].casefold(), r[2]))
    data["sheets"].extend([
        {"name": "Click sources", "headers": ["App name", "Clicked destination URL", "Recorded source page URL", "Clicks", "Outbound", "Link ID", "Link classes"], "rows": click_rows},
        {"name": "Page sources", "headers": ["Page name", "Page URL", "Referring page URL", "Views", "Recorded page hostname", "Recorded page path"], "rows": page_rows},
    ])
    old = json.loads((BASE / "six_month_review_data.json").read_text(encoding="utf-8"))["summary"]
    thresholding = any(m.get("subject_to_thresholding") for m in notes)
    explanation = [
        ["Reporting period", "16 April to 16 October 2026 inclusive. The original period is fixed, not extended through today."],
        ["Refresh", f"Collected using GA4 results available on {date.today().isoformat()}. Counts may differ from the earlier export collected before 16 October data was fully processed."],
        ["Click source", "The pageLocation recorded on a click event is the page on which GA4 logged that click. Click URL is its destination."],
        ["Click scope", "Web; event name click; exact page path /Pages/default.aspx ignoring case. Every recorded destination is included; there is no fhpulse-only filter."],
        ["Outbound clicks", "GA4 automatically measures outbound links when Enhanced Measurement is enabled. Internal FH addresses can be outbound when the hostname differs. These counts are not restricted to a particular quick-link button."],
        ["Page-view source", "Referring page URL is pageReferrer recorded with page-view statistics: the previous page URL available to GA4. It is different from the click source page."],
        ["Missing sources", "Not recorded, (not set), and other unavailable values do not prove direct traffic. Missing referrers remain visible rather than being replaced with an assumed source."],
        ["Multiple sources", "The main tabs identify destinations with multiple sources. Each recorded source and its count appears in the Click sources or Page sources tab."],
        ["Capitalization", "Destination URL and page capitalization variations are combined using the original report rules. Recorded source and referrer strings are preserved in the detail tabs."],
        ["Total activity", "Homepage clicks plus Pulse page views. This is an activity total, not distinct people or visits; the same navigation can contribute a click and a view."],
        ["Earlier export", f"{old['homepage_clicks']:,} homepage clicks and {old['page_views']:,} page views."],
        ["Refreshed totals", f"{sum(click_controls.values()):,} homepage clicks and {sum(page_controls.values()):,} page views."],
        ["Reconciliation", "PASS: every destination's click-source counts match its refreshed click total. PASS: every page's referring-source counts match its refreshed view total. Source rows are not added again to Total activity."],
        ["Query quality", "GA4 marked some queries as subject to thresholding; counts shown reconcile to control queries." if thresholding else "Accepted queries reported no sampling, other-row data loss, truncation or thresholding flags. Larger affected date windows are automatically split before accepting results."],
        ["Element details", "Link ID and Link classes are recorded HTML attributes. A blank or shared value does not identify a unique button or homepage component."],
        ["Definitions", "https://support.google.com/analytics/answer/13566436?hl=en ; https://developers.google.com/analytics/devguides/reporting/data/v1/api-schema"],
    ]
    data["sheets"].append({"name": "Report notes", "headers": ["Topic", "Explanation"], "rows": explanation})
    data["summary"].update(click_source_rows=len(click_rows), page_source_rows=len(page_rows),
                           source_checks="All destination and page totals reconcile")
    return data


def verify_saved_workbook(path, data):
    import openpyxl

    # Accept an abnormal exporter exit only when the fresh file is fully intact.
    with zipfile.ZipFile(path) as archive:
        if archive.testzip() is not None:
            raise RuntimeError("The saved Excel package failed its integrity check.")
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if workbook.sheetnames != [s["name"] for s in data["sheets"]]:
            raise RuntimeError("The saved workbook has unexpected worksheets.")
        for sheet in data["sheets"]:
            rows = workbook[sheet["name"]].iter_rows(values_only=True)
            if list(next(rows, ())) != sheet["headers"]:
                raise RuntimeError(f"Column validation failed: {sheet['name']}")
            for number, expected in enumerate(sheet["rows"], 2):
                actual = next(rows, None)
                if actual is None or list(actual) != [None if v == "" else v for v in expected]:
                    raise RuntimeError(f"Cell validation failed: {sheet['name']} row {number}")
            if next(rows, None) is not None:
                raise RuntimeError(f"Unexpected extra rows: {sheet['name']}")
            log(f"Verified saved worksheet: {sheet['name']}")
    finally:
        workbook.close()


def main():
    WORK.mkdir(parents=True, exist_ok=True)
    old = json.loads((BASE / "six_month_review_data.json").read_text(encoding="utf-8"))
    if not NODE.exists():
        raise RuntimeError(f"Bundled Node runtime was not found: {NODE}")
    totals, clicks, pages, page_sources = [], [], [], []
    with BetaAnalyticsDataClient() as client:
        collector = Collector(client, WORK)
        try:
            start = START
            while start <= END:
                end = min(start + timedelta(days=13), END)
                log(f"Window {start} to {end}")
                totals.extend(collector.fetch("Click totals", start, end, ["linkUrl"], "eventCount", CLICKS))
                clicks.extend(collector.fetch("All click sources", start, end, ["pageLocation", "linkUrl", "outbound", "linkId", "linkClasses"], "eventCount", CLICKS))
                pages.extend(collector.fetch("Page view totals", start, end, ["hostName", "pagePath"], "screenPageViews", WEB))
                page_sources.extend(collector.fetch("All page-view sources", start, end, ["hostName", "pagePath", "pageReferrer"], "screenPageViews", WEB))
                start = end + timedelta(days=1)
        finally:
            (WORK / "query-metadata.json").write_text(json.dumps(collector.metadata, indent=2), encoding="utf-8")

    data = assemble(totals, clicks, pages, page_sources, collector.metadata)
    prepared = WORK / "webstats-with-sources-data.json"
    prepared.write_text(json.dumps(data, ensure_ascii=False, allow_nan=False), encoding="utf-8")
    log(json.dumps(data["summary"], indent=2))
    log("Building the complete Excel report...")
    build_started = time.time()
    result = subprocess.run([str(NODE), str(BASE / "build_webstats_with_sources.mjs"), str(prepared)], cwd=BASE, check=False)
    if result.returncode:
        output = BASE / f"Pulse-Webstats-With-Sources-{TAG}.xlsx"
        if (result.returncode & 0xFFFFFFFF) != 0xC0000409 or not output.exists() or output.stat().st_mtime < build_started - 1:
            raise subprocess.CalledProcessError(result.returncode, result.args)
        log("Exporter reported a Windows exit error after saving. Checking the complete saved workbook...")
        verify_saved_workbook(output, data)
        log("The fresh saved workbook passed every integrity and cell check.")
    log("COMPLETE: Pulse-Webstats-With-Sources-20260416-20261016.xlsx")


if __name__ == "__main__":
    main()

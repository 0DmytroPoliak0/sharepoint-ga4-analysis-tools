import json
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BASE_DIR.parent

SOURCE_FILE = BASE_DIR / (
    "Pulse-homepage-link-clicks-20260416-20261016.xlsx"
)
PREVIOUS_DIR = BASE_DIR
MAPPING_FILE = BASE_DIR / "Pulse-Quick-Links-Comparison-20260901-20260930.csv"
MAPPING_FILE = (
    PROJECT_DIR
    / "outputs"
    / "pulse-quick-links-20261006"
    / "Pulse-Quick-Links-Comparison-20260901-20260930.csv"
)

# Read the new counts from the completed export.
print("Loading six-month data...", flush=True)
clicks = pd.read_excel(SOURCE_FILE, sheet_name="Pulse clicks")
pages = pd.read_excel(SOURCE_FILE, sheet_name="Pulse pages")

# Reuse previous names and mappings, without reusing September's counts.
previous = json.loads(
    (PREVIOUS_DIR / "broad_review_data.json").read_text(encoding="utf-8")
)

from urllib.parse import quote, unquote, urlsplit

# Reuse previous names and confirmed mappings, not previous counts.
mapping_rows = pd.read_csv(
    MAPPING_FILE, keep_default_na=False
).to_dict("records")

known_links = {}
page_names = {}


def link_key(url):
    return str(url).strip().casefold()


def page_key(host, path):
    return ("page", str(host).casefold(), unquote(str(path)).casefold())


def page_url(host, path):
    if host == "(other)" or path == "(other)":
        return ""
    return "https://" + str(host) + quote(
        str(path), safe="/%:@!$&'()*+,;=-._~"
    )


# Recover the page names identified in our previous analysis.
for old in previous["pageTop50"] + previous["shortlist"]:
    if old["page_path"]:
        page_names[unquote(old["page_path"]).casefold()] = old["name"]

for item in mapping_rows:
    aliases = [item["Original homepage tile URL"]]
    aliases += item["Matched GA4 click URLs"].split(" ; ")
    info = item["Corresponding legacy Pulse page URL"]

    for alias in aliases:
        # Truncated URLs should not automatically inherit a page match.
        if alias and len(alias) != 100:
            known_links[link_key(alias)] = (item["Title"], info)

for old in previous["clickTop50"]:
    if not old["provisional"] and len(old["raw_url"]) != 100:
        info = (
            "https://pulse" + old["page_path"]
            if old["page_path"] else ""
        )
        known_links.setdefault(
            link_key(old["raw_url"]), (old["name"], info)
        )


def page_name(host, path):
    if host == "(other)" or path == "(other)":
        return "Unassigned views"

    decoded = unquote(str(path))
    if decoded.casefold() in page_names:
        return page_names[decoded.casefold()]

    parts = decoded.strip("/").split("/")
    if parts[-1].casefold() == "default.aspx":
        return (
            parts[-3].replace("-", " ")
            if len(parts) >= 3 else str(host) + " home"
        )
    return (
        parts[-1].removesuffix(".aspx").replace("-", " ")
        or str(host)
    )


click_total = int(clicks["Event count"].sum())
view_total = int(pages["Views"].sum())

# Combine capitalization variants, retaining an original URL for display.
clicks = (
    clicks.assign(_key=clicks["Link URL"].map(link_key))
    .groupby("_key", as_index=False)
    .agg({"Link URL": "first", "Event count": "sum"})
    [["Link URL", "Event count"]]
    .sort_values("Event count", ascending=False)
)

headers = [
    "Link name", "Total activity", "Homepage clicks", "Pulse page views",
    "Click URL", "Pulse page URL", "Comments",
]
combined = {}
click_rows = []
page_rows = []


def ensure_row(key, name, info=""):
    return combined.setdefault(key, {
        "Link name": name,
        "Homepage clicks": None,
        "Pulse page views": None,
        "Click URL": "",
        "Pulse page URL": info,
        "Comments": "",
    })


# Allocate each page's views once, including the unassigned bucket.
for host, path, count in pages.itertuples(index=False, name=None):
    name = page_name(host, path)
    info = page_url(host, path)
    comment = (
        "GA4 (other) bucket; individual pages are unidentified."
        if not info else ""
    )

    row = ensure_row(page_key(host, path), name, info)
    row["Pulse page views"] = (
        row["Pulse page views"] or 0
    ) + int(count)
    row["Comments"] = comment
    page_rows.append([name, info, int(count), comment])

# Match clicks to confirmed pages; retain unmatched destinations.
for url, count in clicks.itertuples(index=False, name=None):
    parts = urlsplit(url)
    name, info = known_links.get(
        link_key(url), (parts.hostname or url, "")
    )
    comment = ""

    if info:
        target = urlsplit(info)
        key = page_key(target.hostname or "", target.path)
        comment = (
            "Matched to the corresponding Pulse page; "
            "views measure that page."
        )
    elif (parts.hostname or "").casefold() in {
        "pulse", "intranet.example.org"
    }:
        key = page_key(parts.hostname, parts.path)
        info = page_url(parts.hostname, parts.path)
    else:
        key = ("link", link_key(url))

    if len(url) == 100:
        comment += (
            " Recorded URL is 100 characters; check for truncation."
        )

    row = ensure_row(key, name, info)
    if link_key(url) in known_links:
        row["Link name"] = name

    row["Homepage clicks"] = (
        row["Homepage clicks"] or 0
    ) + int(count)
    row["Click URL"] = " ; ".join(
        filter(None, [row["Click URL"], url])
    )

    if comment.strip() and comment.strip() not in row["Comments"]:
        row["Comments"] = " ".join(
            filter(None, [row["Comments"], comment.strip()])
        )

    click_rows.append([name, url, int(count), comment.strip()])

# Add the available counts into one total for ranking.
for row in combined.values():
    row["Total activity"] = (
        (row["Homepage clicks"] or 0)
        + (row["Pulse page views"] or 0)
    )

ordered = sorted(
    combined.values(),
    key=lambda row: (
        -row["Total activity"],
        row["Link name"].casefold(),
    ),
)

assert sum(row["Total activity"] for row in ordered) == (
    click_total + view_total
)

# Joining must not lose or duplicate either measurement.
assert sum(row["Homepage clicks"] or 0 for row in ordered) == click_total
assert sum(row["Pulse page views"] or 0 for row in ordered) == view_total
assert sum(row[2] for row in click_rows) == click_total
assert sum(row[2] for row in page_rows) == view_total

period_note = (
    "Requested 16 Apr–16 Oct 2026. Click data returned through "
    "15 Oct at collection. Queries reported no sampling. "
    "Page URLs use HTTPS with recorded host/path; "
    "query strings were not collected."
)
ordered[0]["Comments"] = " ".join(
    filter(None, [ordered[0]["Comments"], period_note])
)

data = {
    "sheets": [
        {
            "name": "Combined stats",
            "headers": headers,
            "rows": [[row[h] for h in headers] for row in ordered],
        },
        {
            "name": "Homepage clicks",
            "headers": ["App name", "Link URL", "Clicks", "Comments"],
            "rows": click_rows,
        },
        {
            "name": "Pulse pages",
            "headers": ["Page name", "Page URL", "Views", "Comments"],
            "rows": page_rows,
        },
    ],
    "summary": {
        "combined_rows": len(ordered),
        "click_rows": len(click_rows),
        "page_rows": len(page_rows),
        "homepage_clicks": click_total,
        "page_views": view_total,
    },
}

# Save prepared data separately, preserving the previous report.
OUTPUT_FILE = PREVIOUS_DIR / "six_month_review_data.json"
OUTPUT_FILE.write_text(
    json.dumps(data, ensure_ascii=False, allow_nan=False),
    encoding="utf-8",
)

print(json.dumps(data["summary"], indent=2), flush=True)
print(f"Prepared data saved: {OUTPUT_FILE}", flush=True)
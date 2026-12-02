#!/usr/bin/env python3
"""
Convert VLOP DSA report CSVs/xlsx (tables 3-11) to compact JSON for the krMaynard dashboard.
Usage: python3 convert.py
Output: ./vlop-dsa.json
"""

import csv
from datetime import date
import hashlib
import math
import subprocess
from functools import lru_cache
from urllib.parse import quote
import json
import re
from pathlib import Path

import openpyxl
import xlrd

REPORTS_DIR = Path(__file__).parent
OUT_FILE = REPORTS_DIR / "vlop-dsa.json"

# Each entry has a name, platform, and a CSV directory or workbook path.
SERVICE_DEFS = [
    {"name": "Google Maps",      "dir":  "google/maps",            "platform": "Google", "surfaces": True},
    {"name": "Google Play",      "dir":  "google/play",            "platform": "Google", "surfaces": True},
    {"name": "Google Search",    "dir":  "google/search",          "platform": "Google", "surfaces": True},
    {"name": "Google Shopping",  "dir":  "google/shopping",        "platform": "Google", "surfaces": True},
    {"name": "Multi-Services",   "dir":  "google/multi-services",  "platform": "Google", "surfaces": True},
    {"name": "YouTube",          "dir":  "google/youtube",         "platform": "Google", "surfaces": True},
    {"name": "X",                "dir":  "x",                      "platform": "X"},
    {"name": "TikTok",           "dir":  "tiktok",                 "platform": "TikTok"},
    {"name": "Facebook",         "dir":  "meta/facebook",          "platform": "Meta"},
    {"name": "Instagram",        "dir":  "meta/instagram",         "platform": "Meta"},
    {"name": "Pinterest",        "dir":  "pinterest",              "platform": "Pinterest"},
    {"name": "AliExpress",       "dir":  "aliexpress",             "platform": "Alibaba"},
    {"name": "Amazon",           "dir":  "amazon",                 "platform": "Amazon"},
    {"name": "LinkedIn",         "dir":  "microsoft/linkedin",     "platform": "Microsoft"},
    {"name": "Booking.com",      "dir":  "booking-com",            "platform": "Booking.com"},
    # Apple's only designated VLOP is the App Store; its other products
    # (Apple Books, iCloud Storage, Apple Podcasts) are not DSA-designated and
    # are excluded from the dataset.
    {"name": "App Store",        "xlsx": "apple/app-store.xlsx",   "platform": "Apple"},
    {"name": "Bing",             "xlsx": "microsoft/bing.xlsx",    "platform": "Microsoft"},
    {"name": "SHEIN",            "xlsx": "shein.xlsx",             "platform": "Shein"},
    {"name": "Zalando",          "dir":  "zalando",                "platform": "Zalando"},
    {"name": "Temu",             "dir":  "temu",                   "platform": "Temu"},
    {"name": "Snapchat",         "xlsx": "snapchat.xlsx",          "platform": "Snap"},
    {"name": "WhatsApp Channels","dir":  "whatsapp-channels",      "platform": "Meta"},
    # Adult-content VLOPs (designated Dec 2023 / Jul 2024). Stripchat was de-designated
    # in 2025 and is intentionally excluded.
    {"name": "Pornhub",          "dir":  "pornhub",               "platform": "Aylo"},
    {"name": "XVideos",          "dir":  "xvideos",               "platform": "WebGroup Czech Republic"},
    {"name": "XNXX",             "dir":  "xnxx",                  "platform": "NKL Associates"},
    {"name": "Wikipedia",        "xls":  "wikimedia/wikipedia-2026-h1.xls", "platform": "Wikimedia Foundation"},
]

services = []
service_platforms = []
categories = []
sections = []
indicators = []
scopes = []
surfaces = ["All"]  # report surface/breakdown for t6/t7/t8 rows; index 0 = no breakdown

t3_rows = []
t4_rows = []
t5_rows = []
t6_rows = []
t7_rows = []
t8_rows = []
t9_rows = []
t10_rows = []
t11_rows = []


def intern(lst, val):
    if val not in lst:
        lst.append(val)
    return lst.index(val)


# Google publishes tables 6/7 as several disjoint sub-reports per service
# (organic "Core", "Ads", and for Search a breakdown by action level). The
# suffix on the filename identifies the surface.
TABLE_STEM = {3: "member_states_orders", 4: "notices", 5: "own_initiative_illegal",
              6: "own_initiative_TC", 7: "appeals_and_recidivism",
              8: "automated_means", 9: "human_resources", 10: "AMAR",
              11: "qualitative"}
SURFACE_SUFFIX = {
    "_Ads": "Ads",
    "_Domain_Level_Actions": "Domain-level",
    "_Entity_Level_Actions": "Entity-level",
    "_Host_Level_Actions": "Host-level",
    "_Image_Level_Removals": "Image-level",
    "_Partner_Feed_Domain_Lvl_Action": "Partner feed (domain)",
    "_Partner_Feed_Item_Level_Action": "Partner feed (item)",
    "_Profile_Level_Suspensions": "Profile-level",
    "_Review_Level_Actions": "Review-level",
    "_URL_Level_Removals": "URL-level",
}


def _surface_label(path, n):
    rest = path.stem
    prefix = f"{n}_"
    if rest.startswith(prefix):
        rest = rest[len(prefix):]
    stem = TABLE_STEM.get(n, "")
    if rest == stem:
        return "Core"
    suffix = rest[len(stem):] if rest.startswith(stem) else "_" + rest
    return SURFACE_SUFFIX.get(suffix, suffix.strip("_").replace("_", " ") or "Core")


def table_files(d, n, surfaced=False):
    patterns = [f"{n}_*.csv", f"*- {n}_*.csv", f"*{n}. *.csv"]
    matches = sorted({p for pattern in patterns for p in d.glob(pattern)})
    if not matches:
        raise FileNotFoundError(f"{d}: missing Annex I table {n}")
    if len(matches) == 1:
        return [(matches[0], "All")]
    if surfaced and n in (6, 7, 8):
        files = [(p, _surface_label(p, n)) for p in matches]
        if len({surface for _, surface in files}) == len(files):
            return files
    if d.name == "x" and n in (3, 6, 8) and len(matches) == 2:
        corrected = [p for p in matches if "_FINAL_Corrected.xlsx - " in p.name]
        if len(corrected) == 1 and "_FINAL.xlsx - " in next(p.name for p in matches if p != corrected[0]):
            return [(corrected[0], "All")]
    raise ValueError(f"Ambiguous source edition for {d}, table {n}: {matches}")


def parse_num(val):
    if val is None or val == '':
        return None
    if isinstance(val, (int, float)):
        try:
            return int(val) if float(val) == int(val) else float(val)
        except (ValueError, OverflowError):
            return None
    val = str(val).strip()
    if "," in val:
        if not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", val):
            return None
        val = val.replace(",", "")
    if val == "":
        return None
    try:
        f = float(val)
        if not math.isfinite(f):
            return None
        return int(f) if f == int(f) else f
    except ValueError:
        return None


def read_csv(path):
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(path, encoding=enc) as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Could not decode {path}")


def read_xls_sheet(xls_path, sheet_name):
    """Read a named sheet from a legacy .xls file as a list of dicts."""
    wb = xlrd.open_workbook(str(xls_path))
    if sheet_name not in wb.sheet_names():
        return []
    ws = wb.sheet_by_name(sheet_name)
    if ws.nrows < 1:
        return []
    headers = [str(ws.cell_value(0, c)).strip() for c in range(ws.ncols)]
    result = []
    for r in range(1, ws.nrows):
        d = {}
        for c, h in enumerate(headers):
            v = ws.cell_value(r, c)
            d[h] = v if v != '' else None
        result.append(d)
    return result


def read_xlsx_sheet(xlsx_path, sheet_name):
    """Read a named sheet from an xlsx as a list of dicts (same contract as read_csv)."""
    # Preserve rich-text runs so publisher corrections such as SHEIN's
    # strikethrough "50" followed by the replacement "45" do not flatten into
    # the unparsable string "50 45".
    wb = openpyxl.load_workbook(
        xlsx_path, read_only=True, data_only=True, rich_text=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return []
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []
    headers = [str(h).strip() if h is not None else '' for h in rows[0]]
    result = []
    for row in rows[1:]:
        d = {}
        for i, h in enumerate(headers):
            d[h] = _xlsx_current_value(row[i]) if i < len(row) else None
        result.append(d)
    return result


def _xlsx_current_value(value):
    """Return the current value from a numeric rich-text correction.

    Some corrected workbooks retain the old and new number as separate inline
    runs. The publisher puts the replacement last; normal prose rich text is
    joined in full rather than truncated.
    """
    if not isinstance(value, openpyxl.cell.rich_text.CellRichText):
        return value
    parts = [part.text if hasattr(part, "text") else str(part) for part in value]
    if len(parts) > 1 and all(re.fullmatch(r"[\s\d.,%+\-]+", part) for part in parts):
        return parts[-1].strip()
    return "".join(parts)


class SourceRow(dict):
    """Track publisher columns read by the normalizer."""
    def __init__(self, values):
        super().__init__(values)
        self.used = set()

    def __getitem__(self, key):
        self.used.add(key)
        return super().__getitem__(key)


def get(row, *keys):
    for k in keys:
        if k in row:
            return row[k]
        k2 = k.strip()
        for rk in row:
            if rk.strip() == k2:
                return row[rk]
    return None


def any_numeric(vals):
    return any(v is not None for v in vals)


def process_t3(svc_idx, rows):
    for row in rows:
        cat = str(get(row, "Category of illegal content") or "").strip()
        if not cat:
            continue
        scope_val = str(get(row, "Scope") or "").strip()
        orders_act = parse_num(get(row, "Number of orders to act against illegal content received"))
        items = parse_num(get(row, "Number of specific items of information included in the total number of orders to act against illegal content"))
        orders_info = parse_num(get(row, "Number of orders to provide information"))
        nums = [orders_act, items, orders_info]
        if not any_numeric(nums):
            continue
        t3_rows.append([svc_idx, intern(categories, cat), intern(scopes, scope_val),
                         orders_act, items, orders_info])


def process_t4(svc_idx, rows):
    for row in rows:
        cat = str(get(row, "Category of illegal content") or "").strip()
        if not cat:
            continue
        notices = parse_num(get(row, "Number of notices received ", "Number of notices received"))
        tf_notices = parse_num(get(row, "Number of notices received from Trusted flaggers"))
        items = parse_num(get(row, "Number of specific items of information included in the total number of notices"))
        tf_items = parse_num(get(row, "Number of specific items of information included in the total number of notices by Trusted Flaggers (Trusted Flagger notices)"))
        median = parse_num(get(row, "Median time to take action"))
        tf_median = parse_num(get(row, "Median time to take action (Trusted Flagger notices)"))
        act_law = parse_num(get(row, "Number of actions taken on the basis of the law"))
        tf_act_law = parse_num(get(row, "Number of actions taken on the basis of the law (Trusted Flagger notices)"))
        act_tc = parse_num(get(row, "Number of actions taken on the basis of the terms and conditions of the service"))
        tf_act_tc = parse_num(get(row, "Number of actions taken on the basis of the terms and conditions of the service (Trusted Flagger notices)"))
        nums = [notices, tf_notices, items, tf_items, median, tf_median, act_law, tf_act_law, act_tc, tf_act_tc]
        if not any_numeric(nums):
            continue
        t4_rows.append([svc_idx, intern(categories, cat),
                         notices, tf_notices, items, tf_items,
                         median, tf_median,
                         act_law, tf_act_law, act_tc, tf_act_tc])


def process_t5_t6(svc_idx, rows, cat_key, out_rows, surface=None):
    for row in rows:
        cat = str(get(row, cat_key) or "").strip()
        if not cat:
            continue
        measures = parse_num(get(row, "Number of measures taken at the provider's own initiative ", "Number of measures taken at the provider's own initiative"))
        automated = parse_num(get(row, "Number of measures taken after detection with solely automated means ", "Number of measures taken after detection with solely automated means"))
        removal = parse_num(get(row, "Visibility restriction Removal"))
        disable = parse_num(get(row, "Visibility restriction Disable"))
        demoted = parse_num(get(row, "Visibility restriction Demoted"))
        age_restr = parse_num(get(row, "Visibility restriction Age restricted"))
        interaction = parse_num(get(row, "Visibility restriction Interaction restricted"))
        labelled = parse_num(get(row, "Visibility restriction Labelled ", "Visibility restriction Labelled"))
        vis_other = parse_num(get(row, "Visibility restriction Other"))
        mon_susp = parse_num(get(row, "Monetary restriction Suspension"))
        mon_term = parse_num(get(row, "Monetary restriction Termination"))
        mon_other = parse_num(get(row, "Monetary restriction Other"))
        svc_susp = parse_num(get(row, "Provision of the service Suspension"))
        svc_term = parse_num(get(row, "Provision of the service Termination"))
        acc_susp = parse_num(get(row, "Account restriction Suspension"))
        acc_term = parse_num(get(row, "Account restriction Termination"))
        nums = [measures, automated, removal, disable, demoted, age_restr, interaction,
                labelled, vis_other, mon_susp, mon_term, mon_other, svc_susp, svc_term,
                acc_susp, acc_term]
        if not any_numeric(nums):
            continue
        out = [svc_idx, intern(categories, cat),
               measures, automated,
               removal, disable, demoted, age_restr, interaction, labelled, vis_other,
               mon_susp, mon_term, mon_other,
               svc_susp, svc_term,
               acc_susp, acc_term]
        if surface is not None:
            out.append(intern(surfaces, surface))
        out_rows.append(out)


def process_t7(svc_idx, rows, surface="All"):
    for row in rows:
        section = str(get(row, "Section") or "").strip()
        indicator = str(get(row, "Indicator") or "").strip()
        scope_val = str(get(row, "Scope") or "").strip()
        value = parse_num(get(row, "Value"))
        if not section or not indicator or value is None:
            continue
        t7_rows.append([svc_idx, intern(sections, section),
                         intern(indicators, indicator),
                         intern(scopes, scope_val), value,
                         intern(surfaces, surface)])


def process_t8(svc_idx, rows, surface="All"):
    for row in rows:
        section = str(get(row, "Section") or "").strip()
        indicator = str(get(row, "Indicator") or "").strip()
        scope_val = str(get(row, "Scope") or "").strip()
        raw_val = get(row, "Value")
        value = parse_num(raw_val)
        if not section or not indicator or value is None and not qualified_value(raw_val):
            continue
        t8_rows.append([svc_idx, intern(sections, section),
                         intern(indicators, indicator),
                         intern(scopes, scope_val), value,
                         intern(surfaces, surface)])


def process_t9(svc_idx, rows):
    last_section = ""
    last_indicator = ""
    for row in rows:
        section = str(get(row, "Section") or "").strip()
        indicator = str(get(row, "Indicator") or "").strip()
        if section:
            last_section = section
        else:
            section = last_section
        if indicator:
            last_indicator = indicator
        else:
            indicator = last_indicator
        scope_val = str(get(row, "Scope") or "").strip()
        value = parse_num(get(row, "Value"))
        if not section or not indicator or value is None:
            continue
        t9_rows.append([svc_idx, intern(sections, section),
                         intern(indicators, indicator),
                         intern(scopes, scope_val), value])


def qualified_value(raw):
    """Bounds remain in the publisher's units. An inequality has no midpoint."""
    text = str(raw or "").strip()
    number = r"(\d+(?:[.,]\d+)?)"
    interval = re.fullmatch(number + r"\s*[-–]\s*" + number, text)
    if interval:
        low, high = (float(x.replace(",", ".")) for x in interval.groups())
        if low <= high:
            return ("range", low, high)
    bound = re.fullmatch(r"(>=|<=|>|<|≥|≤)\s*" + number, text)
    if bound:
        op, magnitude = bound.groups()
        value = float(magnitude.replace(",", "."))
        return (op, value, None) if op in (">", ">=", "≥") else (op, None, value)
    return None


def parse_amar_val(raw):
    if raw is None or qualified_value(raw):
        return None
    text = str(raw).strip()
    if isinstance(raw, str) and re.fullmatch(r"\d{1,3}(?:\.\d{3})+", text):
        text = text.replace(".", "")
    multiplier = {"K": 1000, "M": 1000000, "B": 1000000000}.get(text[-1:].upper())
    number = parse_num(text[:-1] if multiplier else text)
    if number is None:
        return None
    value = number * (multiplier or 1)
    return int(value) if math.isfinite(value) and value >= 0 and value == int(value) else None


def process_t10(svc_idx, rows):
    # t10 row: [svcIdx, scopeIdx, value]
    for row in rows:
        scope_val = str(get(row, "Scope") or "").strip()
        if not scope_val:
            continue
        value = parse_amar_val(get(row, "Value"))
        if value is None and not qualified_value(get(row, "Value")):
            continue
        t10_rows.append([svc_idx, intern(scopes, scope_val), value])


def process_t11(svc_idx, rows):
    # t11 row: [svcIdx, indicatorIdx, value]
    for row in rows:
        ind = str(get(row, "Indicator") or "").strip()
        ind = ind.replace('’', "'").replace('‘', "'").replace('\xa0', ' ').rstrip()
        if not ind:
            continue
        value = str(get(row, "Value") or "").strip()
        if not value:
            continue
        t11_rows.append([svc_idx, intern(indicators, ind), value])


def build_category_labels():
    google_maps_dir = next((s["dir"] for s in SERVICE_DEFS if "Google Maps" in s.get("name", "")), None)
    if not google_maps_dir:
        return {}
    label_path = REPORTS_DIR / google_maps_dir / "2_categories_names.csv"
    labels = {}
    if label_path.exists():
        for row in read_csv(label_path):
            code = (row.get("Category of illegal content / incompatible with the terms and conditions") or "").strip()
            desc = (row.get("Category description") or "").strip()
            if code and desc:
                labels[code] = desc
    return labels


SHEETS = ("3_member_states_orders", "4_notices", "5_own_initiative_illegal",
          "6_own_initiative_TC", "7_appeals_and_recidivism", "8_automated_means",
          "9_human_resources", "10_AMAR", "11_qualitative")


@lru_cache(maxsize=None)
def source_edition(path):
    relative = str(path.relative_to(REPORTS_DIR))
    revision = subprocess.check_output(
        ["git", "log", "-1", "--format=%H", "--", relative], cwd=REPORTS_DIR, text=True
    ).strip()
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    if not revision or subprocess.run(
        ["git", "diff", "--quiet", revision, "--", relative], cwd=REPORTS_DIR
    ).returncode:
        raise ValueError(f"Archive the exact publisher file before building: {relative}")
    return digest, f"https://github.com/krmayn/dsa-transparency-data/blob/{revision}/{quote(relative)}"


def check_period(reported, expected):
    if not reported or "YYYY" in str(reported):
        return "period_from_filing"
    if reported == expected:
        return None
    try:
        start, end = (date.fromisoformat(part) for part in reported.split("/"))
        first, last = (date.fromisoformat(part) for part in expected.split("/"))
    except (ValueError, AttributeError):
        return "invalid_source_period"
    if start > end:
        return "invalid_source_period"
    if end < first or start > last:
        return "outside_reporting_period"
    return "different_coverage_dates"


def import_table(service, number, path, sheet, surface, rows, period):
    if not rows:
        raise ValueError(f"Empty or missing table {number} in {path}")
    facts = (t3_rows, t4_rows, t5_rows, t6_rows, t7_rows, t8_rows, t9_rows, t10_rows, t11_rows)[number - 3]
    headers = list(rows[0])
    records = []
    seen = set()

    def audited_rows():
        for values in rows:
            row = SourceRow(values)
            previous = len(facts)
            yield row
            issues = {}
            period_issue = check_period(get(row, "Reporting period"), period)
            if period_issue:
                issues["period"] = period_issue
                if period_issue == "outside_reporting_period" and len(facts) > previous:
                    facts.pop()

            dimensions = {"Applicability", "Service", "Reporting period", "Section", "Indicator",
                          "Scope", "Category of illegal content",
                          "Category of incompatibility with the provider's terms and conditions"}
            for column, header in enumerate(headers):
                cell = row.get(header)
                if cell is None or cell == "":
                    continue
                label = str(header).strip()
                if label in dimensions or number == 11 and label == "Value":
                    continue
                if header not in row.used:
                    issues[column] = "source_only"
                elif parse_num(cell) is None and not qualified_value(cell):
                    if number == 10 and parse_amar_val(cell) is not None:
                        continue
                    token = str(cell).strip().casefold()
                    issues[column] = {"not applicable": "not_applicable", "suppressed": "suppressed",
                                      "unavailable": "unavailable"}.get(token, "review")
                elif label.startswith("Number of"):
                    value = parse_num(cell)
                    if value is not None and (value < 0 or value != int(value)):
                        issues[column] = "check_count"
            key = tuple(str(row.get(h, "")).strip() for h in headers if str(h).strip() in dimensions)
            if key in seen:
                issues["row"] = "repeated_dimensions"
            seen.add(key)
            if number == 4 and len(facts) > previous:
                total, trusted = facts[-1][2:4]
                if total is not None and trusted is not None and trusted > total:
                    issues["trusted_flaggers"] = "subset_exceeds_total"
            raw = [row.get(h) for h in headers]
            bounds = qualified_value(get(row, "Value")) if number in (8, 10) else None
            records.append([len(facts) if len(facts) > previous else None, raw, bounds, issues])

    stream = audited_rows()
    if number in (5, 6):
        category = ("Category of illegal content" if number == 5 else
                    "Category of incompatibility with the provider's terms and conditions")
        process_t5_t6(service, stream, category, facts, surface if number == 6 else None)
    elif number in (7, 8):
        (process_t7 if number == 7 else process_t8)(service, stream, surface)
    else:
        {3: process_t3, 4: process_t4, 9: process_t9, 10: process_t10,
         11: process_t11}[number](service, stream)
    digest, url = source_edition(path)
    prior = path.with_name(path.name.replace("_FINAL_Corrected.", "_FINAL."))
    supersedes = None
    if prior != path and prior.is_file():
        previous_hash, previous_url = source_edition(prior)
        supersedes = {"sha256": previous_hash, "archive_url": previous_url}
    return {"supersedes": supersedes, "service": services[service], "table": number, "surface": surface,
            "file": str(path.relative_to(REPORTS_DIR)), "sheet": sheet,
            "sha256": digest, "archive_url": url,
            "headers": headers, "rows": records}


def process_service_from_dir(service, directory, period=None):
    if period is None:
        period = json.loads((REPORTS_DIR / "filing-coverage.json").read_text())["period"]
    definition = next((s for s in SERVICE_DEFS if s["name"] == services[service]), {})
    sources = []
    for number in range(3, 12):
        for path, surface in table_files(directory, number, definition.get("surfaces", False)):
            sources.append(import_table(service, number, path, None, surface, read_csv(path), period))
    return sources


def main():
    coverage = json.loads((REPORTS_DIR / "filing-coverage.json").read_text())
    expected = {r["service"] for r in coverage["services"]
                if r["status"] in ("expected", "supplementary reporting unit")}
    configured = [s["name"] for s in SERVICE_DEFS]
    if set(configured) != expected or len(configured) != len(expected):
        raise ValueError("Source configuration differs from the reporting-period roster")
    quality = []
    for svc_def in SERVICE_DEFS:
        svc_name = svc_def["name"]
        platform = svc_def["platform"]
        print(f"Processing {svc_name}...")

        svc_idx = intern(services, svc_name)
        service_platforms.append(platform)
        if "dir" in svc_def:
            quality.extend(process_service_from_dir(svc_idx, REPORTS_DIR / svc_def["dir"], coverage["period"]))
        else:
            for number, sheet in enumerate(SHEETS, 3):
                legacy = "xls" in svc_def
                path = REPORTS_DIR / svc_def["xls" if legacy else "xlsx"]
                if svc_name == "App Store" and number == 3:
                    sheet = "3_member_state_orders"
                reader = read_xls_sheet if legacy else read_xlsx_sheet
                quality.append(import_table(svc_idx, number, path, sheet, "All", reader(path, sheet), coverage["period"]))

    category_labels = build_category_labels()

    out = {
        "coverage": coverage,
        "quality": quality,
        "meta": {
            "period": coverage["period"],
            "generated": "2026-12-02",
        },
        "services": services,
        "service_platforms": service_platforms,
        "categories": categories,
        "category_labels": category_labels,
        "sections": sections,
        "indicators": indicators,
        "scopes": scopes,
        "surfaces": surfaces,
        "t3": t3_rows,
        "t4": t4_rows,
        "t5": t5_rows,
        "t6": t6_rows,
        "t7": t7_rows,
        "t8": t8_rows,
        "t9": t9_rows,
        "t10": t10_rows,
        "t11": t11_rows,
    }

    OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    temporary = OUT_FILE.with_suffix(".json.tmp")
    with temporary.open("w") as f:
        json.dump(out, f, separators=(",", ":"), default=str, allow_nan=False)
    temporary.replace(OUT_FILE)

    print(f"\nWritten to {OUT_FILE}")
    print(f"  services: {services}")
    print(f"  categories: {len(categories)}")
    print(f"  t3 rows: {len(t3_rows)}")
    print(f"  t4 rows: {len(t4_rows)}")
    print(f"  t5 rows: {len(t5_rows)}")
    print(f"  t6 rows: {len(t6_rows)}")
    print(f"  t7 rows: {len(t7_rows)}")
    print(f"  t8 rows: {len(t8_rows)}")
    print(f"  t9 rows: {len(t9_rows)}")
    print(f"  t10 rows: {len(t10_rows)}")
    print(f"  t11 rows: {len(t11_rows)}")


if __name__ == "__main__":
    main()

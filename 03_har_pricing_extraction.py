"""SRS July 2026 HAR Pricing Collector (V2).
OFFLINE ONLY: reads HAR exports and a V1 workbook. Does not request websites,
automate navigation, solve challenges or replay headers/cookies.

Install: python -m pip install lxml openpyxl
Place this script, El_Salvador_July_2026.xlsx and exported .har files together,
or put HAR files into a subfolder called har_input. Run this Python file.
Optional CLI: --workbook PATH --har-dir PATH --output-dir PATH
Keep all successful HAR files to rebuild/resume without duplicate records.
"""
import argparse
import base64
import csv
import json
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import quote, unquote, urlsplit

from lxml import html
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------- CONFIGURATION ----------------
HERE = Path(__file__).resolve().parent
WORKBOOK = HERE / "El_Salvador_July_2026.xlsx"
HAR_FOLDER = HERE / "har_input"
OUTPUT_FOLDER = HERE / "el_salvador_v2_pricing_output"
EXPECTED_REGISTRATIONS = 170
BASE_URL = "https://info.srs.gob.sv/productos/"
MAIN_SHEET = "Drug and Pricing"
REG_COL = "Health Registration Number"
PRES_COL = "Presentations (Medical samples included)"
PRICE_COL = "PVMP Unitary"
COMMENT_COL = "Maximum Prices Comment"
CHM_COMMENT = "Homogeneous Group of Medicines (CHM)"
NONE_COMMENT = "This medicine does not belong to any Homogeneous Group of Medicines (CHM)"
VERIFIED = {"PRICE_AVAILABLE", "EXPLICIT_NO_REGULATED_PRICE", "EXPLICIT_NO_CHM", "NO_PRICE_DISPLAYED"}
PRICEABLE = {"PRICE_AVAILABLE"}
HEADER_FILL = PatternFill("solid", fgColor="19415B")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SPACE = re.compile(r"\s+")
REG_RE = re.compile(r"^[A-Z0-9-]+$", re.I)


def clean(value):
    return SPACE.sub(" ", str(value or "").replace("\xa0", " ")).strip()


def node_text(node):
    # lxml text_content excludes the Livewire HTML comments.
    return clean(node.text_content())


def normalized(value):
    value = unicodedata.normalize("NFKD", clean(value).upper())
    value = "".join(x for x in value if not unicodedata.combining(x))
    return value


def pres_key(value):
    # Exact normalized descriptions only: normalize whitespace, accents,
    # punctuation and equivalent numeric formatting, NOT different wording.
    # Keep decimal points distinct from whole numbers.
    tokens = re.findall(r"[A-Z]+|\d+(?:[.,]\d+)?", normalized(value))
    out = []
    for token in tokens:
        if re.fullmatch(r"\d+(?:\.\d+)?", token):
            try:
                token = format(Decimal(token).normalize(), "f")
            except InvalidOperation:
                pass
        out.append(token)
    return " ".join(out)


def parse_money(value):
    text = clean(value)
    m = re.fullmatch(r"\$\s*((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)", text)
    if not m:
        return None
    try:
        number = Decimal(m.group(1).replace(",", ""))
        if number > 0 and number.is_finite():
            return "$ " + format(number, "f")
    except InvalidOperation:
        pass
    return None


def reg_from_url(url):
    try:
        parsed = urlsplit(url)
        if parsed.scheme != "https" or parsed.hostname != "info.srs.gob.sv":
            return ""
        m = re.fullmatch(r"/productos/([^/]+)/?", parsed.path)
        if not m:
            return ""
        reg = unquote(m.group(1)).upper()
        return reg if REG_RE.fullmatch(reg) else ""
    except ValueError:
        return ""


def time_key(value):
    try:
        d = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if d.tzinfo is None:
            d = d.replace(tzinfo=timezone.utc)
        return d.timestamp()
    except (ValueError, TypeError, OverflowError):
        return 0.0


def raw_body(entry):
    content = entry.get("response", {}).get("content", {})
    value = content.get("text", "")
    if not isinstance(value, str) or not value:
        raise ValueError("HAR response body missing. Export actual .har file, not Copy HAR.")
    if content.get("encoding") == "base64":
        value = base64.b64decode(value, validate=True).decode("utf-8", errors="replace")
    return value


def parse_document(body, expected_reg):
    root = html.fromstring(body)
    panels = root.xpath('//*[@id="panel-precios"]')
    if len(panels) != 1:
        raise ValueError("Expected one regulated pricing panel; page may be incomplete")
    panel = panels[0]
    # Verify the displayed registration number, not just URL.
    registration_labels = root.xpath(
        '//span[contains(translate(normalize-space(.), "ABCDEFGHIJKLMNOPQRSTUVWXYZ",'
        ' "abcdefghijklmnopqrstuvwxyz"), "de registro")]'
    )
    label_reg = set()
    for label in registration_labels:
        match = re.search(r"N[°ºo.]?\s*de\s+registro\s+([A-Z0-9-]+)", node_text(label), re.I)
        if match:
            label_reg.add(match.group(1).upper())
    if label_reg != {expected_reg}:
        raise ValueError("Displayed registration number absent or different from document URL")
    names = root.xpath("//h1")
    name = node_text(names[0]) if names else ""
    if not name:
        raise ValueError("Missing product name")

    chm_values = []
    for small in panel.xpath(".//small"):
        if "CONJUNTO HOMOGENEO DE MEDICAMENTOS" in normalized(node_text(small)):
            parent = node_text(small.getparent())
            title = node_text(small)
            rest = clean(parent.removeprefix(title)).strip(" :")
            if rest and rest not in chm_values:
                chm_values.append(rest)

    alerts = [node_text(a) for a in panel.xpath(
        './/*[contains(concat(" ", normalize-space(@class), " "), " alert ")]'
    )]
    alert_text = normalized(" ".join(alerts))
    no_regulated = any(x in alert_text for x in (
        "NO TIENE UN PRECIO REGULADO", "NO TIENE PRECIO REGULADO",
        "NO CUENTA CON PRECIO REGULADO", "SIN PRECIO REGULADO"))
    no_chm = any(x in alert_text for x in (
        "NO PERTENECE A NINGUN CONJUNTO HOMOGENEO",
        "NO ESTA ASOCIADO A UN CHM", "NO TIENE UN CHM",
        "NO PERTENECE A NINGUN CHM", "NO TIENE CONJUNTO HOMOGENEO"))

    rows = []
    seen_rows = set()
    spans = panel.xpath('.//*[contains(concat(" ", normalize-space(@class), " "), " price ")]')
    found_span_count = 0
    unparsed_price_count = 0
    for tr in panel.xpath(".//table/tbody/tr"):
        cells = tr.xpath("./td")
        if len(cells) < 2:
            continue
        pnodes = cells[0].xpath("./strong")
        description = node_text(pnodes[0]) if pnodes else ""
        # Do not infer a package from arbitrary surrounding text.
        detail = " ; ".join(node_text(x) for x in cells[0].xpath(".//small"))
        pspans = cells[1].xpath(
            './/*[contains(concat(" ", normalize-space(@class), " "), " price ")]')
        found_span_count += len(pspans)
        raw_prices = [node_text(x) for x in pspans]
        prices = [parse_money(x) for x in raw_prices]
        unparsed_price_count += sum(x is None for x in prices)
        numeric_prices = set(x for x in prices if x)
        price = next(iter(numeric_prices)) if len(numeric_prices) == 1 and all(prices) else ""
        units = [node_text(x) for x in cells[1].xpath(
            './span[not(contains(concat(" ", normalize-space(@class), " "), " price "))]')]
        sources = [node_text(x) for x in cells[1].xpath("./small")]
        row_status = ("PRICE_AVAILABLE" if price else
                      "PRICE_PARSE_REVIEW" if raw_prices else "NO_PRICE_ON_ROW")
        row = {
            "Registration": expected_reg, "Product": name,
            "Portal presentation": description, "PVMP Unitary": price,
            "Raw price text": " | ".join(raw_prices), "Unit": " ; ".join(units),
            "Price reference": " ; ".join(sources), "Row CHM / registration": detail,
            "Row status": row_status,
        }
        marker = tuple(row.values())
        if marker not in seen_rows:
            seen_rows.add(marker)
            rows.append(row)
    # A recognized numeric price that is not within a normal price table
    # must be reviewed; don't silently ignore or assign it to any package.
    if found_span_count != len(spans):
        unparsed_price_count += abs(len(spans) - found_span_count)

    priced = [row for row in rows if row["PVMP Unitary"]]
    if priced:
        status = "PRICE_AVAILABLE"
    elif spans or unparsed_price_count:
        status = "PRICE_PARSE_REVIEW"
    elif no_regulated:
        status = "EXPLICIT_NO_REGULATED_PRICE"
    elif no_chm:
        status = "EXPLICIT_NO_CHM"
    elif rows or alerts or chm_values:
        # Valid fully rendered pricing panel, but no numeric unit price observed.
        # This does NOT assert that a product has no regulated price.
        status = "NO_PRICE_DISPLAYED"
    else:
        # Only generic disclaimer/footer or empty panel could indicate a changed
        # template, lazy-loading or incomplete data. Do not count as verified.
        status = "PANEL_REVIEW"

    return {"Registration": expected_reg, "Product": name,
            "Status": status, "CHM": " ; ".join(chm_values),
            "Portal messages": " ; ".join(alerts), "Rows": rows,
            "Numeric price rows": len(priced),
            "Unparsed price elements": unparsed_price_count}


def read_captures(har_files, expected):
    candidates = defaultdict(list)
    events = []
    for har_path in har_files:
        try:
            payload = json.loads(har_path.read_text(encoding="utf-8-sig"))
            entries = payload["log"]["entries"]
            if not isinstance(entries, list):
                raise ValueError("log.entries not an array")
        except Exception as exc:
            events.append({"File": har_path.name, "Registration": "",
                           "HTTP": "", "Captured at": "", "Result": "INVALID_HAR",
                           "Message": str(exc)[:200]})
            continue

        for entry in entries:
            if not isinstance(entry, dict):
                continue
            url = entry.get("request", {}).get("url", "")
            reg = reg_from_url(url)
            if reg not in expected:
                continue
            response = entry.get("response", {})
            status = response.get("status")
            started = entry.get("startedDateTime", "")
            event = {"File": har_path.name, "Registration": reg, "HTTP": status,
                     "Captured at": started, "Result": "", "Message": ""}
            try:
                if str(status) != "200":
                    raise ValueError(f"HTTP {status}; failed response not used")
                body = raw_body(entry)
                capture = parse_document(body, reg)
                capture["File"] = har_path.name
                capture["Captured at"] = started
                capture["Source URL"] = BASE_URL + quote(reg)
                capture["Time key"] = time_key(started)
                candidate = capture
                candidates[reg].append(candidate)
                event["Result"] = capture["Status"]
            except Exception as exc:
                event["Result"] = "INVALID_CAPTURE"
                event["Message"] = str(exc)[:200]
            events.append(event)

    # Prefer most recent verifiable capture. If identical timestamps disagree,
    # require review instead of choosing an arbitrary conflicting price.
    selected = {}
    for reg, items in candidates.items():
        usable = [x for x in items if x["Status"] in VERIFIED]
        pool = usable or items
        newest = max(x["Time key"] for x in pool)
        latest = [x for x in pool if x["Time key"] == newest]
        def signature(x):
            return (x["Status"], x["CHM"], tuple(sorted(
                (r["Portal presentation"], r["PVMP Unitary"], r["Row status"]) for r in x["Rows"])))
        if len({signature(x) for x in latest}) > 1:
            chosen = dict(latest[0])
            chosen["Status"] = "CONFLICTING_CAPTURE"
            chosen["Rows"] = []
            chosen["Numeric price rows"] = 0
            chosen["Portal messages"] = "Conflicting captures at same timestamp; review required"
        else:
            chosen = latest[0]
        chosen["Capture count"] = len(items)
        selected[reg] = chosen
    return selected, events


# ---------------- WORKBOOK RECONCILIATION ----------------
def baseline_groups(ws):
    headers = {clean(c.value): c.column for c in ws[1] if c.value}
    for name in (REG_COL, PRES_COL, PRICE_COL, COMMENT_COL, "Product Name"):
        if name not in headers:
            raise ValueError(f"Missing required V1 column: {name}")
    groups = defaultdict(list)
    for i in range(2, ws.max_row + 1):
        reg = clean(ws.cell(i, headers[REG_COL]).value).upper()
        if not reg:
            if any(c.value is not None for c in ws[i]):
                raise ValueError(f"Baseline row {i}: registration number missing")
            continue
        if not REG_RE.fullmatch(reg):
            raise ValueError(f"Invalid registration on baseline row {i}")
        groups[reg].append({
            "Excel row": i,
            "Product": clean(ws.cell(i, headers["Product Name"]).value),
            "Registry presentation": clean(ws.cell(i, headers[PRES_COL]).value),
        })
    return headers, groups


def reconcile(ws, headers, baseline, selected):
    reg_audit = []
    portal_audit = []
    match_audit = []
    pending = []
    for reg, packages in baseline.items():
        capture = selected.get(reg)
        status = capture["Status"] if capture else "NOT_CAPTURED"
        priced_rows = [r for r in capture["Rows"] if r["PVMP Unitary"]] if capture else []
        # Registry presentation text is normalized but never fuzzy-matched.
        base_keys = Counter(pres_key(pkg["Registry presentation"]) for pkg in packages)
        portal_keys = defaultdict(list)
        for x in priced_rows:
            key = pres_key(x["Portal presentation"])
            if key:
                portal_keys[key].append(x)
        applied = set()
        matched_count = 0
        for pkg in packages:
            rowno = pkg["Excel row"]
            price_cell = ws.cell(rowno, headers[PRICE_COL])
            comment_cell = ws.cell(rowno, headers[COMMENT_COL])
            key = pres_key(pkg["Registry presentation"])
            matches = portal_keys.get(key, []) if key else []
            chosen = matches[0] if len(matches) == 1 and base_keys[key] == 1 else None
            match_status = status
            # Clear only the V2-verified target price if the current capture is
            # an explicit no-price outcome. The input workbook is untouched.
            if status in VERIFIED:
                if capture["CHM"]:
                    comment_cell.value = CHM_COMMENT
                elif status == "EXPLICIT_NO_CHM":
                    comment_cell.value = NONE_COMMENT
                else:
                    comment_cell.value = "No CHM description displayed in captured pricing panel"
                if chosen:
                    price_cell.value = chosen["PVMP Unitary"]
                    applied.add(id(chosen))
                    matched_count += 1
                    match_status = "EXACT_PRESENTATION_MATCH"
                elif status == "PRICE_AVAILABLE":
                    # Do not overwrite a pre-existing price with an assumed value.
                    # V1 has blank prices. Existing nonblank values are retained and flagged.
                    match_status = "AMBIGUOUS_PRESENTATION" if matches else "UNMATCHED_REGISTRY_PRESENTATION"
                    if price_cell.value not in (None, ""):
                        match_status += "_EXISTING_VALUE_RETAINED"
                else:
                    # No observed price: leave blank, preserve existing values
                    # for review rather than destroying prior verified data.
                    if price_cell.value not in (None, ""):
                        match_status += "_EXISTING_VALUE_RETAINED"
            match_audit.append({
                "Registration": reg, "Baseline row": rowno,
                "Registry presentation": pkg["Registry presentation"],
                "V2 matched price": chosen["PVMP Unitary"] if chosen and status == "PRICE_AVAILABLE" else "",
                "Final workbook value": clean(price_cell.value),
                "Status": match_status,
                "Portal presentation": chosen["Portal presentation"] if chosen and status == "PRICE_AVAILABLE" else "",
            })

        if capture:
            for x in capture["Rows"]:
                portal_audit.append({
                    **x, "Match status": ("MATCHED" if id(x) in applied else
                                          "UNMATCHED_PORTAL_PRICE" if x["PVMP Unitary"] else "NONPRICED_PORTAL_ROW"),
                    "CHM": capture["CHM"], "Source URL": capture["Source URL"],
                    "Captured at": capture["Captured at"], "HAR file": capture["File"],
                })

        if status not in VERIFIED:
            pending.append({"Registration": reg, "Product": packages[0]["Product"],
                            "URL": BASE_URL + quote(reg), "Status": status})
        unresolved = len(priced_rows) - matched_count
        reg_audit.append({
            "Registration": reg, "Product": packages[0]["Product"],
            "Pricing status": status, "CHM": capture["CHM"] if capture else "",
            "Portal message": capture["Portal messages"] if capture else "",
            "Registry presentations": len(packages),
            "Portal price rows": len(priced_rows), "Matched price rows": matched_count,
            "Unmatched portal price rows": unresolved,
            "Unparsed price elements": capture["Unparsed price elements"] if capture else 0,
            "Captured at": capture["Captured at"] if capture else "",
            "HAR file": capture["File"] if capture else "",
            "Source URL": BASE_URL + quote(reg),
        })
    return reg_audit, portal_audit, match_audit, pending


# ---------------- SAVE ----------------
def csv_export(path, rows, fields=None):
    fields = fields or (list(rows[0]) if rows else [])
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        if fields:
            writer = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(rows)


def write_text_cell(cell, value):
    # Mark document/source strings as literal text, not spreadsheet formulas.
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def write_sheet(wb, name, rows, fields=None):
    ws = wb.create_sheet(name)
    fields = fields or (list(rows[0]) if rows else [])
    for j, key in enumerate(fields, 1):
        c = ws.cell(1, j)
        write_text_cell(c, key)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        ws.column_dimensions[get_column_letter(j)].width = min(60, max(15, len(key) + 3))
    for i, row in enumerate(rows, 2):
        for j, key in enumerate(fields, 1):
            write_text_cell(ws.cell(i, j), row.get(key, ""))
    ws.freeze_panes = "A2"
    if fields:
        ws.auto_filter.ref = ws.dimensions
    return ws


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--workbook", type=Path, default=WORKBOOK)
    ap.add_argument("--har-dir", type=Path, default=HAR_FOLDER)
    ap.add_argument("--output-dir", type=Path, default=OUTPUT_FOLDER)
    args = ap.parse_args()

    source = args.workbook.resolve()
    if not source.is_file():
        raise SystemExit(f"V1 workbook not found: {source}\n"
                         "Place the original July workbook beside this script or set --workbook.")
    paths = set(args.har_dir.resolve().rglob("*.har"))
    paths.update(source.parent.glob("*.har"))
    if not paths:
        raise SystemExit("No .har files found. Place exported files beside the workbook or in har_input.")
    output = args.output_dir.resolve()
    output.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(source)
    if MAIN_SHEET not in wb.sheetnames:
        raise SystemExit(f"Required sheet missing: {MAIN_SHEET}")
    # Always rebuild from V1 to prevent accidental append/duplicate from V2.
    if "V2 Summary" in wb.sheetnames:
        raise SystemExit("Use the original V1 workbook as input, not the V2 output.")
    ws = wb[MAIN_SHEET]
    headers, baseline = baseline_groups(ws)
    expected = set(baseline)
    if len(expected) != EXPECTED_REGISTRATIONS:
        raise SystemExit(f"Expected {EXPECTED_REGISTRATIONS} unique July registrations, found {len(expected)}. Check the input workbook.")
    captures, events = read_captures(sorted(paths), expected)
    reg_audit, portal_audit, match_audit, pending = reconcile(ws, headers, baseline, captures)
    counts = Counter(x["Pricing status"] for x in reg_audit)
    priced = counts["PRICE_AVAILABLE"]
    explicit_none = counts["EXPLICIT_NO_REGULATED_PRICE"] + counts["EXPLICIT_NO_CHM"]
    no_displayed = counts["NO_PRICE_DISPLAYED"]
    all_verified = sum(counts[k] for k in VERIFIED)
    price_rows = sum(x["Portal price rows"] for x in reg_audit)
    match_rows = sum(x["Matched price rows"] for x in reg_audit)
    summary = {
        "Unique July registrations": len(expected),
        "Registry presentation rows": sum(len(x) for x in baseline.values()),
        "HAR files": len(paths),
        "Verified registrations": all_verified,
        "Registrations with displayed PVMP": priced,
        "Registrations explicitly without regulated price or CHM": explicit_none,
        "Registrations with no price displayed (not explicit)": no_displayed,
        "Pending / review registrations": len(pending),
        "Observed portal price rows": price_rows,
        "Exact presentation prices merged": match_rows,
        "Unmatched portal price rows": price_rows - match_rows,
        "Run status": "COMPLETE_COUNT" if len(pending) == 0 else "PARTIAL_COUNT",
        "Run UTC": datetime.now(timezone.utc).isoformat(),
    }
    assert all_verified + len(pending) == len(expected)
    assert priced + explicit_none + no_displayed == all_verified
    assert 0 <= match_rows <= price_rows

    # V1 audits reflect original registry run, not the V2 enrichment.
    for name in ("Registration Audit", "Presentation Audit", "Errors", "Summary"):
        if name in wb.sheetnames:
            wb[name].title = "V1 " + name
    write_sheet(wb, "V2 Summary", [summary])
    write_sheet(wb, "V2 Registration Audit", reg_audit)
    write_sheet(wb, "V2 Portal Price Rows", portal_audit,
                fields=["Registration", "Product", "Portal presentation", "PVMP Unitary",
                        "Raw price text", "Unit", "Price reference", "Row CHM / registration",
                        "Row status", "Match status", "CHM", "Source URL", "Captured at", "HAR file"])
    write_sheet(wb, "V2 Presentation Match", match_audit)
    write_sheet(wb, "V2 Pending URLs", pending, fields=["Registration", "Product", "URL", "Status"])
    write_sheet(wb, "V2 HAR Events", events,
                fields=["File", "Registration", "HTTP", "Captured at", "Result", "Message"])
    target = output / "El_Salvador_July_2026_V2_Enriched.xlsx"
    if target.resolve() == source:
        raise SystemExit("Output cannot overwrite the original V1 workbook.")
    temp = output / "El_Salvador_July_2026_V2_Enriched.tmp.xlsx"
    wb.save(temp)
    temp.replace(target)
    csv_export(output / "registration_pricing_audit.csv", reg_audit)
    csv_export(output / "portal_price_rows.csv", portal_audit,
               fields=["Registration", "Product", "Portal presentation", "PVMP Unitary",
                       "Raw price text", "Unit", "Price reference", "Row CHM / registration",
                       "Row status", "Match status", "CHM", "Source URL", "Captured at", "HAR file"])
    csv_export(output / "pending_urls.csv", pending, ["Registration", "Product", "URL", "Status"])
    (output / "pending_urls.txt").write_text("\n".join(x["URL"] for x in pending), encoding="utf-8")
    (output / "v2_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2),
                                            encoding="utf-8")
    print("=" * 64)
    print("EL SALVADOR V2 | OFFLINE HAR PRICING COLLECTOR")
    print("=" * 64)
    for k, v in summary.items():
        print(f"{k}: {v}")
    print(f"\nWorkbook: {target}")
    print(f"Pending URLs: {output / 'pending_urls.txt'}")
    print("Retain all HAR files. Add newly captured HAR files and rerun from V1.")
    print("No guessed prices, no website requests, no cookie or token replay.")


if __name__ == "__main__":
    main()

"""SRS V5 | Public product pages -> local pricing extracts -> monthly Excel.
Run in PyCharm next to your el_salvador_july_2026_output folder.
Dependencies: python -m pip install playwright openpyxl lxml
Uses the installed Google Chrome in a fresh, visible Playwright context.
No personal profile, cookie imports, extension, security changes or challenge interaction.
Use on permitted public pages. A denial or verification stops the run.
Default: process the outstanding July registrations in the existing workbook.
For July through December change LAST_MONTH to "2026-12" or pass --through 2026-12.
Monthly discovery uses the V1 registration-number search, then checks first authorization.
The date of first authorization is distinct from the observation date of a price.
Reuses valid saved captures. Use --offline for a fully local rebuild only.
"""
from __future__ import annotations

import time
import sys
import uuid
from datetime import date
from html import unescape
from urllib.request import Request, HTTPRedirectHandler, build_opener
from urllib.error import HTTPError
from lxml import etree
from openpyxl import Workbook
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
from urllib.parse import quote, unquote, urlsplit, urlencode

from lxml import html
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


# Change only these settings if necessary. The default picks up the July V1 workbook.
FIRST_MONTH = "2026-07"
LAST_MONTH = "2026-07"
LIMIT = 0  # 0 = continue through all pending registrations, 1 = a single test.
SECONDS_BETWEEN_PRODUCTS = 6
HERE = Path(__file__).resolve().parent
BASE = HERE / "el_salvador_july_2026_output" / "full"
if (HERE / "El_Salvador_July_2026.xlsx").is_file():
    BASE = HERE
REGISTRY = "https://expedientes.srs.gob.sv/productos/"
PAGE_SIZE = 100
BASE_URL = "https://info.srs.gob.sv/productos/"
MAIN_SHEET = "Drug and Pricing"
REG_COL = "Health Registration Number"
PRES_COL = "Presentations (Medical samples included)"
PRICE_COL = "PVMP Unitary"
COMMENT_COL = "Maximum Prices Comment"
CHM_COMMENT = "Homogeneous Group of Medicines (CHM)"
NONE_COMMENT = "This medicine does not belong to any Homogeneous Group of Medicines (CHM)"
VERIFIED = {"PRICE_AVAILABLE", "EXPLICIT_NO_REGULATED_PRICE", "EXPLICIT_NO_CHM", "NO_PRICE_DISPLAYED"}
HEADER_FILL = PatternFill("solid", fgColor="19415B")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SPACE = re.compile(r"\s+")
REG_RE = re.compile(r"^[A-Z0-9-]+$", re.I)


COLUMNS = [
    "Product Name", "Health Registration Number", "Maximum Prices Comment",
    "Administrative Channel", "Pharmaceutical Form", "Holder", "Manufacturers",
    "Active Ingredient", "Concentration", "Therapeutic Indications",
    "Presentations (Medical samples included)", "PVMP Unitary",
]
SAFE_TAGS = {
    "div", "section", "article", "p", "span", "small", "strong", "b", "em",
    "i", "table", "thead", "tbody", "tfoot", "tr", "td", "th", "ul", "ol",
    "li", "h1", "h2", "h3", "h4", "h5", "h6", "br", "a", "dl", "dt",
    "dd", "header", "footer", "sup", "sub", "hr", "caption", "colgroup", "col",
}
DROP_TAGS = {"script", "style", "noscript", "iframe", "form", "input", "button", "svg", "object", "embed", "link", "meta"}


def now():
    return datetime.now(timezone.utc).isoformat(timespec="milliseconds")


def registry_text(value):
    if value is None:
        return ""
    if isinstance(value, (list, dict)):
        return json.dumps(value, ensure_ascii=False)
    text = re.sub(r"</?(?:p|div|br|li)\b[^>]*>", " ", str(value), flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    return " ".join(unescape(text).split())


def entries(obj):
    if isinstance(obj, list):
        return [v for v in obj if isinstance(v, dict)]
    if isinstance(obj, dict):
        return [obj]
    return []


def drug_values(item):
    actives = entries(item.get("PA"))
    # Keep ingredient and concentration positions aligned, even when missing.
    doses = []
    for a in actives:
        amount = registry_text(a.get("concentracion"))
        unit = registry_text(a.get("nombreUnidadMedida"))
        doses.append(" ".join(v for v in (amount, unit) if v))
    return {
        "Product Name": registry_text(item.get("nombreRegistro")),
        "Health Registration Number": registry_text(item.get("registroSanitario")),
        "Administrative Channel": registry_text(item.get("viaAdministracion")),
        "Pharmaceutical Form": "; ".join(registry_text(v.get("nombreFormaFarmaceutica")) for v in entries(item.get("formafarm"))),
        "Holder": registry_text(item.get("titular")),
        "Manufacturers": "; ".join(
            (registry_text(v.get("nombreFabricante")) + (f" ({registry_text(v.get('tipo'))})" if v.get("tipo") else ""))
            for v in entries(item.get("fabricantes")) if v.get("nombreFabricante")),
        "Active Ingredient": "; ".join(registry_text(v.get("nombrePrincipioActivo")) for v in actives),
        "Concentration": "; ".join(doses),
        "Therapeutic Indications": registry_text(item.get("indicacionesTerapeuticas")),
    }


def list_params(start, month_key):
    params = {
        "draw": start // PAGE_SIZE + 1, "start": start, "length": PAGE_SIZE,
        "search[value]": "", "search[regex]": "false",
        "order[0][column]": 0, "order[0][dir]": "asc",
        "filtro": "id_producto", "busqueda": month_key, "estado": "",
    }
    for i, name in enumerate(("detalle", "nombreRegistro", "titular", "estado", "pdf")):
        prefix = f"columns[{i}]"
        params.update({
            f"{prefix}[data]": name, f"{prefix}[name]": name,
            f"{prefix}[searchable]": "true", f"{prefix}[orderable]": "false",
            f"{prefix}[search][value]": "", f"{prefix}[search][regex]": "false",
        })
    return params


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
    if not isinstance(url, str):
        return ""
    try:
        parsed = urlsplit(url)
        if parsed.scheme != "https" or parsed.netloc.lower() != "info.srs.gob.sv":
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
    # An explicit registration in a row must agree with the page registration.
    # Never assign a different medicine's prices to this registry entry.
    for row in rows:
        detail = row["Row CHM / registration"]
        suffix = clean(detail.rsplit("|", 1)[-1]).upper()
        if "|" in detail and re.fullmatch(r"(?:[A-Z]{1,6})?[0-9]{4,}", suffix) and suffix != expected_reg:
            raise ValueError("Price row registration and page registration disagree")
    if unparsed_price_count or any(row["Row status"] == "PRICE_PARSE_REVIEW" for row in rows):
        status = "PRICE_PARSE_REVIEW"
    elif priced:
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
            if not isinstance(entry, dict) or not isinstance(entry.get("request"),dict) or not isinstance(entry.get("response"),dict):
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
            chosen = matches[0] if key and len(matches) == 1 and base_keys[key] == 1 else None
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
                "V5 matched price": chosen["PVMP Unitary"] if chosen and status == "PRICE_AVAILABLE" else "",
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
            for row in rows:
                writer.writerow({k: ("'" + v if isinstance(v, str) and v.lstrip().startswith(("=", "+", "-", "@")) else v)
                                 for k, v in row.items()})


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


def sanitized_document(body, reg):
    # V2 verifies the actual displayed registration, product name and one
    # recognized price panel. No broad interpretation of arbitrary HTML.
    original = parse_document(body, reg)
    root = html.fromstring(body)
    panel = root.xpath('//*[@id="panel-precios"]')[0]
    container = html.Element("html")
    out_body = etree.SubElement(container, "body")
    title = etree.SubElement(out_body, "h1")
    title.text = original["Product"]
    # The registration was verified from the original HTML above.
    label = etree.SubElement(out_body, "span")
    label.text = f"N° de registro {reg}"

    # Clone only price-panel document structure and visible text. Never carry
    # inline Livewire snapshots, tokens, event handlers, hrefs or headers.
    import copy
    safe_panel = copy.deepcopy(panel)
    safe_panel.tail = None
    for node in list(safe_panel.iter()):
        if node.getparent() is None and node is not safe_panel:
            continue
        if not isinstance(node.tag, str):
            node.drop_tree() if hasattr(node, "drop_tree") else node.getparent().remove(node)
            continue
        if node.tag.lower() in DROP_TAGS:
            if node is not safe_panel:
                node.drop_tree()
            continue
        if node.tag.lower() not in SAFE_TAGS:
            node.tag = "span"
        for attr in list(node.attrib):
            if attr not in ("id", "class"):
                del node.attrib[attr]
    out_body.append(safe_panel)
    projected = "<!DOCTYPE html>\n" + html.tostring(container, encoding="unicode")
    check = parse_document(projected, reg)
    if check != original:
        raise ValueError("Sanitized document does not exactly preserve V2 pricing interpretation")
    return projected, check


def har_entry(reg, body, started, duration_ms):
    size = len(body.encode("utf-8"))
    return {
        "startedDateTime": started,
        "time": max(0, round(duration_ms, 2)),
        "request": {
            "method": "GET", "url": BASE_URL + reg, "httpVersion": "",
            "cookies": [], "headers": [], "queryString": [],
            "headersSize": -1, "bodySize": -1,
        },
        "response": {
            "status": 200, "statusText": "OK", "httpVersion": "",
            "cookies": [], "headers": [],
            "content": {"size": size, "mimeType": "text/html", "text": body},
            "redirectURL": "", "headersSize": -1, "bodySize": -1,
        },
        "cache": {},
        "timings": {"send": 0, "wait": max(0, round(duration_ms, 2)), "receive": 0},
        "comment": "Sanitized pricing document; timing approximates navigation and capture.",
    }


def save_capture(folder, reg, body, started, duration_ms):
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    target = folder / f"{reg}_{stamp}_{uuid.uuid4().hex[:6]}.har"
    tmp = target.with_suffix(".tmp")
    payload = {
        "log": {
            "version": "1.2",
            "creator": {"name": "SRS V5 Document Capture", "version": "5.0"},
            "comment": "One sanitized main-document response; no raw cookies, headers, tokens or unrelated network data.",
            "entries": [har_entry(reg, body, started, duration_ms)],
        }
    }
    tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    tmp.replace(target)
    return target


def challenge_document(body):
    root = html.fromstring(body)
    headings = " ".join(root.xpath("//title/text() | //h1/text() | //h2/text()"))
    return bool(re.search(
        r"just a moment|performing security verification|verify (?:you are|that you are) human|"
        r"attention required|access denied|verifying (?:you are human|your browser)",
        headings, re.I
    ))


def export_month(month, wb, paths, output, discovery):
    ws = wb[MAIN_SHEET]
    headers, baseline = baseline_groups(ws)
    expected = set(baseline)
    captures, events = read_captures(sorted(paths), expected)
    output.mkdir(exist_ok=True, parents=True)
    reg_audit, portal_audit, match_audit, pending = reconcile(ws, headers, baseline, captures)
    for ra in reg_audit:
        ra["Interpretation"] = ("Review missing price" if ra["Pricing status"] == "NO_PRICE_DISPLAYED" else
                                "Check package descriptions" if ra["Unmatched portal price rows"] else "")
    counts = Counter(x["Pricing status"] for x in reg_audit)
    priced = counts["PRICE_AVAILABLE"]
    explicit_none = counts["EXPLICIT_NO_REGULATED_PRICE"] + counts["EXPLICIT_NO_CHM"]
    no_displayed = counts["NO_PRICE_DISPLAYED"]
    all_verified = sum(counts[k] for k in VERIFIED)
    price_rows = sum(x["Portal price rows"] for x in reg_audit)
    match_rows = sum(x["Matched price rows"] for x in reg_audit)
    summary = {
        "Registration month": month,
        "Discovery": discovery,
        "Unique registrations": len(expected),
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
        "Run status": ("PARTIAL_COUNT" if pending else "REVIEW_ROWS" if price_rows != match_rows or no_displayed else "ALL_DOCUMENTS_PROCESSED"),
        "Run UTC": datetime.now(timezone.utc).isoformat(),
    }
    assert all_verified + len(pending) == len(expected)
    assert priced + explicit_none + no_displayed == all_verified
    assert 0 <= match_rows <= price_rows

    # Preserve previous audits as evidence of the original registry snapshot.
    for name in ("Registration Audit", "Presentation Audit", "Errors", "Summary"):
        if name in wb.sheetnames:
            wb[name].title = "V1 " + name
    write_sheet(wb, "V5 Summary", [summary])
    write_sheet(wb, "V5 Registration Audit", reg_audit)
    write_sheet(wb, "V5 Portal Price Rows", portal_audit,
                fields=["Registration", "Product", "Portal presentation", "PVMP Unitary",
                        "Raw price text", "Unit", "Price reference", "Row CHM / registration",
                        "Row status", "Match status", "CHM", "Source URL", "Captured at", "HAR file"])
    write_sheet(wb, "V5 Presentation Match", match_audit)
    write_sheet(wb, "V5 Pending URLs", pending, fields=["Registration", "Product", "URL", "Status"])
    write_sheet(wb, "V5 HAR Events", events,
                fields=["File", "Registration", "HTTP", "Captured at", "Result", "Message"])
    target = output / f"El_Salvador_{month}_V5_Enriched.xlsx"
    temp = output / f"El_Salvador_{month}_V5_Enriched.tmp.xlsx"
    wb.save(temp)
    wb.close()
    temp.replace(target)
    csv_export(output / "registration_pricing_audit.csv", reg_audit)
    csv_export(output / "portal_price_rows.csv", portal_audit,
               fields=["Registration", "Product", "Portal presentation", "PVMP Unitary",
                       "Raw price text", "Unit", "Price reference", "Row CHM / registration",
                       "Row status", "Match status", "CHM", "Source URL", "Captured at", "HAR file"])
    csv_export(output / "pending_urls.csv", pending, ["Registration", "Product", "URL", "Status"])
    (output / "pending_urls.txt").write_text("\n".join(x["URL"] for x in pending), encoding="utf-8")
    (output / "v5_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2),
                                            encoding="utf-8")

    print(f"RESULT {month} | {all_verified}/{len(expected)} documents verified | "
          f"{priced} with PVMP | {len(pending)} pending | "
          f"{match_rows}/{price_rows} price rows matched", flush=True)
    print(f"Excel: {target}", flush=True)
    return len(pending)


# Monthly registry discovery and resumable, sequential page collection.
class StopCollection(RuntimeError):
    """A real response or validation failure that stops the current run."""


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def put_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def registry_request(endpoint, params):
    time.sleep(1.5)
    request = Request(REGISTRY + endpoint + "?" + urlencode(params), headers={"Accept": "application/json"})
    try:
        with build_opener(NoRedirect()).open(request, timeout=60) as response:
            if response.status != 200 or "json" not in response.headers.get_content_type():
                raise StopCollection(f"Registry {endpoint}: HTTP {response.status} or unexpected format.")
            payload = json.loads(response.read())
    except HTTPError as exc:
        raise StopCollection(f"Registry {endpoint}: HTTP {exc.code}. Stopped.") from None
    if not isinstance(payload, dict) or payload.get("success") is False or str(payload.get("status", "200")) != "200":
        raise StopCollection("Registry returned an unsuccessful response.")
    return payload


def month_list(month):
    """A registration-number search yields candidates only, not proof of full coverage."""
    key = month[-2:] + month[:4]
    seen = {}
    count = None
    while count is None or len(seen) < count:
        start = len(seen)
        page = registry_request("lista", list_params(start, key))
        if not str(page.get("recordsFiltered", "")).isdigit() or not isinstance(page.get("data"), list):
            raise StopCollection(f"{month}: unexpected registry fields.")
        total = int(page["recordsFiltered"])
        if count is not None and total != count:
            raise StopCollection(f"{month}: registry total changed during pagination.")
        count = total
        if not page["data"] and start < count:
            raise StopCollection("Registry page ended before its reported total.")
        for item in page["data"]:
            reg = clean(item.get("registroSanitario")).upper()
            if not REG_RE.fullmatch(reg) or reg in seen:
                raise StopCollection("Missing, invalid or duplicate registry number during pagination.")
            seen[reg] = {k: item.get(k) for k in ("registroSanitario", "nombreRegistro", "primeraAutorizacion")}
        print(f"Registry query {key} | {len(seen)}/{count}", flush=True)
    if len(seen) != count:
        raise StopCollection("Registry count failed reconciliation.")
    return seen


def date_of(value):
    try:
        return date.fromisoformat(clean(value)[:10]).isoformat()
    except ValueError:
        return ""


def monthly_registry(month, out, offline):
    folder = out / "registry"
    listing = folder / "list.json"
    if offline:
        if not listing.exists():
            raise StopCollection(f"No saved registry data for {month}.")
        items = json.loads(listing.read_text(encoding="utf-8"))
    else:
        items = month_list(month)
        if not items:
            raise StopCollection(f"No candidates for {month}. Check the reporting period before treating it as empty.")
        put_json(listing, items)
    records, review = [], []
    for pos, (reg, basic) in enumerate(items.items(), 1):
        if not REG_RE.fullmatch(reg):
            raise StopCollection("Invalid registration in the monthly list.")
        path = folder / ("item_" + reg + ".json")
        if path.exists():
            detail = json.loads(path.read_text(encoding="utf-8"))
        elif offline:
            raise StopCollection(f"Incomplete offline registry cache for {reg}.")
        else:
            detail = registry_request("infogeneral", {"param":reg}).get("data")
        if (not isinstance(detail, dict) or clean(detail.get("registroSanitario")).upper() != reg
                or not clean(detail.get("nombreRegistro")) or not all(k in detail for k in ("presentaciones","PA"))
                or any(detail[k] is not None and not isinstance(detail[k], list) for k in ("presentaciones", "PA"))):
            raise StopCollection(f"Registry detail integrity check failed for {reg}.")
        if not path.exists():
            put_json(path, detail)
        auth = date_of(detail.get("primeraAutorizacion"))
        list_date = date_of(basic.get("primeraAutorizacion"))
        if auth[:7] != month or (list_date and list_date != auth):
            review.append({"Registration":reg, "Product":basic.get("nombreRegistro"),
                           "List date":list_date, "Detail date":auth,
                           "Reason":"Missing, inconsistent or out-of-month authorization date"})
        else:
            records.append(detail)
        if pos % 10 == 0 or pos == len(items):
            print(f"{month} | Registry details {pos}/{len(items)} | Date review {len(review)}", flush=True)
    csv_export(out / "date_review.csv", review,
               ["Registration","Product","List date","Detail date","Reason"])
    if not records:
        raise StopCollection(f"No in-scope registrations for {month}. See date_review.csv.")
    return records, review


def registry_book(records, review):
    rows, audit, packs = [], [], []
    for item in records:
        base = drug_values(item)
        reg = base[REG_COL]
        audit.append({"Registration":reg, "Product":base["Product Name"],
                      "First authorization":item["primeraAutorizacion"],
                      "State":item.get("estado"), "Category":item.get("categoria"),
                      "Classification":item.get("clasificacion"), "Sale modality":item.get("modalidadVenta"),
                      "Shelf life":item.get("vidaUtil"), "Storage":item.get("condicionesAlmacenamiento"),
                      "Annuality":item.get("anualidad"), "Source":REGISTRY+"infogeneral?param="+quote(reg)})
        for pkg in entries(item.get("presentaciones")) or [{}]:
            desc = registry_text(pkg.get("nombrePresentacion"))
            rows.append({**base, PRES_COL:desc, PRICE_COL:"", COMMENT_COL:"CHM not verified"})
            packs.append({"Registration":reg, "Presentation ID":pkg.get("idPresentacion"),"Presentation":desc})
    wb = Workbook()
    wb.remove(wb.active)
    write_sheet(wb, MAIN_SHEET, rows, COLUMNS)
    write_sheet(wb, "Registry details", audit)
    write_sheet(wb, "Registry packages", packs)
    if review:
        write_sheet(wb, "Date review", review)
    return wb


def month_source(base, month, out, offline):
    original = base / "El_Salvador_July_2026.xlsx"
    if month == "2026-07":
        if not original.is_file():
            raise StopCollection(f"July workbook not found at {original}. Put this script in the PyCharm scratches folder or use --base.")
        wb = load_workbook(original)
        if MAIN_SHEET not in wb.sheetnames or any(x in wb.sheetnames for x in ("V2 Summary", "V5 Summary")):
            raise StopCollection("Use the original July workbook.")
        _, groups = baseline_groups(wb[MAIN_SHEET])
        if len(groups) != 170:
            raise StopCollection(f"July source has {len(groups)} registrations. Expected the original 170.")
        return wb, "Existing July V1 registry snapshot"
    records, review = monthly_registry(month, out, offline)
    return registry_book(records, review), f"MMYYYY query + first authorization check. {len(review)} date exceptions. Other ID formats may be absent."


def read_product(page, reg):
    if not re.fullmatch(r"[A-Z0-9-]+", reg):
        raise StopCollection("Unexpected registration number.")
    url = BASE_URL + reg
    response = page.goto(url, wait_until="domcontentloaded", timeout=45000)
    if response is None:
        raise StopCollection("No document response.")
    if response.status != 200:
        raise StopCollection(f"HTTP {response.status} for {reg}. No retries.")
    if (response.header_value("cf-mitigated") or "").lower() == "challenge":
        raise StopCollection(f"Site verification for {reg}.")
    if reg_from_url(response.url) != reg or reg_from_url(page.url) != reg:
        raise StopCollection(f"Unexpected redirect for {reg}.")
    if "html" not in (response.header_value("content-type") or "").lower():
        raise StopCollection(f"Unexpected document type for {reg}.")
    body = response.text()
    if not body.strip() or challenge_document(body):
        raise StopCollection(f"Blank, verification or access-denied document for {reg}.")
    try:
        projected, result = sanitized_document(body, reg)
    except (ValueError, etree.ParserError) as exc:
        raise StopCollection(f"Document for {reg} failed validation: {exc}") from None
    if result["Status"] not in VERIFIED:
        raise StopCollection(f"{reg}: {result['Status']}. Layout needs review.")
    return projected, result


def collect(page, queue, directory):
    for i, reg in enumerate(queue, 1):
        print(f"[{i}/{len(queue)}] Opening {reg}", flush=True)
        started, t0 = now(), time.monotonic()
        projection, result = read_product(page, reg)
        save_capture(directory, reg, projection, started, 1000*(time.monotonic()-t0))
        print(f"SAVED {reg} | HTTP 200 | {result['Status']} | {result['Numeric price rows']} priced rows", flush=True)
        if i < len(queue):
            time.sleep(SECONDS_BETWEEN_PRODUCTS)


def run_browser(queue, directory):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise StopCollection(f'Playwright missing. Run "{sys.executable}" -m pip install playwright') from None
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="chrome", headless=False)
        try:
            context = browser.new_context()
            try:
                collect(context.new_page(), queue, directory)
            finally:
                context.close()
        finally:
            browser.close()


def captures(base, out, month):
    paths = set((out / "captures").glob("*.har"))
    if month == "2026-07":
        paths.update(base.glob("*.har"))
        paths.update((base / "har_input").rglob("*.har"))
    return paths


def todo(wb, paths):
    _, groups = baseline_groups(wb[MAIN_SHEET])
    saved, _ = read_captures(sorted(paths), set(groups))
    pending = [reg for reg in groups if saved.get(reg, {}).get("Status") not in VERIFIED]
    print(f"Registry {len(groups)} | Saved {len(groups)-len(pending)} | Pending {len(pending)}", flush=True)
    return pending


def run_month(base, month, limit, offline):
    out = base / "V5_Pricing_Output" / month
    out.mkdir(parents=True, exist_ok=True)
    print(f"\nSRS V5 | {month} | {out}", flush=True)
    wb, discovery = month_source(base, month, out, offline)
    queue = todo(wb, captures(base, out, month))
    error = None
    if queue and not offline:
        batch = queue[:limit] if limit else queue
        try:
            run_browser(batch, out / "captures")
        except KeyboardInterrupt:
            error = "Interrupted. Captures saved through the last completed page."
        except Exception as exc:
            # Never print HTML, cookies or tokens in failure logs.
            error = f"{type(exc).__name__} | {str(exc).splitlines()[0][:350] if str(exc) else 'Collection interrupted'}"
        if error:
            print("Saving partial results...", flush=True)
    paths = captures(base, out, month)
    put_json(out / "run_status.json", {"registration_month":month, "offline":offline,
             "capture_error":error, "initial_pending":len(queue),
             "run_utc":now(), "report_saved":False})
    remaining = export_month(month, wb, paths, out, discovery)
    put_json(out / "run_status.json", {"registration_month":month, "offline":offline,
             "capture_error":error, "initial_pending":len(queue), "pending_after":remaining,
             "run_utc":now(), "report_saved":True})
    if error:
        print(f"STOPPED | {error} | Previous captures retained.", flush=True)
        return 1
    if remaining and not offline:
        print("Partial run. Re-run to continue from saved documents.", flush=True)
        return 2
    return 0


def month_range(first, last):
    start, end = date.fromisoformat(first+"-01"), date.fromisoformat(last+"-01")
    if start > end:
        raise ValueError("Start month must be earlier than or equal to last month.")
    while start <= end:
        yield start.isoformat()[:7]
        if start == end:
            break
        start = date(start.year+(start.month==12), start.month%12+1, 1)


def main():
    ap = argparse.ArgumentParser(description="SRS V5 | sequential pricing documents and monthly registry output")
    ap.add_argument("--base", type=Path, default=BASE, help="Folder containing the original July workbook.")
    ap.add_argument("--from-month", default=FIRST_MONTH, help="YYYY-MM")
    ap.add_argument("--through", default=LAST_MONTH, help="Inclusive last month, YYYY-MM")
    ap.add_argument("--limit", type=int, default=LIMIT, help="Max new products per month (0 for all).")
    ap.add_argument("--offline", action="store_true", help="Only use existing registry data and captures.")
    args = ap.parse_args()
    if args.limit < 0:
        ap.error("Limit must be zero or greater.")
    if not args.base.is_dir():
        ap.error(f"Folder not found: {args.base}. Save the script next to your July workbook or in PyCharm scratches.")
    try:
        for month in month_range(args.from_month, args.through):
            status = run_month(args.base.resolve(), month, args.limit, args.offline)
            if status:
                return status
    except PermissionError as exc:
        print(f"Cannot write {exc.filename}. Check if Excel has the output open. All completed captures remain saved.")
        return 1
    except KeyboardInterrupt:
        print("Stopped. Completed registry details and pricing captures are saved.")
        return 130
    except Exception as exc:
        print(f"STOPPED | {type(exc).__name__} | {str(exc)[:350]}", flush=True)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""OFFLINE HAR download watcher for the existing July 2026 V2 registry pipeline.
No browser control, website requests, cookies, or security changes.
Run alongside El_Salvador_V2_HAR_Pricing_Collector.py in PyCharm scratches.
Leave running; export sanitized HARs from ordinary permitted browsing into
Downloads. Only the matching public product pricing panels are retained.
"""
from __future__ import annotations
import argparse
import copy
import fnmatch
import hashlib
import importlib.util
import json
import os
import re
import subprocess
import sys
import time
from collections import Counter
from pathlib import Path
from urllib.parse import urlsplit

from lxml import html, etree
from openpyxl import load_workbook

# CONFIGURATION
HERE = Path(__file__).resolve().parent
BASE_DIR = HERE / "el_salvador_july_2026_output" / "full"
if (HERE / "El_Salvador_July_2026.xlsx").is_file():
    BASE_DIR = HERE
DOWNLOADS = Path.home() / "Downloads"
WATCH_PATTERNS = ("info.srs.gob.sv*.har", "srs*.har", "batch_*.har")
POLL_SECONDS = 3
MAX_BYTES = 256 * 1024 * 1024
V2_FILENAME = "El_Salvador_V2_HAR_Pricing_Collector.py"
REG_RE = re.compile(r"^[A-Z0-9-]+$")

# Only these tags and class/id attributes are kept from the price panel.
SAFE_TAGS = set("div section article p span small strong b em i table thead tbody "
                "tfoot tr td th ul ol li h1 h2 h3 h4 h5 h6 br a dl dt dd header "
                "footer sup sub hr caption colgroup col".split())
DROP_TAGS = set("script style noscript iframe form input button svg object embed link meta".split())


def atomic_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, path)


def load_v2(path):
    spec = importlib.util.spec_from_file_location("srs_v2", path)
    if spec is None or spec.loader is None:
        raise ValueError("Cannot import V2 script.")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    needed = ("parse_document", "raw_body", "reg_from_url", "baseline_groups",
              "MAIN_SHEET", "EXPECTED_REGISTRATIONS", "VERIFIED", "BASE_URL")
    missing = [x for x in needed if not hasattr(module, x)]
    if missing:
        raise ValueError("Wrong V2 script; missing " + ", ".join(missing))
    return module


def registrations(workbook, v2):
    wb = load_workbook(workbook, read_only=False, data_only=True)
    try:
        if "V2 Summary" in wb.sheetnames:
            raise ValueError("Use original V1 workbook instead of enriched output.")
        _, groups = v2.baseline_groups(wb[v2.MAIN_SHEET])
    finally:
        wb.close()
    regs = set(groups)
    if len(regs) != v2.EXPECTED_REGISTRATIONS or not all(REG_RE.fullmatch(x) for x in regs):
        raise ValueError(f"Registry validation failed: {len(regs)} unique registrations.")
    return regs


def exact_registration(url):
    try:
        u = urlsplit(url)
        if u.scheme != "https" or u.netloc.lower() != "info.srs.gob.sv":
            return ""
        match = re.fullmatch(r"/productos/([A-Za-z0-9-]+)/?", u.path)
        return match.group(1).upper() if match else ""
    except (TypeError, ValueError):
        return ""


def sanitize(body, reg, v2):
    # Verify source HTML, not merely the URL or HTTP status.
    original = v2.parse_document(body, reg)
    root = html.fromstring(body)
    price_panel = root.xpath('//*[@id="panel-precios"]')[0]
    safe = copy.deepcopy(price_panel)
    # Traverse with a recursive function to avoid detached descendants.
    def scrub(node):
        if not isinstance(node.tag, str):
            return
        for attr in list(node.attrib):
            if attr not in ("id", "class"):
                del node.attrib[attr]
        if node.tag.lower() not in SAFE_TAGS:
            node.tag = "span"
        for child in list(node):
            if not isinstance(child.tag, str) or child.tag.lower() in DROP_TAGS:
                if hasattr(child, "drop_tree"):
                    child.drop_tree()
                else:
                    # Remove comment/element while preserving its textual tail.
                    tail = child.tail or ""
                    prev = child.getprevious()
                    if prev is not None:
                        prev.tail = (prev.tail or "") + tail
                    else:
                        node.text = (node.text or "") + tail
                    node.remove(child)
            else:
                scrub(child)
    scrub(safe)
    page = html.Element("html")
    page_body = etree.SubElement(page, "body")
    etree.SubElement(page_body, "h1").text = original["Product"]
    etree.SubElement(page_body, "span").text = f"N° de registro {reg}"
    page_body.append(safe)
    safe_text = "<!DOCTYPE html>\n" + html.tostring(page, encoding="unicode")
    # Must preserve prices, presentations, CHM, alerts and status exactly.
    if v2.parse_document(safe_text, reg) != original:
        raise ValueError("Sanitization changed pricing interpretation.")
    return safe_text, original


def extract_har(raw, expected, v2):
    obj = json.loads(raw.decode("utf-8-sig"))
    entries = obj["log"]["entries"]
    if not isinstance(entries, list):
        raise ValueError("Invalid HAR log.entries.")
    clean_entries, counts = [], Counter()
    for item in entries:
        if not isinstance(item, dict):
            continue
        req = item.get("request") or {}
        res = item.get("response") or {}
        if not isinstance(req, dict) or not isinstance(res, dict):
            continue
        reg = exact_registration(req.get("url", ""))
        if reg not in expected:
            continue
        if str(res.get("status")) != "200":
            counts["denied_or_failed"] += 1
            continue
        content = res.get("content") or {}
        if not isinstance(content, dict) or "html" not in str(content.get("mimeType", "")).lower():
            counts["non_html"] += 1
            continue
        try:
            body = v2.raw_body(item)
            safe, result = sanitize(body, reg, v2)
        except Exception:
            counts["invalid_document"] += 1
            continue
        # A review result is retained for V2's audit, never declared verified.
        captured = item.get("startedDateTime", "")
        if not isinstance(captured, str):
            captured = ""
        size = len(safe.encode("utf-8"))
        clean_entries.append({
            "startedDateTime": captured,
            "time": -1,
            "request": {
                "method": "GET", "url": v2.BASE_URL + reg,
                "httpVersion": "", "cookies": [], "headers": [],
                "queryString": [], "headersSize": -1, "bodySize": -1,
            },
            "response": {
                "status": 200, "statusText": "OK", "httpVersion": "",
                "cookies": [], "headers": [],
                "content": {"size": size, "mimeType": "text/html", "text": safe},
                "redirectURL": "", "headersSize": -1, "bodySize": -1,
            },
            "cache": {}, "timings": {"send": -1, "wait": -1, "receive": -1},
            "comment": "Sanitized projection of a user-exported product document.",
        })
        counts["retained"] += 1
        counts["verified" if result["Status"] in v2.VERIFIED else "review"] += 1
    return clean_entries, dict(counts)


def has_hars(base, har_dir):
    return any(har_dir.rglob("*.har")) or any(base.glob("*.har"))


def import_v2(v2_path, workbook, har_dir, out):
    print("\nUpdating Excel and pending URLs via V2...", flush=True)
    cp = subprocess.run([sys.executable, str(v2_path), "--workbook", str(workbook),
                         "--har-dir", str(har_dir), "--output-dir", str(out)])
    if cp.returncode:
        print("V2 failed. Captures are preserved. Close Excel if open, fix the reported error, "
              "and restart this watcher.", flush=True)
        return False
    try:
        info = json.loads((out / "v2_summary.json").read_text(encoding="utf-8"))
        print(f"VERIFIED {info['Verified registrations']}/{info['Unique July registrations']} | "
              f"PENDING {info['Pending / review registrations']} | "
              f"PRICED {info['Registrations with displayed PVMP']}", flush=True)
    except (OSError, KeyError, ValueError):
        pass
    return True


def inspect_file(path, expected, v2, capture_dir, state):
    try:
        before = path.stat()
        if before.st_size > MAX_BYTES:
            print(f"SKIP {path.name}: larger than configured HAR size ceiling.", flush=True)
            return False
        raw = path.read_bytes()
        after = path.stat()
        if (before.st_size, before.st_mtime_ns) != (after.st_size, after.st_mtime_ns):
            return False
    except OSError:
        return False
    digest = hashlib.sha256(raw).hexdigest()
    if digest in state:
        return False
    try:
        entries, counts = extract_har(raw, expected, v2)
    except (UnicodeError, ValueError, KeyError, TypeError) as exc:
        # Do not permanently hash-mark incomplete or malformed files.
        print(f"REVIEW {path.name}: cannot parse HAR ({type(exc).__name__}).", flush=True)
        return False
    if entries:
        target = capture_dir / f"watcher_{digest}.har"
        atomic_json(target, {"log": {
            "version": "1.2",
            "creator": {"name": "SRS offline HAR watcher", "version": "4.0"},
            "entries": entries,
        }})
    state[digest] = {"source_filename": path.name, "counts": counts}
    print(f"{path.name}: {counts.get('retained', 0)} retained | "
          f"{counts.get('verified', 0)} verified captures | "
          f"{counts.get('denied_or_failed', 0)} HTTP failures ignored | "
          f"{counts.get('invalid_document', 0)} invalid documents ignored", flush=True)
    return bool(entries)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--base", type=Path, default=BASE_DIR)
    ap.add_argument("--downloads", type=Path, default=DOWNLOADS)
    ap.add_argument("--v2-script", type=Path, default=HERE / V2_FILENAME)
    ap.add_argument("--glob", action="append", help="Repeat to allow extra HAR filename patterns.")
    ap.add_argument("--once", action="store_true", help="Scan completed downloads once and exit.")
    args = ap.parse_args()
    base = args.base.resolve()
    downloads = args.downloads.resolve()
    v2_path = args.v2_script.resolve()
    workbook = base / "El_Salvador_July_2026.xlsx"
    har_dir = base / "har_input"
    out = base / "V2_Pricing_Output"
    capture_dir = har_dir / "watcher"
    state_path = out / "har_watcher_state.json"
    for p in (workbook, v2_path, downloads):
        if not p.exists():
            ap.error(f"Required path does not exist: {p}")
    v2 = load_v2(v2_path)
    expected = registrations(workbook, v2)
    capture_dir.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    state = json.loads(state_path.read_text(encoding="utf-8")) if state_path.exists() else {}
    if not isinstance(state, dict):
        raise ValueError("Invalid watcher state. Do not overwrite it; review it first.")
    # If a previously captured projection has been removed, allow regeneration
    # from the original user download instead of silently suppressing it.
    for digest, record in list(state.items()):
        if record.get("counts", {}).get("retained", 0) and not (capture_dir / f"watcher_{digest}.har").exists():
            del state[digest]
    atomic_json(state_path, state)
    patterns = tuple(args.glob or WATCH_PATTERNS)
    print("=" * 64, "\nEL SALVADOR V4 | OFFLINE HAR DOWNLOAD WATCHER\n" + "=" * 64)
    print(f"Registry registrations: {len(expected)}")
    print(f"Watching: {downloads}")
    print("Filename patterns: " + ", ".join(patterns))
    print(f"Verified output: {out}")
    print("Leave the watcher running; export a sanitized HAR to Downloads. Ctrl+C stops.", flush=True)
    last = {}
    handled = {}
    startup = True
    try:
        while True:
            new = False
            current = {}
            for p in sorted(downloads.iterdir()):
                if not p.is_file() or p.suffix.lower() != ".har":
                    continue
                if not any(fnmatch.fnmatch(p.name.lower(), patt.lower()) for patt in patterns):
                    continue
                try:
                    stat = p.stat()
                except OSError:
                    continue
                sig = (stat.st_size, stat.st_mtime_ns)
                current[p] = sig
                if handled.get(p) == sig:
                    continue
                # Wait for two stable scans. For --once, wait in place.
                if args.once:
                    time.sleep(0.5)
                    try:
                        st = p.stat()
                    except OSError:
                        continue
                    if sig != (st.st_size, st.st_mtime_ns):
                        print(f"Still downloading: {p.name}", flush=True)
                        continue
                elif last.get(p) != sig:
                    continue
                count_before = len(state)
                retained = inspect_file(p, expected, v2, capture_dir, state)
                if len(state) != count_before:
                    atomic_json(state_path, state)
                new |= retained
                handled[p] = sig
            # A file can disappear and be re-downloaded under the same name.
            handled = {k:v for k,v in handled.items() if k in current}
            last = current
            # Always rebuild from V1 on startup, including previous V2 captures.
            if new or (startup and has_hars(base, har_dir)):
                if not import_v2(v2_path, workbook, har_dir, out):
                    return 1
            startup = False
            if args.once:
                return 0
            time.sleep(POLL_SECONDS)
    except KeyboardInterrupt:
        print("\nWatcher stopped. Existing captures and progress are preserved.", flush=True)
        return 0


if __name__ == "__main__":
    sys.exit(main())

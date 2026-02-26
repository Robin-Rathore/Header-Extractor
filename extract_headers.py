#!/usr/bin/env python3
"""
EML Header Extractor
====================
Reads all .eml files from a directory and extracts:
1. Key-value fields from email body text (e.g. MOQ, Lead Time, Price, Location)
2. Column headers from attached Excel/CSV files (.xlsx, .xls, .csv)
3. Links to Excel files in the email body -> downloads them -> extracts column headers

Outputs a deduplicated list of all unique headers/field names found.
"""

import email
from email import policy
import os
import sys
import io
import re
import csv
import tempfile
import argparse
from collections import defaultdict

import openpyxl
import xlrd

try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False


# ---------------------------------------------------------------------------
# Excel / CSV header extraction
# ---------------------------------------------------------------------------

def extract_headers_from_xlsx(data, source_label=""):
    """Extract column headers from .xlsx binary data. Returns set of header strings."""
    headers = set()
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            # Look at the first 10 rows to find a header row.
            # A header row is one where most cells are non-empty strings.
            for i, row in enumerate(ws.iter_rows(max_row=10, values_only=True)):
                vals = [str(c).strip() if c is not None else "" for c in row]
                non_empty = [v for v in vals if v]
                # Heuristic: a header row has >= 3 non-empty cells AND
                # most of them look like text (not pure numbers).
                if len(non_empty) >= 3:
                    text_cells = [v for v in non_empty if not _is_pure_number(v)]
                    if len(text_cells) >= len(non_empty) * 0.5:
                        for v in non_empty:
                            if not _is_pure_number(v):
                                headers.add(v)
                        break  # Found the header row for this sheet, move on
            # If no header found in first 10 rows via heuristic, take Row 1
            else:
                try:
                    first_row = next(ws.iter_rows(max_row=1, values_only=True))
                    for c in first_row:
                        if c is not None:
                            v = str(c).strip()
                            if v and not _is_pure_number(v):
                                headers.add(v)
                except StopIteration:
                    pass
        wb.close()
    except Exception as e:
        print(f"  [WARN] Could not read xlsx {source_label}: {e}", file=sys.stderr)
    return headers


def extract_headers_from_xls(data, source_label=""):
    """Extract column headers from .xls binary data."""
    headers = set()
    try:
        wb = xlrd.open_workbook(file_contents=data)
        for sheet_name in wb.sheet_names():
            ws = wb.sheet_by_name(sheet_name)
            if ws.nrows == 0:
                continue
            for i in range(min(10, ws.nrows)):
                vals = [str(ws.cell_value(i, j)).strip() for j in range(ws.ncols)]
                non_empty = [v for v in vals if v]
                if len(non_empty) >= 3:
                    text_cells = [v for v in non_empty if not _is_pure_number(v)]
                    if len(text_cells) >= len(non_empty) * 0.5:
                        for v in non_empty:
                            if not _is_pure_number(v):
                                headers.add(v)
                        break
            else:
                if ws.nrows > 0:
                    vals = [str(ws.cell_value(0, j)).strip() for j in range(ws.ncols)]
                    for v in vals:
                        if v and not _is_pure_number(v):
                            headers.add(v)
    except Exception as e:
        print(f"  [WARN] Could not read xls {source_label}: {e}", file=sys.stderr)
    return headers


def extract_headers_from_csv(data, source_label=""):
    """Extract column headers from CSV binary data."""
    headers = set()
    try:
        text = data.decode("utf-8", errors="replace")
        reader = csv.reader(io.StringIO(text))
        for i, row in enumerate(reader):
            if i >= 10:
                break
            non_empty = [v.strip() for v in row if v.strip()]
            if len(non_empty) >= 3:
                text_cells = [v for v in non_empty if not _is_pure_number(v)]
                if len(text_cells) >= len(non_empty) * 0.5:
                    for v in non_empty:
                        if not _is_pure_number(v):
                            headers.add(v.strip())
                    break
    except Exception as e:
        print(f"  [WARN] Could not read csv {source_label}: {e}", file=sys.stderr)
    return headers


def extract_headers_from_file_data(filename, data):
    """Route to the right parser based on file extension."""
    fn_lower = filename.lower()
    if fn_lower.endswith(".xlsx"):
        return extract_headers_from_xlsx(data, filename)
    elif fn_lower.endswith(".xls"):
        return extract_headers_from_xls(data, filename)
    elif fn_lower.endswith(".csv"):
        return extract_headers_from_csv(data, filename)
    return set()


def _is_pure_number(s):
    """Check if a string is a pure number (int or float)."""
    try:
        float(s.replace(",", ""))
        return True
    except ValueError:
        return False


# ---------------------------------------------------------------------------
# Email body field extraction
# ---------------------------------------------------------------------------

# Known field patterns we look for in the email body text
BODY_FIELD_PATTERNS = [
    r"Price\s*(?:is)?",
    r"Lead\s*[Tt]ime",
    r"MOQ",
    r"Order\s*MOQ",
    r"SKU\s*MOQ",
    r"EXW",
    r"Location",
    r"Deadline",
    r"Terms",
    r"Pick\s*up",
]


def extract_email_body_fields(text):
    """
    Extract key-value field names from the email body.
    E.g. 'Price: on sheet' -> captures 'Price'
         'Lead Time: 4-6 weeks' -> captures 'Lead Time'
         'MOQ: $100K' -> captures 'MOQ'
    """
    fields = set()
    for pattern in BODY_FIELD_PATTERNS:
        if re.search(pattern, text, re.IGNORECASE):
            match = re.search(pattern, text, re.IGNORECASE)
            field_name = match.group(0).strip().rstrip(":")
            fields.add(field_name)

    # Also catch generic "Key: Value" patterns (lines starting with a label followed by colon)
    for m in re.finditer(r"^\s*([A-Za-z][A-Za-z /&\-]{1,30})\s*:", text, re.MULTILINE):
        candidate = m.group(1).strip()
        # Filter out things that are clearly not field names
        if candidate.lower() in ("http", "https", "mailto", "tel", "e", "m", "c"):
            continue
        if "@" in candidate:
            continue
        fields.add(candidate)

    return fields


# ---------------------------------------------------------------------------
# Link extraction & download
# ---------------------------------------------------------------------------

EXCEL_EXTENSIONS = (".xlsx", ".xls", ".csv")


def extract_download_links(msg):
    """Extract URLs from the email body that point to Excel/CSV files."""
    links = []
    for part in msg.walk():
        ct = part.get_content_type()
        if ct == "text/plain":
            body = part.get_content()
            # Pattern: URL in angle brackets <https://...>
            for m in re.finditer(r"<(https?://[^>\s]+)>", body):
                url = m.group(1)
                if any(url.lower().endswith(ext) for ext in EXCEL_EXTENSIONS):
                    links.append(url)
            # Pattern: bare URL
            for m in re.finditer(r"(https?://\S+)", body):
                url = m.group(1).rstrip(">").rstrip(")")
                if any(url.lower().endswith(ext) for ext in EXCEL_EXTENSIONS):
                    if url not in links:
                        links.append(url)

        elif ct == "text/html":
            html = part.get_content()
            for m in re.finditer(r'href=["\x27](https?://[^"\x27>]+)', html):
                url = m.group(1)
                if any(url.lower().endswith(ext) for ext in EXCEL_EXTENSIONS):
                    if url not in links:
                        links.append(url)
    return links


def download_file(url, timeout=30):
    """Download a file from a URL. Returns (filename, data) or (None, None)."""
    if not HAS_REQUESTS:
        print(f"  [SKIP] Cannot download {url} — 'requests' not installed", file=sys.stderr)
        return None, None
    try:
        resp = requests.get(url, timeout=timeout, allow_redirects=True)
        resp.raise_for_status()
        # Derive filename from URL
        fname = url.split("/")[-1].split("?")[0]
        return fname, resp.content
    except Exception as e:
        print(f"  [WARN] Failed to download {url}: {e}", file=sys.stderr)
        return None, None


# ---------------------------------------------------------------------------
# Main processing
# ---------------------------------------------------------------------------

def process_eml_file(eml_path, download_links=True):
    """
    Process a single .eml file. Returns:
      - excel_headers: set of column header strings from Excel/CSV
      - body_fields: set of field names from the email body
      - stats: dict with counts
    """
    excel_headers = set()
    body_fields = set()
    stats = {"attachments": 0, "links_found": 0, "links_downloaded": 0}

    with open(eml_path, "rb") as f:
        msg = email.message_from_binary_file(f, policy=policy.default)

    # 1. Extract body fields
    for part in msg.walk():
        if part.get_content_type() == "text/plain":
            try:
                body_text = part.get_content()
                body_fields |= extract_email_body_fields(body_text)
            except Exception:
                pass

    # 2. Extract headers from attached files
    for part in msg.walk():
        fn = part.get_filename()
        if not fn:
            continue
        fn_lower = fn.lower()
        if not any(fn_lower.endswith(ext) for ext in EXCEL_EXTENSIONS):
            continue
        data = part.get_payload(decode=True)
        if not data:
            continue
        stats["attachments"] += 1
        excel_headers |= extract_headers_from_file_data(fn, data)

    # 3. Find links and download Excel files
    if download_links:
        links = extract_download_links(msg)
        stats["links_found"] = len(links)
        for url in links:
            fname, data = download_file(url)
            if fname and data:
                stats["links_downloaded"] += 1
                excel_headers |= extract_headers_from_file_data(fname, data)

    return excel_headers, body_fields, stats


def main():
    parser = argparse.ArgumentParser(
        description="Extract all unique headers/field names from .eml files"
    )
    parser.add_argument(
        "eml_dir",
        nargs="?",
        default=".",
        help="Directory containing .eml files (default: current directory)",
    )
    parser.add_argument(
        "--no-download",
        action="store_true",
        help="Skip downloading Excel files from links in emails",
    )
    parser.add_argument(
        "--output",
        "-o",
        default=None,
        help="Output file path (default: print to stdout)",
    )
    args = parser.parse_args()

    eml_dir = os.path.abspath(args.eml_dir)
    eml_files = sorted(
        f for f in os.listdir(eml_dir) if f.lower().endswith(".eml")
    )

    if not eml_files:
        print(f"No .eml files found in {eml_dir}", file=sys.stderr)
        sys.exit(1)

    print(f"Found {len(eml_files)} .eml file(s) in {eml_dir}\n", file=sys.stderr)

    all_excel_headers = set()
    all_body_fields = set()
    # Track which files each header appears in
    header_sources = defaultdict(list)
    total_attachments = 0
    total_links = 0
    total_downloaded = 0

    for i, fname in enumerate(eml_files, 1):
        eml_path = os.path.join(eml_dir, fname)
        short_name = fname[:70]
        print(f"[{i}/{len(eml_files)}] Processing: {short_name}", file=sys.stderr)

        excel_headers, body_fields, stats = process_eml_file(
            eml_path, download_links=not args.no_download
        )

        total_attachments += stats["attachments"]
        total_links += stats["links_found"]
        total_downloaded += stats["links_downloaded"]

        for h in excel_headers:
            header_sources[h].append(fname)
        for h in body_fields:
            header_sources[h].append(fname)

        all_excel_headers |= excel_headers
        all_body_fields |= body_fields

        if stats["attachments"] or stats["links_found"]:
            print(
                f"         -> {stats['attachments']} attachment(s), "
                f"{stats['links_found']} link(s), "
                f"{len(excel_headers)} excel header(s), "
                f"{len(body_fields)} body field(s)",
                file=sys.stderr,
            )

    # Combine all unique headers
    all_headers = sorted(all_excel_headers | all_body_fields, key=str.lower)

    # Print summary
    print(f"\n{'='*60}", file=sys.stderr)
    print(f"SUMMARY", file=sys.stderr)
    print(f"{'='*60}", file=sys.stderr)
    print(f"  EML files processed:       {len(eml_files)}", file=sys.stderr)
    print(f"  Total Excel attachments:   {total_attachments}", file=sys.stderr)
    print(f"  Total download links:      {total_links}", file=sys.stderr)
    print(f"  Links downloaded:          {total_downloaded}", file=sys.stderr)
    print(f"  Unique Excel col headers:  {len(all_excel_headers)}", file=sys.stderr)
    print(f"  Unique email body fields:  {len(all_body_fields)}", file=sys.stderr)
    print(f"  TOTAL unique headers:      {len(all_headers)}", file=sys.stderr)
    print(f"{'='*60}\n", file=sys.stderr)

    # Build output
    lines = []
    lines.append(f"ALL UNIQUE HEADERS / FIELD NAMES ({len(all_headers)} total)")
    lines.append("=" * 60)
    lines.append("")
    lines.append("--- From Excel/CSV Column Headers ---")
    for h in sorted(all_excel_headers, key=str.lower):
        count = len(header_sources.get(h, []))
        lines.append(f"  {h}  (found in {count} file(s))")
    lines.append("")
    lines.append("--- From Email Body Fields ---")
    for h in sorted(all_body_fields, key=str.lower):
        count = len(header_sources.get(h, []))
        lines.append(f"  {h}  (found in {count} file(s))")
    lines.append("")
    lines.append("--- Combined Unique List (alphabetical) ---")
    for h in all_headers:
        source = "excel" if h in all_excel_headers else "email"
        if h in all_excel_headers and h in all_body_fields:
            source = "both"
        lines.append(f"  {h}  [{source}]")

    output_text = "\n".join(lines) + "\n"

    if args.output:
        with open(args.output, "w") as f:
            f.write(output_text)
        print(f"Results written to {args.output}", file=sys.stderr)
    else:
        print(output_text)


if __name__ == "__main__":
    main()

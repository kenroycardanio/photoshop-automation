#!/usr/bin/env python3
"""Extract NFT member cards from a PDF into Excel (.xlsx) and CSV.

Ken's print PDF is one card per page. Page text looks like:

    NEW FAMILY TRADERS
    8091 6263 8112 6118
    MEMBER SINCE VALID UNTIL
    11/11/2026 Nov 11, 2027 (Thu)
    DELA CRUZ, JUAN M.
    PRINTED: (operator — ignored) 11/11/2026 09:13 Page 1

# is the page/card index (1, 2, 3…). QR Card Number is not printed;
it is '00' + the 16 card digits (no spaces). BRANCH is the first line
(store/branch). The PRINTED line is never written to the output.

Usage:
    python nft_pdf_to_excel.py input.pdf [-o output_basename]

On Windows you can drag a PDF onto this script. The window stays open
until you press Enter.
"""
from __future__ import print_function

import argparse
import csv
import os
import re
import sys
from datetime import datetime

HEADERS = [
    "#",
    "Card Number",
    "QR Card Number",
    "NAME",
    "MEMBER SINCE",
    "Valid Until",
    "BRANCH",
]

# Card number as printed: 4 groups of 4 digits, spaces kept.
CARD_RE = re.compile(r"(?<!\d)(\d{4})[ ]+(\d{4})[ ]+(\d{4})[ ]+(\d{4})(?!\d)")

SINCE_RE = re.compile(r"(?<!\d)(\d{1,2}/\d{1,2}/\d{4})(?!\d)")

MONTH_ALT = (
    r"(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|"
    r"Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|"
    r"Nov(?:ember)?|Dec(?:ember)?)"
)

# Valid Until may wrap, e.g. "Oct 25, 2027" then "(Mon)" on the next line.
UNTIL_RE = re.compile(
    r"\b(" + MONTH_ALT + r"\s+\d{1,2}\s*,\s*\d{4}\s*\(\s*[A-Za-z]{3}\s*\))",
    re.IGNORECASE | re.DOTALL,
)

UNTIL_DATE_ONLY_RE = re.compile(
    r"\b(" + MONTH_ALT + r"\s+\d{1,2}\s*,)",
    re.IGNORECASE,
)

# LAST, FIRST  or LAST,FIRST  — comma space is optional; trailing period optional.
NAME_RE = re.compile(
    r"([A-Za-zÑñ][A-Za-zÑñ .'\-]*?,[ ]?[A-Za-zÑñ][A-Za-zÑñ .'\-]*)"
)

PRINTED_LINE_RE = re.compile(r"^[^\S\n]*PRINTED:.*$", re.IGNORECASE | re.MULTILINE)

SKIP_LABEL_RE = re.compile(
    r"^(?:MEMBER\s*SINCE|VALID\s*UNTIL|MEMBER\s+SINCE\s+VALID\s+UNTIL|"
    r"#|CARD\s*NUMBER|QR\s*CARD\s*NUMBER|NAME|BRANCH)$",
    re.IGNORECASE,
)

# Listing-PDF fallback: "#"+card+QR+name+since glued, Valid Until often on the next line.
GLUED_RE = re.compile(
    r"(?P<num>\d{1,4})"
    r"(?P<c1>\d{4})[ ]+(?P<c2>\d{4})[ ]+(?P<c3>\d{4})[ ]+(?P<c4>\d{4})"
    r"(?P<qr>\d{18})"
    r"(?P<name>.+?)"
    r"(?P<since>\d{1,2}/\d{1,2}/\d{4})"
)

MONTH_NUM = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}


def digits_only(value):
    return re.sub(r"\D", "", value or "")


def clean_spaces(value):
    """Trim and collapse whitespace; keep 'LAST,FIRST' without inserting a space."""
    if value is None:
        return ""
    return " ".join(str(value).split())


def format_card_number(value):
    """16 digits as 'XXXX XXXX XXXX XXXX', leading zeros kept."""
    digits = digits_only(value)
    if len(digits) != 16:
        return clean_spaces(value)
    return "%s %s %s %s" % (digits[0:4], digits[4:8], digits[8:12], digits[12:16])


def qr_from_card_digits(card_value):
    """QR is not on the page: '00' + 16 card digits, no spaces."""
    digits = digits_only(card_value)
    if len(digits) != 16:
        return ""
    return "00" + digits


def format_valid_until(value):
    text = clean_spaces(value)
    text = re.sub(r"\(\s+", "(", text)
    text = re.sub(r"\s+\)", ")", text)
    return text


def strip_printed_lines(text):
    """Drop PRINTED: lines so the operator name never reaches the output."""
    if not text:
        return ""
    return PRINTED_LINE_RE.sub("", text)


def parse_member_since(value):
    text = clean_spaces(value)
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", text)
    if not m:
        return None
    month, day, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return datetime(year, month, day)
    except ValueError:
        return None


def parse_valid_until(value):
    text = format_valid_until(value)
    m = re.search(
        r"(" + MONTH_ALT + r")\s+(\d{1,2}),\s*(\d{4})(?:\s*\(([A-Za-z]{3})\))?",
        text,
        re.IGNORECASE,
    )
    if not m:
        return None
    month = MONTH_NUM.get(m.group(1)[:3].lower())
    if not month:
        return None
    try:
        return datetime(int(m.group(3)), month, int(m.group(2)))
    except ValueError:
        return None


def _looks_like_until_fragment(line):
    s = clean_spaces(line)
    if UNTIL_RE.search(s):
        return True
    if UNTIL_DATE_ONLY_RE.search(s) and re.search(r"\d{4}", s):
        return True
    if re.match(r"^\(\s*[A-Za-z]{3}\s*\)$", s):
        return True
    return False


def find_name(text):
    """Pick a LAST, FIRST line. Skip dates (they also contain a comma)."""
    if not text:
        return ""
    best = ""
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.upper().startswith("PRINTED"):
            continue
        if SKIP_LABEL_RE.match(line):
            continue
        if _looks_like_until_fragment(line) and not NAME_RE.search(
            UNTIL_RE.sub("", line)
        ):
            continue
        search_in = UNTIL_RE.sub(" ", line)
        search_in = SINCE_RE.sub(" ", search_in)
        m = NAME_RE.search(search_in)
        if not m:
            continue
        cand = clean_spaces(m.group(1))
        if parse_member_since(cand) or parse_valid_until(cand):
            continue
        if CARD_RE.search(cand):
            continue
        if SKIP_LABEL_RE.match(cand):
            continue
        best = cand
    return best


def find_branch(text_before_card):
    for raw_line in (text_before_card or "").splitlines():
        line = clean_spaces(raw_line)
        if not line:
            continue
        if SKIP_LABEL_RE.match(line):
            continue
        if line.upper().startswith("PRINTED"):
            continue
        if CARD_RE.search(line):
            line = clean_spaces(CARD_RE.sub("", line))
            if not line or SKIP_LABEL_RE.match(line):
                continue
        if SINCE_RE.search(line) or _looks_like_until_fragment(line):
            continue
        if NAME_RE.search(line):
            continue
        return line
    return ""


def empty_row(page_number):
    return {
        "#": str(page_number),
        "Card Number": "",
        "QR Card Number": "",
        "NAME": "",
        "MEMBER SINCE": "",
        "Valid Until": "",
        "BRANCH": "",
        "_page": page_number,
        "_source": "",
    }


def parse_page_text(text, page_number):
    """Parse one card from pdfplumber extract_text. None if no card number."""
    cleaned = strip_printed_lines(text or "")
    if not clean_spaces(cleaned):
        return None
    card_m = CARD_RE.search(cleaned)
    if not card_m:
        return None

    card = "%s %s %s %s" % card_m.group(1, 2, 3, 4)
    after = cleaned[card_m.end() :]
    before = cleaned[: card_m.start()]

    since_m = SINCE_RE.search(after) or SINCE_RE.search(cleaned)
    until_m = UNTIL_RE.search(after) or UNTIL_RE.search(cleaned)

    name = find_name(after) or find_name(cleaned)
    branch = find_branch(before)

    row = empty_row(page_number)
    row["Card Number"] = format_card_number(card)
    row["QR Card Number"] = qr_from_card_digits(card)
    row["NAME"] = name
    row["MEMBER SINCE"] = since_m.group(1) if since_m else ""
    row["Valid Until"] = format_valid_until(until_m.group(1)) if until_m else ""
    row["BRANCH"] = branch
    row["_source"] = "text"
    return row


def parse_glued_blob(blob, page_number, following_text=""):
    """Fallback for listing PDFs where cells copy as one glued string."""
    text = strip_printed_lines((blob or "") + "\n" + (following_text or ""))
    m = GLUED_RE.search(text.replace("\n", ""))
    if not m:
        m = GLUED_RE.search(re.sub(r"\s+", " ", text))
    if not m:
        return None
    card = "%s %s %s %s" % (m.group("c1"), m.group("c2"), m.group("c3"), m.group("c4"))
    qr = m.group("qr")
    name = clean_spaces(m.group("name"))
    since = m.group("since")
    rest = text[m.end() :] if m.end() <= len(text) else following_text
    until_m = UNTIL_RE.search(rest) or UNTIL_RE.search(text)
    num = m.group("num").lstrip("0") or "0"
    # Prefer the page index when the glued '#' looks like a leftover digit.
    row_num = str(page_number)
    if num.isdigit() and 1 <= int(num) <= 9999:
        row_num = str(int(num))

    row = empty_row(page_number)
    row["#"] = row_num
    row["Card Number"] = format_card_number(card)
    row["QR Card Number"] = qr if len(qr) == 18 else qr_from_card_digits(card)
    row["NAME"] = name
    row["MEMBER SINCE"] = since
    row["Valid Until"] = format_valid_until(until_m.group(1)) if until_m else ""
    row["_source"] = "table"
    return row


def _normalize_header(value):
    return re.sub(r"[^a-z0-9]+", "", (value or "").lower())


def _is_header_row(cells):
    joined = " ".join(_normalize_header(c) for c in cells)
    return "cardnumber" in joined and ("name" in joined or "validuntil" in joined)


def parse_table_cells(cells, headers, page_number):
    cells = [clean_spaces(c) for c in (cells or [])]
    if not any(cells) or _is_header_row(cells):
        return None
    if headers:
        mapped = {}
        for h, c in zip(headers, cells):
            key = _normalize_header(h)
            mapped[key] = c
        card = mapped.get("cardnumber") or ""
        if not digits_only(card) and CARD_RE.search(" ".join(cells)):
            return None
        if len(digits_only(card)) == 16 or CARD_RE.search(card):
            row = empty_row(page_number)
            if mapped.get("") or mapped.get("number"):
                num = digits_only(mapped.get("") or mapped.get("number") or "")
                if num:
                    row["#"] = str(int(num)) if num.isdigit() else num
            row["Card Number"] = format_card_number(card)
            qr = digits_only(mapped.get("qrcardnumber") or "")
            row["QR Card Number"] = qr if len(qr) == 18 else qr_from_card_digits(card)
            row["NAME"] = mapped.get("name") or ""
            row["MEMBER SINCE"] = mapped.get("membersince") or ""
            row["Valid Until"] = format_valid_until(mapped.get("validuntil") or "")
            row["BRANCH"] = mapped.get("branch") or ""
            row["_source"] = "table"
            return row
    blob = "".join(cells)
    return parse_glued_blob(blob, page_number, " ".join(cells))


def extract_tables_safe(page):
    try:
        tables = page.extract_tables() or []
    except Exception:
        return []
    return tables


def parse_page_tables(page, page_number):
    """Table-mode fallback when extract_text does not match a card."""
    tables = extract_tables_safe(page)
    leftovers = []
    for table in tables:
        if not table:
            continue
        headers = None
        for raw in table:
            cells = [(c or "").replace("\n", " ") for c in raw]
            if _is_header_row(cells):
                headers = cells
                continue
            row = parse_table_cells(cells, headers, page_number)
            if row:
                return row
            leftovers.append(" ".join(cells))
    blob = "\n".join(leftovers)
    if blob.strip():
        row = parse_page_text(blob, page_number)
        if row:
            row["_source"] = "table"
            return row
        return parse_glued_blob(blob, page_number)
    return None


def extract_page(page, page_number):
    text = ""
    try:
        text = page.extract_text() or ""
    except Exception:
        text = ""
    row = parse_page_text(text, page_number)
    if row:
        return row, text
    row = parse_page_tables(page, page_number)
    return row, text


def validate_row(row):
    """Return issue strings. Never raises. Identify the row by # in the summary."""
    issues = []
    card_digits = digits_only(row.get("Card Number"))
    qr_digits = digits_only(row.get("QR Card Number"))
    if len(card_digits) != 16:
        issues.append(
            "Card Number is %d digits (want 16)" % len(card_digits)
        )
    if len(qr_digits) != 18:
        issues.append(
            "QR Card Number is %d digits (want 18)" % len(qr_digits)
        )
    elif len(card_digits) == 16 and qr_digits[-16:] != card_digits:
        issues.append("QR last 16 digits do not match Card Number")
    if not clean_spaces(row.get("NAME")):
        issues.append("missing NAME")
    if not clean_spaces(row.get("MEMBER SINCE")):
        issues.append("missing MEMBER SINCE")
    elif parse_member_since(row.get("MEMBER SINCE")) is None:
        issues.append("MEMBER SINCE date does not parse")
    if not clean_spaces(row.get("Valid Until")):
        issues.append("missing Valid Until")
    elif parse_valid_until(row.get("Valid Until")) is None:
        issues.append("Valid Until date does not parse")
    return issues


def write_xlsx(rows, path):
    try:
        from openpyxl import Workbook
    except ImportError:
        print("openpyxl is not installed. pip install openpyxl", file=sys.stderr)
        return False

    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)

    wb = Workbook()
    ws = wb.active
    ws.title = "NFT CARDS"

    for col, header in enumerate(HEADERS, 1):
        cell = ws.cell(1, col, header)
        cell.number_format = "@"

    for r_i, row in enumerate(rows, 2):
        for c_i, header in enumerate(HEADERS, 1):
            value = row.get(header)
            if value is None:
                value = ""
            cell = ws.cell(r_i, c_i, str(value))
            # Text format so Excel keeps leading zeros and card spaces.
            cell.number_format = "@"

    widths = {
        "A": 8,
        "B": 22,
        "C": 22,
        "D": 32,
        "E": 16,
        "F": 24,
        "G": 28,
    }
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width

    wb.save(path)
    return True


def write_csv(rows, path):
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)
    # utf-8-sig = UTF-8 with BOM, so Excel on Windows opens it correctly.
    with open(path, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle, fieldnames=HEADERS, extrasaction="ignore", lineterminator="\n"
        )
        writer.writeheader()
        for row in rows:
            writer.writerow({h: "" if row.get(h) is None else str(row.get(h)) for h in HEADERS})
    return True


def extract_pdf(pdf_path):
    try:
        import pdfplumber
    except ImportError:
        print(
            "pdfplumber is not installed. pip install pdfplumber openpyxl",
            file=sys.stderr,
        )
        return None

    rows = []
    unmatched = []
    page_count = 0
    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)
        for index, page in enumerate(pdf.pages, 1):
            try:
                row, _text = extract_page(page, index)
            except Exception as exc:
                unmatched.append((index, "error: %s" % exc))
                continue
            if row is None:
                unmatched.append((index, "no card data matched"))
                continue
            row["_issues"] = validate_row(row)
            rows.append(row)
    return {"pages": page_count, "rows": rows, "unmatched": unmatched}


def print_summary(result, xlsx_path, csv_path):
    rows = result["rows"]
    print("Pages: %d" % result["pages"])
    print("Rows found: %d" % len(rows))
    if xlsx_path:
        print("Wrote: %s" % xlsx_path)
    if csv_path:
        print("Wrote: %s" % csv_path)

    broken = []
    for row in rows:
        issues = row.get("_issues") or validate_row(row)
        if issues:
            broken.append((row.get("#") or "?", issues))
    if broken:
        print("")
        print("Broken rows (by #, not crashed):")
        for num, issues in broken:
            for issue in issues:
                print("  #%s — %s" % (num, issue))
    else:
        print("Broken rows: none")

    if result["unmatched"]:
        print("")
        print("Unmatched pages:")
        for num, reason in result["unmatched"]:
            print("  page %s — %s" % (num, reason))
    else:
        print("Unmatched pages: none")


def pause_windows():
    if os.name != "nt":
        return
    stdin = getattr(sys, "stdin", None)
    if stdin is None:
        return
    try:
        if not stdin.isatty():
            return
    except Exception:
        return
    try:
        input("Press Enter to close...")
    except EOFError:
        pass


def build_arg_parser():
    parser = argparse.ArgumentParser(
        description=(
            "Extract NFT member cards (one card per PDF page) to Excel and CSV "
            "for back_fill_NFT.jsx / Data20.jsx."
        )
    )
    parser.add_argument(
        "pdf",
        nargs="?",
        help="input PDF (drag-and-drop onto this script on Windows is fine)",
    )
    parser.add_argument(
        "-o",
        "--output",
        help="output basename without extension (writes .xlsx and .csv)",
    )
    return parser


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if not args.pdf:
        parser.print_help()
        print("")
        print("Drop a PDF on this script, or: python nft_pdf_to_excel.py input.pdf")
        return 2

    pdf_path = os.path.abspath(args.pdf)
    if not os.path.isfile(pdf_path):
        print("File not found: %s" % pdf_path, file=sys.stderr)
        return 2

    if args.output:
        base = args.output
        if base.lower().endswith(".xlsx") or base.lower().endswith(".csv"):
            base = os.path.splitext(base)[0]
        if not os.path.isabs(base):
            base = os.path.abspath(base)
    else:
        base = os.path.splitext(pdf_path)[0]

    xlsx_path = base + ".xlsx"
    csv_path = base + ".csv"

    result = extract_pdf(pdf_path)
    if result is None:
        return 3

    wrote_xlsx = write_xlsx(result["rows"], xlsx_path)
    wrote_csv = write_csv(result["rows"], csv_path)
    print_summary(
        result,
        xlsx_path if wrote_xlsx else None,
        csv_path if wrote_csv else None,
    )
    if not wrote_xlsx or not wrote_csv:
        return 3
    return 0


if __name__ == "__main__":
    code = 1
    try:
        code = main()
    except Exception as exc:
        print("Error: %s" % exc, file=sys.stderr)
        code = 1
    finally:
        pause_windows()
    sys.exit(code)

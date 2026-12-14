#!/usr/bin/env python3
"""Dummy-data tests for nft_pdf_to_excel.py. No real member names.

    python test/test_nft_pdf_to_excel.py
"""
from __future__ import print_function

import csv
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import nft_pdf_to_excel as conv
from generate_dummy_nft_pdf import DUMMY_CARDS, PRINTED_OPERATOR, build_dummy_pdf

passed = 0
failed = 0


def assert_true(cond, msg):
    global passed, failed
    if cond:
        passed += 1
        return
    failed += 1
    print("FAIL: " + msg)


def assert_eq(got, want, msg):
    assert_true(got == want, "%s (got %r, want %r)" % (msg, got, want))


KEN_PAGE = """NEW FAMILY TRADERS
8091 6263 8112 6118
MEMBER SINCE VALID UNTIL
11/11/2026 Nov 11, 2027 (Thu)
DELA CRUZ, JUAN M.
PRINTED: some operator name 11/11/2026 09:13 Page 1
"""

WRAPPED_PAGE = """NFT SAMPLE BRANCH
0092 7268 0101 4256
MEMBER SINCE VALID UNTIL
10/25/2026 Oct 25, 2027
(Mon)
SANTOS,ANA L.
PRINTED: Dummy Operator 10/25/2026 09:13 Page 2
"""

NO_PERIOD_PAGE = """NEW FAMILY TRADERS
7111 1263 6084 3273
MEMBER SINCE VALID UNTIL
8/27/2026 Aug 27, 2027 (Fri)
REYES, MARIA C
PRINTED: Dummy Operator 8/27/2026 09:13 Page 3
"""

LEADING_ZERO_PAGE = """NFT CEBU DUMMY
0001 2345 6789 0123
MEMBER SINCE VALID UNTIL
1/5/2027 Jan 5, 2028 (Wed)
TAN, PETER K.
PRINTED: Dummy Operator 1/5/2027 09:13 Page 4
"""


def test_parse_ken_layout():
    row = conv.parse_page_text(KEN_PAGE, 1)
    assert_true(row is not None, "Ken layout page parses")
    assert_eq(row["#"], "1", "# is page/card index 1")
    assert_eq(row["Card Number"], "8091 6263 8112 6118", "card keeps groups of 4")
    assert_eq(row["QR Card Number"], "008091626381126118", "QR is 00 + 16 digits")
    assert_eq(row["NAME"], "DELA CRUZ, JUAN M.", "name as printed")
    assert_eq(row["MEMBER SINCE"], "11/11/2026", "MEMBER SINCE M/D/YYYY")
    assert_eq(row["Valid Until"], "Nov 11, 2027 (Thu)", "Valid Until single line")
    assert_eq(row["BRANCH"], "NEW FAMILY TRADERS", "first line is BRANCH")
    assert_true("PRINTED" not in row["NAME"], "PRINTED is not in NAME")
    assert_true("operator" not in row["NAME"].lower(), "operator name is not in NAME")
    for key in conv.HEADERS:
        assert_true("operator" not in str(row.get(key)).lower(), key + " has no operator")
        assert_true("PRINTED" not in str(row.get(key)), key + " has no PRINTED")
    assert_eq(conv.validate_row(row), [], "Ken layout row is valid")


def test_parse_variants():
    wrapped = conv.parse_page_text(WRAPPED_PAGE, 2)
    assert_true(wrapped is not None, "wrapped Valid Until page parses")
    assert_eq(wrapped["#"], "2", "page 2 #")
    assert_eq(wrapped["Card Number"], "0092 7268 0101 4256", "leading zeros + spaces kept")
    assert_eq(
        wrapped["QR Card Number"],
        "000092726801014256",
        "QR 00 + 16 digits including leading zeros",
    )
    assert_eq(wrapped["NAME"], "SANTOS,ANA L.", "name keeps missing space after comma")
    assert_eq(wrapped["Valid Until"], "Oct 25, 2027 (Mon)", "wrapped weekday is joined")
    assert_eq(wrapped["BRANCH"], "NFT SAMPLE BRANCH", "branch can differ per PDF/page")
    assert_eq(conv.validate_row(wrapped), [], "wrapped row is valid")

    no_period = conv.parse_page_text(NO_PERIOD_PAGE, 3)
    assert_eq(no_period["NAME"], "REYES, MARIA C", "name without trailing period kept")
    assert_eq(no_period["MEMBER SINCE"], "8/27/2026", "unpadded M/D/YYYY")
    assert_eq(conv.validate_row(no_period), [], "no-period row is valid")

    zeros = conv.parse_page_text(LEADING_ZERO_PAGE, 4)
    assert_eq(zeros["Card Number"], "0001 2345 6789 0123", "card leading zeros kept")
    assert_eq(zeros["QR Card Number"], "000001234567890123", "QR keeps those zeros")
    assert_eq(zeros["MEMBER SINCE"], "1/5/2027", "single-digit month/day")
    assert_eq(conv.validate_row(zeros), [], "leading-zero row is valid")


def test_qr_and_card_helpers():
    assert_eq(
        conv.qr_from_card_digits("0092 7268 0101 4256"),
        "000092726801014256",
        "QR helper matches brief",
    )
    assert_eq(
        conv.format_card_number("0092726801014256"),
        "0092 7268 0101 4256",
        "format 16 digits with spaces",
    )
    assert_eq(len(conv.digits_only("0092 7268 0101 4256")), 16, "card is 16 digits")
    assert_eq(len(conv.qr_from_card_digits("0092 7268 0101 4256")), 18, "QR is 18 digits")


def test_broken_and_unmatched_text():
    missing_name = conv.parse_page_text(
        "NEW FAMILY TRADERS\n8091 6263 8112 6118\n"
        "MEMBER SINCE VALID UNTIL\n11/11/2026 Nov 11, 2027 (Thu)\n"
        "PRINTED: Dummy Operator 11/11/2026 09:13 Page 9\n",
        9,
    )
    assert_true(missing_name is not None, "page with card but no name still returns a row")
    issues = conv.validate_row(missing_name)
    assert_true(any("NAME" in i for i in issues), "missing NAME is reported")
    assert_eq(missing_name["#"], "9", "broken row is identified by #")

    none_row = conv.parse_page_text("Cover sheet — not a member card\n", 7)
    assert_true(none_row is None, "page without a card number does not match")

    mismatch = {
        "#": "12",
        "Card Number": "8091 6263 8112 6118",
        "QR Card Number": "001111111111111111",
        "NAME": "TAN, PETER K.",
        "MEMBER SINCE": "11/11/2026",
        "Valid Until": "Nov 11, 2027 (Thu)",
        "BRANCH": "NFT SAMPLE BRANCH",
    }
    qr_issues = conv.validate_row(mismatch)
    assert_true(
        any("do not match" in i for i in qr_issues),
        "QR last 16 vs card mismatch is a warning, not a crash",
    )

    bad_digits = dict(mismatch)
    bad_digits["Card Number"] = "8091 6263"
    bad_digits["QR Card Number"] = "00"
    digit_issues = conv.validate_row(bad_digits)
    assert_true(any("16" in i for i in digit_issues), "wrong card digit count is reported")
    assert_true(any("18" in i for i in digit_issues), "wrong QR digit count is reported")


def test_glued_table_fallback():
    blob = "30092 7268 0101 4256000092726801014256SANTOS,ANA L.10/25/2026"
    following = "Oct 25, 2027 (Mon)"
    row = conv.parse_glued_blob(blob, 3, following)
    assert_true(row is not None, "glued listing row parses")
    assert_eq(row["Card Number"], "0092 7268 0101 4256", "glued card")
    assert_eq(row["QR Card Number"], "000092726801014256", "glued QR 18 digits")
    assert_eq(row["NAME"], "SANTOS,ANA L.", "glued name")
    assert_eq(row["MEMBER SINCE"], "10/25/2026", "glued MEMBER SINCE")
    assert_eq(row["Valid Until"], "Oct 25, 2027 (Mon)", "Valid Until from following line")
    assert_eq(conv.validate_row(row), [], "glued row is valid")


def _expected_qr(card):
    return "00" + conv.digits_only(card)


def test_dummy_pdf_extraction():
    tmp = tempfile.mkdtemp(prefix="nft-pdf-")
    pdf_path = os.path.join(tmp, "dummy_nft_cards.pdf")
    junk_path = os.path.join(tmp, "dummy_nft_cards_junk.pdf")
    build_dummy_pdf(pdf_path)
    build_dummy_pdf(junk_path, extra_junk_page=True)

    result = conv.extract_pdf(pdf_path)
    assert_true(result is not None, "extract_pdf returns a result")
    assert_eq(result["pages"], 4, "dummy PDF has 4 card pages")
    assert_eq(len(result["rows"]), 4, "4 cards extracted")
    assert_eq(result["unmatched"], [], "no unmatched pages on the all-card PDF")

    for i, spec in enumerate(DUMMY_CARDS):
        row = result["rows"][i]
        n = str(i + 1)
        assert_eq(row["#"], n, "PDF card %s #" % n)
        assert_eq(row["Card Number"], spec["card"], "PDF card %s number" % n)
        assert_eq(row["QR Card Number"], _expected_qr(spec["card"]), "PDF card %s QR" % n)
        assert_eq(row["NAME"], spec["name"], "PDF card %s name" % n)
        assert_eq(row["MEMBER SINCE"], spec["since"], "PDF card %s since" % n)
        assert_eq(row["Valid Until"], spec["until"], "PDF card %s until" % n)
        assert_eq(row["BRANCH"], spec["branch"], "PDF card %s branch" % n)
        assert_eq(row.get("_issues") or [], [], "PDF card %s has no issues" % n)
        for key in conv.HEADERS:
            val = str(row.get(key) or "")
            assert_true(PRINTED_OPERATOR not in val, "PDF card %s %s has no operator" % (n, key))
            assert_true("PRINTED" not in val, "PDF card %s %s has no PRINTED" % (n, key))

    # Leading zeros survived as strings
    assert_true(result["rows"][1]["Card Number"].startswith("0092"), "page 2 card starts with 0092")
    assert_true(result["rows"][1]["QR Card Number"].startswith("0000"), "page 2 QR starts with 0000")
    assert_true(result["rows"][3]["Card Number"].startswith("0001"), "page 4 card starts with 0001")

    junk = conv.extract_pdf(junk_path)
    assert_eq(junk["pages"], 5, "junk PDF is 4 cards + cover")
    assert_eq(len(junk["rows"]), 4, "junk page is not turned into a card row")
    assert_eq(len(junk["unmatched"]), 1, "one unmatched page")
    assert_eq(junk["unmatched"][0][0], 5, "unmatched page reported by page number")

    out_base = os.path.join(tmp, "nft_out")
    xlsx_path = out_base + ".xlsx"
    csv_path = out_base + ".csv"
    assert_true(conv.write_xlsx(result["rows"], xlsx_path), "xlsx wrote")
    assert_true(conv.write_csv(result["rows"], csv_path), "csv wrote")
    _check_xlsx(xlsx_path, result["rows"])
    _check_csv(csv_path, result["rows"])

    # CLI: drag-and-drop style (pdf path only) plus -o
    cli_base = os.path.join(tmp, "cli_out")
    code = conv.main([pdf_path, "-o", cli_base])
    assert_eq(code, 0, "CLI exits 0")
    assert_true(os.path.isfile(cli_base + ".xlsx"), "CLI wrote xlsx")
    assert_true(os.path.isfile(cli_base + ".csv"), "CLI wrote csv")


def _check_xlsx(path, rows):
    import openpyxl

    wb = openpyxl.load_workbook(path)
    ws = wb.active
    header = [ws.cell(1, c).value for c in range(1, len(conv.HEADERS) + 1)]
    assert_eq(header, conv.HEADERS, "xlsx headers")
    for r_i, row in enumerate(rows, 2):
        for c_i, key in enumerate(conv.HEADERS, 1):
            cell = ws.cell(r_i, c_i)
            assert_eq(cell.value, row[key], "xlsx %s row %s" % (key, r_i))
            assert_true(isinstance(cell.value, str), "xlsx %s row %s is str" % (key, r_i))
            fmt = (cell.number_format or "").replace("\\", "")
            assert_true(
                fmt == "@" or "text" in fmt.lower(),
                "xlsx %s row %s is text format (got %r)" % (key, r_i, cell.number_format),
            )
    # Scientific notation must not appear for QR / card
    qr_cell = ws.cell(3, 3)  # page 2 QR
    assert_true("E+" not in str(qr_cell.value).upper(), "xlsx QR is not scientific notation")
    assert_eq(qr_cell.value, "000092726801014256", "xlsx QR leading zeros")
    wb.close()


def _check_csv(path, rows):
    raw = open(path, "rb").read()
    assert_true(raw.startswith(b"\xef\xbb\xbf"), "CSV has UTF-8 BOM")
    with open(path, "r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        assert_eq(reader.fieldnames, conv.HEADERS, "CSV headers")
        got = list(reader)
    assert_eq(len(got), len(rows), "CSV row count")
    for i, row in enumerate(rows):
        for key in conv.HEADERS:
            assert_eq(got[i][key], row[key], "CSV %s row %s" % (key, i + 1))
    assert_eq(got[1]["QR Card Number"], "000092726801014256", "CSV QR leading zeros")
    assert_eq(got[1]["Card Number"], "0092 7268 0101 4256", "CSV card spaces")


def test_dates_parse():
    assert_true(conv.parse_member_since("11/11/2026") is not None, "11/11/2026 parses")
    assert_true(conv.parse_member_since("1/5/2027") is not None, "1/5/2027 parses")
    assert_true(conv.parse_member_since("13/40/2026") is None, "bad since date fails parse")
    assert_true(conv.parse_valid_until("Nov 11, 2027 (Thu)") is not None, "until with weekday")
    assert_true(conv.parse_valid_until("Oct 25, 2027 (Mon)") is not None, "Oct 25 until")
    assert_true(conv.parse_valid_until("not a date") is None, "junk until fails parse")


def main():
    test_parse_ken_layout()
    test_parse_variants()
    test_qr_and_card_helpers()
    test_broken_and_unmatched_text()
    test_glued_table_fallback()
    test_dates_parse()
    test_dummy_pdf_extraction()
    print("Passed: %d  Failed: %d" % (passed, failed))
    if failed:
        sys.exit(1)
    return 0


if __name__ == "__main__":
    sys.exit(main())

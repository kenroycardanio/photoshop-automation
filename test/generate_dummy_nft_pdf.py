#!/usr/bin/env python3
"""Build a dummy one-card-per-page NFT PDF for tests. Fake names only."""
import argparse
import os
import sys

# Dummy cards — made-up names/branches, never real members.
DUMMY_CARDS = [
    {
        "branch": "NEW FAMILY TRADERS",
        "card": "8091 6263 8112 6118",
        "since": "11/11/2026",
        "until": "Nov 11, 2027 (Thu)",
        "name": "DELA CRUZ, JUAN M.",
        "wrap_until": False,
    },
    {
        "branch": "NFT SAMPLE BRANCH",
        "card": "0092 7268 0101 4256",
        "since": "10/25/2026",
        "until": "Oct 25, 2027 (Mon)",
        "name": "SANTOS,ANA L.",
        "wrap_until": True,
    },
    {
        "branch": "NEW FAMILY TRADERS",
        "card": "7111 1263 6084 3273",
        "since": "8/27/2026",
        "until": "Aug 27, 2027 (Fri)",
        "name": "REYES, MARIA C",
        "wrap_until": False,
    },
    {
        "branch": "NFT CEBU DUMMY",
        "card": "0001 2345 6789 0123",
        "since": "1/5/2027",
        "until": "Jan 5, 2028 (Wed)",
        "name": "TAN, PETER K.",
        "wrap_until": False,
    },
]

PRINTED_OPERATOR = "Dummy Operator"


def _until_parts(until):
    text = until.strip()
    if " (" in text:
        date_part, rest = text.rsplit(" (", 1)
        weekday = "(" + rest
        return date_part, weekday
    return text, ""


def draw_card(canvas, page_width, page_height, card, page_num):
    """Layout matches Ken's print PDF: labels on one line, dates below, name, PRINTED."""
    y = page_height - 96
    canvas.setFont("Times-Bold", 18)
    canvas.drawString(72, y, card["branch"])

    y -= 36
    canvas.setFont("Courier-Bold", 20)
    canvas.drawString(72, y, card["card"])

    y -= 40
    canvas.setFont("Helvetica", 11)
    canvas.drawString(72, y, "MEMBER SINCE")
    canvas.drawString(260, y, "VALID UNTIL")

    y -= 18
    canvas.setFont("Helvetica", 12)
    canvas.drawString(72, y, card["since"])
    date_part, weekday = _until_parts(card["until"])
    if card.get("wrap_until") and weekday:
        canvas.drawString(260, y, date_part)
        y -= 14
        canvas.drawString(260, y, weekday)
    else:
        canvas.drawString(260, y, card["until"])

    y -= 36
    canvas.setFont("Times-Bold", 16)
    canvas.drawString(72, y, card["name"])

    canvas.setFont("Helvetica", 9)
    printed = "PRINTED: %s %s 09:13 Page %d" % (
        PRINTED_OPERATOR,
        card["since"],
        page_num,
    )
    canvas.drawString(72, 48, printed)


def draw_junk_page(canvas, page_width, page_height):
    canvas.setFont("Helvetica", 14)
    canvas.drawString(72, page_height - 96, "Cover sheet — not a member card")
    canvas.setFont("Helvetica", 11)
    canvas.drawString(72, page_height - 120, "No card number on this page.")


def build_dummy_pdf(path, extra_junk_page=False, cards=None):
    try:
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfgen import canvas as pdf_canvas
    except ImportError:
        raise SystemExit(
            "reportlab is not installed. pip install reportlab  (tests only)"
        )

    cards = list(DUMMY_CARDS if cards is None else cards)
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)

    c = pdf_canvas.Canvas(path, pagesize=letter)
    width, height = letter
    for i, card in enumerate(cards, 1):
        draw_card(c, width, height, card, i)
        c.showPage()
    if extra_junk_page:
        draw_junk_page(c, width, height)
        c.showPage()
    c.save()
    return path


def main(argv=None):
    parser = argparse.ArgumentParser(description="Write a dummy NFT card PDF (fake names).")
    parser.add_argument(
        "-o",
        "--output",
        default=os.path.join(os.path.dirname(__file__), "dummy_nft_cards.pdf"),
        help="output PDF path",
    )
    parser.add_argument(
        "--junk-page",
        action="store_true",
        help="append a non-card page so unmatched-page handling can be tested",
    )
    args = parser.parse_args(argv)
    build_dummy_pdf(args.output, extra_junk_page=args.junk_page)
    print("Wrote dummy PDF: %s" % args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())

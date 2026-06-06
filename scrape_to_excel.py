#!/usr/bin/env python3
"""scrape_to_excel.py - scrape books.toscrape.com into a formatted Excel report.

It collects every book from http://books.toscrape.com (title, price, rating,
availability) across all catalogue pages, then writes a styled workbook
"books_report.xlsx" (via openpyxl) with two sheets:

  * "Books"   - one row per book; bold colored header with white text,
                a frozen header row, and auto-fitted column widths.
  * "Summary" - total books, average / min / max price, a breakdown of books
                per star rating (1-5), and a bar chart of that breakdown.

The scraper is polite: it sends a User-Agent header and pauses between requests.

Usage:
    python scrape_to_excel.py
"""

import sys
import time
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --- Scraping configuration -------------------------------------------------
START_URL = "http://books.toscrape.com/catalogue/page-1.html"
OUTPUT_FILE = Path(__file__).resolve().parent / "books_report.xlsx"
REQUEST_DELAY = 1.0  # seconds between page requests (be gentle on the server)
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; LearningScraper/1.0)"}
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

# --- Styling configuration --------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="4472C4")  # blue
HEADER_FONT = Font(bold=True, color="FFFFFF")          # bold white text
CURRENCY_FORMAT = "£#,##0.00"                      # e.g. £51.77
COLUMN_LABELS = ["Title", "Price (GBP)", "Rating (stars)", "Availability"]
MAX_COL_WIDTH = 60  # cap auto-fit so very long titles do not explode the layout


# --- Scraping ---------------------------------------------------------------
def parse_rating(article) -> int:
    """Return the star rating (1-5) from <p class="star-rating X">."""
    tag = article.select_one("p.star-rating")
    if tag is not None:
        for css_class in tag.get("class", []):
            if css_class in RATING_WORDS:
                return RATING_WORDS[css_class]
    return 0


def parse_price(text: str) -> float:
    """Convert a price label like '£51.77' into the float 51.77."""
    cleaned = "".join(ch for ch in text if ch.isdigit() or ch == ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def parse_book(article) -> dict:
    """Extract title, price, rating and availability from one book card."""
    return {
        "title": article.h3.a["title"].strip(),
        "price": parse_price(article.select_one("p.price_color").get_text()),
        "rating": parse_rating(article),
        "availability": article.select_one("p.instock.availability").get_text(strip=True),
    }


def scrape(session: requests.Session) -> tuple[list[dict], int]:
    """Walk every catalogue page. Return (list_of_books, pages_visited)."""
    books: list[dict] = []
    pages = 0
    url = START_URL

    while url:
        response = session.get(url, headers=HEADERS, timeout=30)
        response.raise_for_status()
        response.encoding = "utf-8"
        pages += 1

        soup = BeautifulSoup(response.text, "html.parser")
        cards = soup.select("article.product_pod")
        for article in cards:
            books.append(parse_book(article))

        print(f"  page {pages:>2}: {len(cards)} books")

        next_link = soup.select_one("li.next a")
        url = urljoin(url, next_link["href"]) if next_link else None
        if url:
            time.sleep(REQUEST_DELAY)  # be polite between requests

    return books, pages


# --- Excel helpers ----------------------------------------------------------
def style_header_row(ws, row: int, columns: range) -> None:
    """Apply the bold/white-on-blue header style to a row of cells."""
    for col in columns:
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")


def autofit_columns(ws) -> None:
    """Set each column's width to fit its longest value (capped)."""
    for column_cells in ws.columns:
        longest = 0
        letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            if cell.value is not None:
                longest = max(longest, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(longest + 2, MAX_COL_WIDTH)


def build_books_sheet(wb: Workbook, books: list[dict]) -> None:
    """Sheet 1: every book, styled header, frozen header, auto-fit widths."""
    ws = wb.active
    ws.title = "Books"

    ws.append(COLUMN_LABELS)
    style_header_row(ws, row=1, columns=range(1, len(COLUMN_LABELS) + 1))

    for book in books:
        ws.append([book["title"], book["price"], book["rating"], book["availability"]])

    # Price as currency; center the rating column.
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=2).number_format = CURRENCY_FORMAT
        ws.cell(row=row, column=3).alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"  # keep the header visible while scrolling
    autofit_columns(ws)


def build_summary_sheet(wb: Workbook, books: list[dict]) -> None:
    """Sheet 2: totals, price stats, rating breakdown and a bar chart."""
    ws = wb.create_sheet("Summary")

    prices = [b["price"] for b in books if b["price"] > 0]
    total = len(books)
    avg_price = sum(prices) / len(prices) if prices else 0.0
    min_price = min(prices) if prices else 0.0
    max_price = max(prices) if prices else 0.0

    ws["A1"] = "Books Report - Summary"
    ws["A1"].font = Font(bold=True, size=14)

    stats = [
        ("Total books", total, None),
        ("Average price (GBP)", round(avg_price, 2), CURRENCY_FORMAT),
        ("Min price (GBP)", min_price, CURRENCY_FORMAT),
        ("Max price (GBP)", max_price, CURRENCY_FORMAT),
    ]
    row = 3
    for label, value, fmt in stats:
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        cell = ws.cell(row=row, column=2, value=value)
        if fmt:
            cell.number_format = fmt
        row += 1

    # Rating breakdown table.
    counts = {star: 0 for star in range(1, 6)}
    for book in books:
        if book["rating"] in counts:
            counts[book["rating"]] += 1

    header_row = row + 1  # one blank line before the table
    ws.cell(row=header_row, column=1, value="Rating (stars)")
    ws.cell(row=header_row, column=2, value="Number of books")
    style_header_row(ws, row=header_row, columns=range(1, 3))

    first_data = header_row + 1
    for offset, star in enumerate(range(1, 6)):
        r = first_data + offset
        ws.cell(row=r, column=1, value=star).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=counts[star])
    last_data = first_data + 4

    # Bar chart of books per rating.
    chart = BarChart()
    chart.type = "col"
    chart.title = "Number of books by rating"
    chart.x_axis.title = "Rating (stars)"
    chart.y_axis.title = "Number of books"
    chart.legend = None
    data = Reference(ws, min_col=2, min_row=header_row, max_row=last_data)
    categories = Reference(ws, min_col=1, min_row=first_data, max_row=last_data)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.height = 8
    chart.width = 15
    ws.add_chart(chart, "D3")

    autofit_columns(ws)


# --- Entry point ------------------------------------------------------------
def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    print("Scraping http://books.toscrape.com ...")
    with requests.Session() as session:
        try:
            books, pages = scrape(session)
        except requests.RequestException as exc:
            print(f"Network error: {exc}")
            return 1

    wb = Workbook()
    build_books_sheet(wb, books)
    build_summary_sheet(wb, books)
    wb.save(OUTPUT_FILE)

    print("-" * 40)
    print("Report")
    print(f"  Books collected: {len(books)}")
    print(f"  Pages visited:   {pages}")
    print(f"  Saved to:        {OUTPUT_FILE.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""
Books to Scrape - Python web scraper
Scrapes every book on https://books.toscrape.com (title, price, rating,
stock, category-free product URL) and exports a clean, formatted Excel file
plus a CSV.

Usage:
    pip install -r requirements.txt
    python scraper.py
"""

import time
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE_URL = "https://books.toscrape.com/"
START_URL = urljoin(BASE_URL, "catalogue/page-1.html")
HEADERS = {"User-Agent": "Mozilla/5.0 (book-scraper portfolio demo)"}
DELAY_SECONDS = 0.5          # be polite: wait between requests
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
MIN_RATING = 1   # 4 yaparsan sadece 4-5 yıldızlıları kaydeder


def fetch(session, url, retries=3):
    """Download a page and return its HTML. Retries on network errors."""
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, headers=HEADERS, timeout=15)
            response.raise_for_status()
            response.encoding = "utf-8"
            return response.text
        except requests.RequestException as error:
            print(f"  ! {url} failed ({error}), attempt {attempt}/{retries}")
            time.sleep(2 * attempt)
    raise RuntimeError(f"Could not download {url}")


def parse_books(html, page_url):
    """Extract all books on one listing page. Returns (books, next_page_url)."""
    soup = BeautifulSoup(html, "html.parser")
    books = []

    for card in soup.select("article.product_pod"):
        link = card.h3.a
        price_text = card.select_one("p.price_color").get_text(strip=True)
        rating_word = card.select_one("p.star-rating")["class"][1]

        books.append({
            "Title": link["title"],
            "Price (GBP)": float(price_text.replace("£", "").replace("Â", "")),
            "Rating (1-5)": RATING_WORDS.get(rating_word),
            "In Stock": "In stock" in card.select_one("p.availability").get_text(),
            "URL": urljoin(page_url, link["href"]),
        })

    next_link = soup.select_one("li.next a")
    next_url = urljoin(page_url, next_link["href"]) if next_link else None
    return books, next_url


def scrape_all():
    """Follow the 'next' button until the last page."""
    all_books = []
    url = START_URL
    page = 1
    with requests.Session() as session:
        while url:
            print(f"Page {page}: {url}")
            books, url = parse_books(fetch(session, url), url)
            all_books.extend(books)
            page += 1
            if url:
                time.sleep(DELAY_SECONDS)
    return all_books


def save_excel(df, path):
    """Write a formatted Excel file: bold header, frozen row, sized columns."""
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Books")
        sheet = writer.sheets["Books"]
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        widths = {"A": 60, "B": 12, "C": 13, "D": 10, "E": 70}
        for column, width in widths.items():
            sheet.column_dimensions[column].width = width
        for cell in sheet[1]:
            cell.font = cell.font.copy(bold=True)
        for cell in sheet["B"][1:]:
            cell.number_format = "£#,##0.00"


def main():
    started = time.time()
    books = scrape_all()

    df = pd.DataFrame(books).drop_duplicates(subset="URL")
    df = df[df["Rating (1-5)"] >= MIN_RATING]
    df = df.sort_values(["Rating (1-5)", "Price (GBP)"], ascending=[False, True])

    df.to_csv("books.csv", index=False, encoding="utf-8-sig")
    save_excel(df, "books.xlsx")

    print(f"\nDone: {len(df)} books in {time.time() - started:.0f}s")
    print("Saved books.xlsx and books.csv")
    print(f"Average price: £{df['Price (GBP)'].mean():.2f}")


if __name__ == "__main__":
    main()

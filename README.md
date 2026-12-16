# Book Scraper – Python Web Scraping Demo

Scrapes all 1,000 books from [books.toscrape.com](https://books.toscrape.com) and exports them to a clean, ready-to-use Excel file.

## What it does
- Walks through every catalogue page automatically (pagination)
- Extracts **title, price, star rating, stock status and product URL**
- Cleans the data (prices as numbers, ratings as 1–5, duplicates removed)
- Exports a formatted **Excel** file (bold header, filters, frozen top row) and a **CSV**
- Polite scraping: delay between requests, retries on network errors
- Configurable filters (e.g. `MIN_RATING = 4` to keep only 4–5 star books)

## Tech
Python · requests · BeautifulSoup · pandas · openpyxl

## Run it
```bash
pip install -r requirements.txt
python scraper.py
```
Output: `books.xlsx` and `books.csv` in the same folder.

## Adapting it
The same structure works for product listings, directories, job boards or price monitoring: change the start URL and the CSS selectors in `parse_books()`.

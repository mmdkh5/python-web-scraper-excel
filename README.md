# Books catalogue scraper → Excel

![Results](cover.png)

A Python scraper that extracts the full catalogue of [books.toscrape.com](https://books.toscrape.com), a public site built for scraping practice, into a clean Excel workbook and CSV.

## What it does
- Walks all 50 categories and follows pagination on each one
- Extracts title, category, price, star rating, stock status and product URL
- **Validates the record count** against the total the site reports, per category and overall, and fails loudly if anything is missing
- Retries failed requests and waits between requests (polite rate limiting)
- Writes `books.xlsx` (styled data sheet with filters + per-category summary with a chart) and `books.csv`

Result: **1,000 of 1,000 records** captured.

## Run it
```bash
pip install -r requirements.txt
python scrape_books.py
```

`make_cover.py` renders the summary image above from `books.csv`.

## Stack
Python · requests · BeautifulSoup · openpyxl · matplotlib

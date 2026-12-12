"""Scrape every book from books.toscrape.com (a public practice site for scraping)
into a clean Excel workbook, with pagination handling and record-count validation.

Usage:  python scrape_books.py            -> writes books.xlsx and books.csv
"""
import csv
import re
import time
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
DELAY = 0.3  # polite pause between requests

session = requests.Session()
session.headers["User-Agent"] = "portfolio-scraper/1.0"


def get(url):
    for attempt in range(3):
        try:
            r = session.get(url, timeout=20)
            r.raise_for_status()
            r.encoding = "utf-8"
            time.sleep(DELAY)
            return BeautifulSoup(r.text, "html.parser")
        except requests.RequestException:
            if attempt == 2:
                raise
            time.sleep(2 * (attempt + 1))


def categories():
    soup = get(BASE)
    for a in soup.select("div.side_categories ul li ul li a"):
        yield a.get_text(strip=True), urljoin(BASE, a["href"])


def expected_total(soup):
    m = re.search(r"(\d+)\s+results", soup.select_one("form.form-horizontal").get_text())
    return int(m.group(1)) if m else None


def scrape_category(name, url):
    rows, first, page = [], None, url
    while page:
        soup = get(page)
        first = first or soup
        for art in soup.select("article.product_pod"):
            a = art.select_one("h3 a")
            rows.append({
                "Title": a["title"],
                "Category": name,
                "Price (GBP)": float(art.select_one(".price_color").get_text().replace("£", "").replace("Â", "")),
                "Rating": RATINGS[art.select_one("p.star-rating")["class"][1]],
                "In stock": "In stock" in art.select_one(".availability").get_text(),
                "URL": urljoin(page, a["href"]),
            })
        nxt = soup.select_one("li.next a")
        page = urljoin(page, nxt["href"]) if nxt else None
    expected = expected_total(first)
    if expected is not None and expected != len(rows):
        raise RuntimeError(f"{name}: expected {expected}, got {len(rows)}")
    return rows


def write_excel(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Books"
    head = list(rows[0])
    ws.append(head)
    for r in rows:
        ws.append([r[h] for h in head])
    fill = PatternFill("solid", fgColor="13242E")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
    for i, w in enumerate([55, 20, 12, 8, 10, 70], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Summary sheet: count and average price per category
    s = wb.create_sheet("Summary")
    s.append(["Category", "Books", "Avg price (GBP)", "Avg rating"])
    cats = {}
    for r in rows:
        cats.setdefault(r["Category"], []).append(r)
    for name, items in sorted(cats.items(), key=lambda kv: -len(kv[1])):
        s.append([name, len(items),
                  round(sum(i["Price (GBP)"] for i in items) / len(items), 2),
                  round(sum(i["Rating"] for i in items) / len(items), 2)])
    for c in s[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
    s.column_dimensions["A"].width = 24
    chart = BarChart()
    chart.title = "Books per category (top 10)"
    chart.add_data(Reference(s, min_col=2, min_row=1, max_row=11), titles_from_data=True)
    chart.set_categories(Reference(s, min_col=1, min_row=2, max_row=11))
    chart.width, chart.height = 22, 10
    s.add_chart(chart, "F2")
    wb.save(path)
    return cats


def main():
    total_expected = expected_total(get(BASE + "catalogue/page-1.html"))
    rows = []
    for name, url in categories():
        got = scrape_category(name, url)
        print(f"{name:<22} {len(got):>4}")
        rows.extend(got)
    print(f"\nScraped {len(rows)} books; site reports {total_expected}.")
    assert len(rows) == total_expected, "Record count does not match the site total"

    with open("books.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)
    write_excel(rows, "books.xlsx")
    print("Wrote books.xlsx and books.csv")


if __name__ == "__main__":
    main()

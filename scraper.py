"""
Web Scraper to Excel
--------------------
Collects every product from a multi-page catalog (name, price, rating,
stock, link), follows the "next" pages automatically and saves a clean
Excel file plus a CSV.

Built to be polite and robust:
- checks robots.txt before scraping
- waits between requests so it never hammers the site
- retries failed requests with increasing delays
- skips a broken product instead of stopping the whole run

Demo target: https://books.toscrape.com (a site made for scraping practice).

Usage:
    python scraper.py
    python scraper.py --max-pages 5 -o books.xlsx
"""

import argparse
import csv
import time
from urllib.parse import urljoin
from urllib.robotparser import RobotFileParser

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

START_URL = "https://books.toscrape.com/catalogue/page-1.html"
HEADERS = {"User-Agent": "Mozilla/5.0 (portfolio scraper; contact via GitHub)"}
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}


def allowed_by_robots(url):
    """Respect the site's robots.txt rules."""
    robots = RobotFileParser(urljoin(url, "/robots.txt"))
    try:
        robots.read()
    except Exception:
        return True  # no robots.txt reachable: nothing forbids it
    return robots.can_fetch(HEADERS["User-Agent"], url)


def fetch(session, url, retries=3):
    """GET a page, retrying with a growing wait (1s, 2s, 4s) on failure."""
    for attempt in range(retries):
        try:
            response = session.get(url, headers=HEADERS, timeout=15)
            response.raise_for_status()
            response.encoding = "utf-8"
            return response.text
        except requests.RequestException as exc:
            wait = 2 ** attempt
            print(f"  retry {attempt + 1}/{retries} in {wait}s ({exc})")
            time.sleep(wait)
    raise RuntimeError(f"could not load {url}")


def parse_page(html, page_url):
    """Extract every product card on one catalog page, plus the next page URL."""
    soup = BeautifulSoup(html, "html.parser")
    products = []
    for card in soup.select("article.product_pod"):
        try:
            link = card.select_one("h3 a")
            price_text = card.select_one(".price_color").get_text(strip=True)
            rating_class = card.select_one("p.star-rating")["class"]
            products.append({
                "title": link["title"].strip(),
                "price": float("".join(c for c in price_text if c.isdigit() or c == ".")),
                "rating": next((RATINGS[c] for c in rating_class if c in RATINGS), None),
                "in_stock": "In stock" in card.select_one(".availability").get_text(),
                "url": urljoin(page_url, link["href"]),
            })
        except (AttributeError, KeyError, TypeError, ValueError) as exc:
            print(f"  skipped a product card ({exc})")

    next_link = soup.select_one("li.next a")
    next_url = urljoin(page_url, next_link["href"]) if next_link else None
    return products, next_url


def save_csv(rows, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)


def save_excel(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    headers = ["Title", "Price (£)", "Rating (1-5)", "In Stock", "URL"]
    ws.append(headers)
    for r in rows:
        ws.append([r["title"], r["price"], r["rating"], "Yes" if r["in_stock"] else "No", r["url"]])

    fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    for cell in ws["B"][1:]:
        cell.number_format = "#,##0.00"
    for col, width in zip("ABCDE", (60, 12, 13, 10, 70)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    summary = wb.create_sheet("Summary")
    prices = [r["price"] for r in rows]
    summary.append(["Metric", "Value"])
    for item in [("Products collected", len(rows)),
                 ("Average price (£)", round(sum(prices) / len(prices), 2)),
                 ("Cheapest (£)", min(prices)),
                 ("Most expensive (£)", max(prices)),
                 ("5-star products", sum(r["rating"] == 5 for r in rows))]:
        summary.append(list(item))
    for cell in summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
    summary.column_dimensions["A"].width = 22
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Scrape a product catalog into Excel.")
    parser.add_argument("--start", default=START_URL, help="First catalog page")
    parser.add_argument("--max-pages", type=int, default=50, help="Stop after this many pages")
    parser.add_argument("--delay", type=float, default=1.0, help="Seconds to wait between pages")
    parser.add_argument("-o", "--output", default="products.xlsx")
    args = parser.parse_args()

    if not allowed_by_robots(args.start):
        raise SystemExit("robots.txt does not allow scraping this page. Stopping.")

    session = requests.Session()
    url, page, rows = args.start, 0, []
    while url and page < args.max_pages:
        page += 1
        print(f"Page {page}: {url}")
        products, url = parse_page(fetch(session, url), url)
        rows.extend(products)
        print(f"  {len(products)} products (total {len(rows)})")
        if url:
            time.sleep(args.delay)

    if not rows:
        raise SystemExit("No products found.")
    save_excel(rows, args.output)
    save_csv(rows, args.output.rsplit(".", 1)[0] + ".csv")
    print(f"\nDone: {len(rows)} products from {page} pages -> {args.output}")


if __name__ == "__main__":
    main()

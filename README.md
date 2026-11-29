# Web Scraper to Excel

Need data from a website in a spreadsheet? This Python scraper walks through every page of a product catalog, collects **name, price, rating, stock and link** for each item, and delivers a clean **Excel file plus a CSV**.

The demo target is [books.toscrape.com](https://books.toscrape.com), a site built for scraping practice.

## Built to be polite and reliable

| Feature | Why it matters |
|---|---|
| Checks `robots.txt` first | Respects the site's rules before collecting anything |
| Waits between pages (`--delay`) | Never overloads the website |
| Retries with increasing waits (1s, 2s, 4s) | A slow or flaky connection doesn't kill the run |
| Follows the "next" button automatically | Works for 1 page or 50 pages without changes |
| Skips a broken product card and logs it | One bad item never stops the whole job |
| Excel with filters, frozen header and a Summary sheet | Ready to use, not just raw data |

Example run:

```
Page 1: https://books.toscrape.com/catalogue/page-1.html
  20 products (total 20)
Page 2: https://books.toscrape.com/catalogue/page-2.html
  20 products (total 40)
...
Done: 1000 products from 50 pages -> products.xlsx
```

## Output

- `products.xlsx`, sheet **Products**: title, price, rating (1–5), in stock, URL, with auto-filter on every column
- `products.xlsx`, sheet **Summary**: products collected, average / min / max price, number of 5-star items
- `products.csv`: the same data, UTF-8, opens correctly in Excel

## Quick start

```bash
pip install -r requirements.txt

python scraper.py                      # whole catalog
python scraper.py --max-pages 3        # quick test
python scraper.py --delay 2 -o books.xlsx
```

## Adapting it to another website

All the site-specific parts are CSS selectors inside `parse_page()`: the product card (`article.product_pod`), its fields and the "next" link (`li.next a`). Pointing the scraper at a new site usually means changing those selectors and the fields you want.

Sites that build their content with JavaScript, need a login or block bots need a different approach (a headless browser such as Playwright, or the site's API). Always check a site's terms of use before scraping it.

## Tech

Python · requests · BeautifulSoup · openpyxl

---

**Need data collected from a website?** I build custom scrapers that deliver clean spreadsheets, one-off or on a schedule. Feel free to reach out.

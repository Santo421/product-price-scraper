# Product Price Scraper

Collect product data (titles, prices, ratings, stock, links) from many pages of a website and get it in a clean Excel or CSV file automatically. No copy-pasting.

Demo target: [books.toscrape.com](https://books.toscrape.com), a sandbox site made for practicing web scraping.

![Scraped products in Excel](docs/scraper-preview.png)

## What it does

- Follows the **"next page" links** through as many pages as you want, or all of them
- Extracts **title, price, star rating, availability and product link**
- With `--details`, it also visits each product page for **category, exact stock count and UPC**
- **Filters** by maximum price and minimum rating, and sorts the best-rated, cheapest products first
- Exports to **Excel**, with styled headers, clickable links, a price format, filters and a Summary sheet, or to **CSV**
- **Polite and reliable:** waits between requests, retries temporary errors (timeouts, 429, 5xx) and removes duplicates

## Quick start

```bash
pip install -r requirements.txt
python scraper.py                                   # first 3 pages -> products.xlsx
python scraper.py --pages 10 --details              # more pages + product details
python scraper.py --max-price 20 --min-rating 4 -o deals.xlsx
python scraper.py --pages 0 -o all_products.csv     # every page, CSV
```

Example output:

```
Scraping https://books.toscrape.com/catalogue/page-1.html
  page 1: 20 products (total 20)
  page 2: 20 products (total 40)

Done: 40 products saved to products.xlsx
```

| title | price | rating | in_stock | category | stock_count |
|---|---|---|---|---|---|
| Sophie's World | £15.94 | 5 | True | Philosophy | 18 |
| Set Me Free | £17.46 | 5 | True | Young Adult | 19 |
| The Four Agreements | £17.66 | 5 | True | Spirituality | 18 |

## Options

| Flag | Meaning | Default |
|---|---|---|
| `--pages N` | Pages to scrape (`0` = all) | 3 |
| `--details` | Visit each product page for extra fields | off |
| `--max-price X` | Keep products priced ≤ X | none |
| `--min-rating N` | Keep products rated ≥ N (1–5) | none |
| `--delay S` | Seconds between requests | 1.0 |
| `-o FILE` | Output `.xlsx` or `.csv` | `products.xlsx` |

## Adapting it to another site

All site-specific parts are CSS selectors in `parse_listing()` and `parse_details()` (for example `article.product_pod`, `.price_color`, `li.next a`). To point it at a new site, change `START_URL` and those selectors. The pagination, retries, filtering and Excel export stay the same.

## Scraping responsibly

Only scrape sites where it's allowed. Check the site's terms of service and `robots.txt`, keep the delay between requests, and don't collect personal data.

## Tech

Python 3.10+, requests, BeautifulSoup, pandas, openpyxl.

---

*Need data pulled from a website into a spreadsheet? I build custom Python scrapers and automations.*

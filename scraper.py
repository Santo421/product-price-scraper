"""
Product Price Scraper
---------------------
Collects product listings (title, price, rating, stock, link) across
multiple pages and exports them to a formatted Excel or CSV file.

Demo target: https://books.toscrape.com, a sandbox site built for
scraping practice.

Usage:
    python scraper.py                          # first 3 pages -> products.xlsx
    python scraper.py --pages 10 --details     # also visit each product page
    python scraper.py --max-price 20 --min-rating 4 -o deals.xlsx
    python scraper.py --pages 0 -o all.csv     # every page, CSV output
"""

import argparse
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

START_URL = "https://books.toscrape.com/catalogue/page-1.html"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; product-price-scraper/1.0)"}


def make_session() -> requests.Session:
    """HTTP session that retries temporary failures (timeouts, 429, 5xx)."""
    session = requests.Session()
    retry = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.mount("http://", HTTPAdapter(max_retries=retry))
    session.headers.update(HEADERS)
    return session


def get_soup(session: requests.Session, url: str) -> BeautifulSoup:
    resp = session.get(url, timeout=20)
    resp.raise_for_status()
    resp.encoding = "utf-8"
    return BeautifulSoup(resp.text, "html.parser")


def parse_price(text: str) -> float | None:
    match = re.search(r"[\d.,]+", text)
    return float(match.group().replace(",", "")) if match else None


def parse_listing(soup: BeautifulSoup, page_url: str) -> list[dict]:
    products = []
    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        rating_tag = card.select_one("p.star-rating")
        rating_word = next((c for c in rating_tag["class"] if c in RATINGS), None) if rating_tag else None
        products.append(
            {
                "title": link["title"].strip(),
                "price": parse_price(card.select_one(".price_color").get_text()),
                "rating": RATINGS.get(rating_word),
                "in_stock": "in stock" in card.select_one(".availability").get_text().lower(),
                "url": urljoin(page_url, link["href"]),
            }
        )
    return products


def parse_details(soup: BeautifulSoup) -> dict:
    """Extra fields from a single product page."""
    table = {row.th.get_text(strip=True): row.td.get_text(strip=True) for row in soup.select("table tr")}
    stock = re.search(r"\((\d+) available\)", table.get("Availability", ""))
    crumbs = soup.select("ul.breadcrumb li a")
    return {
        "category": crumbs[-1].get_text(strip=True) if len(crumbs) >= 3 else None,
        "stock_count": int(stock.group(1)) if stock else 0,
        "upc": table.get("UPC"),
    }


def scrape(max_pages: int, details: bool, delay: float) -> list[dict]:
    session = make_session()
    url, page, results = START_URL, 0, []
    while url and (max_pages == 0 or page < max_pages):
        page += 1
        try:
            soup = get_soup(session, url)
        except requests.RequestException as exc:
            print(f"  page {page}: FAILED ({exc}), stopping")
            break
        items = parse_listing(soup, url)
        if details:
            for item in items:
                time.sleep(delay)
                try:
                    item.update(parse_details(get_soup(session, item["url"])))
                except requests.RequestException as exc:
                    print(f"    detail failed for {item['title'][:40]}: {exc}")
        results.extend(items)
        print(f"  page {page}: {len(items)} products (total {len(results)})")
        next_link = soup.select_one("li.next a")
        url = urljoin(url, next_link["href"]) if next_link else None
        if url:
            time.sleep(delay)  # be polite to the server
    return results


def style_sheet(ws) -> None:
    headers = [c.value for c in ws[1]]
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    for idx, name in enumerate(headers, start=1):
        letter = get_column_letter(idx)
        width = max(len(str(name)), *(len(str(c.value or "")) for c in ws[letter])) + 3
        ws.column_dimensions[letter].width = min(width, 50)
        if name == "price":
            for cell in ws[letter][1:]:
                cell.number_format = '"£"#,##0.00'
        if name == "url":
            for cell in ws[letter][1:]:
                if cell.value:
                    cell.hyperlink = cell.value
                    cell.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def save(df: pd.DataFrame, out: Path) -> None:
    if out.suffix.lower() == ".csv":
        df.to_csv(out, index=False, encoding="utf-8-sig")  # utf-8-sig opens cleanly in Excel
        return
    summary = pd.DataFrame(
        {
            "metric": ["Scraped at", "Products", "Average price", "Cheapest", "Most expensive", "In stock"],
            "value": [
                datetime.now().strftime("%Y-%m-%d %H:%M"),
                len(df),
                f"£{df['price'].mean():,.2f}" if len(df) else "-",
                f"£{df['price'].min():,.2f}" if len(df) else "-",
                f"£{df['price'].max():,.2f}" if len(df) else "-",
                int(df["in_stock"].sum()),
            ],
        }
    )
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Products", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for ws in writer.book.worksheets:
            style_sheet(ws)


def main() -> int:
    p = argparse.ArgumentParser(description="Scrape product listings to Excel/CSV.")
    p.add_argument("--pages", type=int, default=3, help="pages to scrape (0 = all)")
    p.add_argument("--details", action="store_true", help="visit each product page for category/stock/UPC")
    p.add_argument("--max-price", type=float, help="keep products at or below this price")
    p.add_argument("--min-rating", type=int, choices=range(1, 6), help="keep products rated at least this")
    p.add_argument("--delay", type=float, default=1.0, help="seconds between requests (default 1)")
    p.add_argument("-o", "--output", type=Path, default=Path("products.xlsx"))
    args = p.parse_args()

    print(f"Scraping {START_URL}")
    rows = scrape(args.pages, args.details, args.delay)
    if not rows:
        print("Nothing scraped.")
        return 1

    df = pd.DataFrame(rows).drop_duplicates(subset="url")
    if args.max_price is not None:
        df = df[df["price"] <= args.max_price]
    if args.min_rating is not None:
        df = df[df["rating"] >= args.min_rating]
    df = df.sort_values(["rating", "price"], ascending=[False, True]).reset_index(drop=True)

    save(df, args.output)
    print(f"\nDone: {len(df)} products saved to {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

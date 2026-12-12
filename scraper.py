"""
PriceScout: a web scraper that collects product prices into Excel and CSV
and reports what changed since the last run.

Target: https://books.toscrape.com, a public sandbox site made for scraping
practice. The same structure (list pages -> product cards -> pagination)
fits most online stores; only the CSS selectors in SELECTORS change.

Usage:
    pip install -r requirements.txt
    python scraper.py                  # all pages
    python scraper.py --pages 3        # first 3 pages only
    python scraper.py --details        # also open each product for category and UPC
    python scraper.py --out results    # output folder
"""
import argparse
import csv
import json
import logging
import random
import time
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

START_URL = "https://books.toscrape.com/catalogue/page-1.html"
HEADERS = {"User-Agent": "PriceScout/1.0 (+portfolio demo)"}
SELECTORS = {
    "card": "article.product_pod",
    "title": "h3 a",
    "price": "p.price_color",
    "stock": "p.instock.availability",
    "rating": "p.star-rating",
    "next": "li.next a",
    "category": "ul.breadcrumb li:nth-of-type(3) a",
    "upc": "table.table tr:nth-of-type(1) td",
}
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
log = logging.getLogger("pricescout")


@dataclass
class Product:
    title: str
    price: float
    currency: str
    rating: int
    in_stock: bool
    url: str
    category: str = ""
    upc: str = ""


class Fetcher:
    """requests.Session with retries, backoff and a polite delay."""

    def __init__(self, delay=(0.5, 1.2), retries=3, timeout=15):
        self.s = requests.Session()
        self.s.headers.update(HEADERS)
        self.delay, self.retries, self.timeout = delay, retries, timeout

    def get(self, url: str) -> BeautifulSoup:
        for attempt in range(1, self.retries + 1):
            try:
                r = self.s.get(url, timeout=self.timeout)
                r.raise_for_status()
                r.encoding = "utf-8"
                time.sleep(random.uniform(*self.delay))
                return BeautifulSoup(r.text, "html.parser")
            except requests.RequestException as e:
                wait = 2 ** attempt
                log.warning("%s (attempt %d/%d), retrying in %ds", e, attempt, self.retries, wait)
                time.sleep(wait)
        raise RuntimeError(f"Failed to load {url}")


def parse_price(text: str) -> tuple[float, str]:
    text = text.strip()
    symbol = "".join(c for c in text if not (c.isdigit() or c in ".,"))
    number = "".join(c for c in text if c.isdigit() or c == ".")
    return float(number), {"£": "GBP", "$": "USD", "€": "EUR"}.get(symbol.strip()[-1:], symbol.strip())


def parse_list(soup: BeautifulSoup, page_url: str) -> list[Product]:
    items = []
    for card in soup.select(SELECTORS["card"]):
        a = card.select_one(SELECTORS["title"])
        price, cur = parse_price(card.select_one(SELECTORS["price"]).get_text())
        stars = next((RATINGS[c] for c in card.select_one(SELECTORS["rating"])["class"]
                      if c in RATINGS), 0)
        stock = card.select_one(SELECTORS["stock"])
        items.append(Product(
            title=a.get("title") or a.get_text(strip=True),
            price=price, currency=cur, rating=stars,
            in_stock=bool(stock and "In stock" in stock.get_text()),
            url=urljoin(page_url, a["href"])))
    return items


def add_details(f: Fetcher, p: Product) -> None:
    soup = f.get(p.url)
    cat = soup.select_one(SELECTORS["category"])
    upc = soup.select_one(SELECTORS["upc"])
    p.category = cat.get_text(strip=True) if cat else ""
    p.upc = upc.get_text(strip=True) if upc else ""


def crawl(max_pages: int | None, details: bool, fetcher: Fetcher | None = None) -> list[Product]:
    f = fetcher or Fetcher()
    url, page, out = START_URL, 0, []
    while url and (max_pages is None or page < max_pages):
        page += 1
        soup = f.get(url)
        items = parse_list(soup, url)
        log.info("page %d: %d products", page, len(items))
        if details:
            for p in items:
                add_details(f, p)
        out.extend(items)
        nxt = soup.select_one(SELECTORS["next"])
        url = urljoin(url, nxt["href"]) if nxt else None
    return out


def compare(products: list[Product], snapshot: Path) -> list[dict]:
    """Price changes vs the previous run, keyed by product URL."""
    old = json.loads(snapshot.read_text()) if snapshot.exists() else {}
    changes = []
    for p in products:
        before = old.get(p.url)
        if before is not None and abs(before - p.price) > 0.001:
            changes.append({"title": p.title, "old": before, "new": p.price,
                            "change_%": round((p.price - before) / before * 100, 1),
                            "url": p.url})
    snapshot.write_text(json.dumps({p.url: p.price for p in products}, indent=0))
    return changes


def save_csv(products: list[Product], path: Path) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(asdict(products[0]).keys()))
        w.writeheader()
        w.writerows(asdict(p) for p in products)


def save_xlsx(products: list[Product], changes: list[dict], path: Path) -> None:
    wb = Workbook()
    head_fill, head_font = PatternFill("solid", fgColor="1F4E79"), Font(color="FFFFFF", bold=True)

    def sheet(ws, rows, headers, widths):
        ws.append(headers)
        for c in ws[1]:
            c.fill, c.font = head_fill, head_font
        for r in rows:
            ws.append(r)
        for i, wdt in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = wdt
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "Products"
    sheet(ws, [[p.title, p.category, p.price, p.currency, p.rating,
                "Yes" if p.in_stock else "No", p.upc, p.url] for p in products],
          ["Title", "Category", "Price", "Currency", "Rating", "In stock", "UPC", "URL"],
          [48, 18, 10, 10, 8, 10, 18, 60])
    for c in ws["C"][1:]:
        c.number_format = "0.00"

    sm = wb.create_sheet("Summary")
    prices = [p.price for p in products]
    rows = [["Scraped at", datetime.now().strftime("%Y-%m-%d %H:%M")],
            ["Products", len(products)],
            ["Average price", round(sum(prices) / len(prices), 2)],
            ["Cheapest", min(prices)], ["Most expensive", max(prices)],
            ["In stock", sum(p.in_stock for p in products)],
            ["Price changes since last run", len(changes)]]
    for r in rows:
        sm.append(r)
    sm.column_dimensions["A"].width, sm.column_dimensions["B"].width = 30, 20
    for c in sm["A"]:
        c.font = Font(bold=True)

    ch = wb.create_sheet("Price changes")
    sheet(ch, [[c["title"], c["old"], c["new"], c["change_%"], c["url"]] for c in changes],
          ["Title", "Old price", "New price", "Change %", "URL"], [48, 12, 12, 10, 60])
    for row in ch.iter_rows(min_row=2):
        row[3].font = Font(color="C00000" if row[3].value > 0 else "008000", bold=True)
        row[3].alignment = Alignment(horizontal="right")
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description="Scrape product prices to Excel/CSV.")
    ap.add_argument("--pages", type=int, help="max number of list pages")
    ap.add_argument("--details", action="store_true", help="open each product page")
    ap.add_argument("--out", default="results", help="output folder")
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s")

    out = Path(args.out)
    out.mkdir(exist_ok=True)
    products = crawl(args.pages, args.details)
    if not products:
        raise SystemExit("No products found: check the selectors.")
    changes = compare(products, out / "last_prices.json")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    save_csv(products, out / f"products_{stamp}.csv")
    save_xlsx(products, changes, out / f"products_{stamp}.xlsx")
    log.info("Saved %d products, %d price changes -> %s", len(products), len(changes), out)


if __name__ == "__main__":
    main()

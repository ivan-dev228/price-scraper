# PriceScout: product price scraper → Excel / CSV

Collects every product from an online catalogue, follows pagination, and saves a formatted Excel report plus a CSV. On each run it compares prices with the previous run and lists what went up or down.

Demo target: [books.toscrape.com](https://books.toscrape.com), a public sandbox site built for scraping practice. Adapting it to another store usually means changing only the CSS selectors in `SELECTORS`.

## Features
- Crawls all list pages (or `--pages N`)
- Title, price, currency, rating, stock status, URL; with `--details` also category and UPC
- Excel report with three sheets: Products (filters, frozen header), Summary, Price changes (red up, green down)
- CSV export (UTF-8, opens correctly in Excel)
- Price tracking between runs
- Polite scraping: delay between requests, retries with backoff, custom User-Agent

## Run
```
pip install -r requirements.txt
python scraper.py --pages 5 --details
```
Results go to `results/`. Schedule it daily with cron or Windows Task Scheduler to track prices.

Portfolio project.

# Polite Web Scraper to CSV and Excel (demo)

Collects product title, price, rating, stock status, and URL from books.toscrape.com, a public sandbox built for scraping practice, and exports to CSV and Excel.

## Features
- Reads robots.txt once and checks every page against it. Does not crawl if robots.txt is blocked or the server is failing
- Configurable delay between requests (minimum 1 second), raised automatically to the site's Crawl-delay
- Stops cleanly on any non-200 response or network error and keeps the rows already collected (also on Ctrl+C)
- UTF-8 CSV that opens correctly in Excel, plus .xlsx output

## Run
```
pip install -r requirements.txt
python scraper.py --pages 3 --delay 2 --out books
```

## Adapting for a client
Change `BASE` and the CSS selectors in `parse_page`. Only scrape sites whose terms allow it, and never collect personal data without a legal basis.

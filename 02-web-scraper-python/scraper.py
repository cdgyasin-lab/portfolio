"""
Polite product scraper demo.

Target: https://books.toscrape.com, a sandbox site built for scraping practice.
Output: CSV and Excel with title, price, rating, availability, and product URL.

Usage:
    pip install -r requirements.txt
    python scraper.py --pages 3 --delay 2 --out books
"""
from __future__ import annotations

import argparse
import csv
import time
import urllib.robotparser
from dataclasses import dataclass, asdict
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE = "https://books.toscrape.com/"
USER_AGENT = "PortfolioDemoScraper/1.0 (+https://github.com/cdgyasin-lab/portfolio)"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
TIMEOUT = 20


@dataclass
class Book:
    title: str
    price_gbp: float
    rating: int
    in_stock: bool
    url: str


def load_robots(session: requests.Session) -> urllib.robotparser.RobotFileParser | None:
    """Fetch robots.txt once, following RFC 9309.

    200: parse the rules. 404 and other 4xx: no rules, everything allowed.
    401/403, 5xx or a network error: return None, meaning do not crawl.
    """
    rp = urllib.robotparser.RobotFileParser()
    try:
        resp = session.get(urljoin(BASE, "robots.txt"), timeout=TIMEOUT)
    except requests.RequestException as exc:
        print(f"Could not read robots.txt ({exc}). Not crawling.")
        return None
    if resp.status_code == 200:
        rp.parse(resp.text.splitlines())
    elif resp.status_code in (401, 403) or resp.status_code >= 500:
        print(f"robots.txt returned {resp.status_code}. Not crawling.")
        return None
    else:
        rp.allow_all = True
    return rp


def parse_price(text: str) -> float:
    cleaned = "".join(ch for ch in text if ch.isdigit() or ch == ".")
    return float(cleaned) if cleaned else 0.0


def parse_page(html: str, page_url: str) -> list[Book]:
    soup = BeautifulSoup(html, "html.parser")
    books: list[Book] = []
    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        price = card.select_one(".price_color")
        rating_tag = card.select_one("p.star-rating")
        stock = card.select_one(".availability")
        if not (link and price and rating_tag):
            continue
        rating_word = next((c for c in rating_tag.get("class", []) if c in RATINGS), "")
        books.append(
            Book(
                title=link.get("title", "").strip(),
                price_gbp=parse_price(price.get_text()),
                rating=RATINGS.get(rating_word, 0),
                in_stock="In stock" in (stock.get_text() if stock else ""),
                url=urljoin(page_url, link.get("href", "")),
            )
        )
    return books


def scrape(pages: int, delay: float, session: requests.Session | None = None) -> list[Book]:
    """Collect up to `pages` listing pages. Always returns what was collected so far."""
    session = session or requests.Session()
    session.headers["User-Agent"] = USER_AGENT
    results: list[Book] = []
    rp = load_robots(session)
    if rp is None:
        return results
    crawl_delay = rp.crawl_delay(USER_AGENT)
    if crawl_delay and float(crawl_delay) > delay:
        print(f"robots.txt asks for {crawl_delay}s between requests. Using that.")
        delay = float(crawl_delay)
    try:
        for n in range(1, pages + 1):
            url = urljoin(BASE, f"catalogue/page-{n}.html")
            if not rp.can_fetch(USER_AGENT, url):
                print(f"Skipped by robots.txt: {url}")
                break
            try:
                resp = session.get(url, timeout=TIMEOUT)
            except requests.RequestException as exc:
                print(f"Network error on page {n}: {exc}")
                break
            if resp.status_code == 404:
                print("No more pages.")
                break
            if resp.status_code != 200:
                print(f"Stopped: server returned {resp.status_code} on page {n}.")
                break
            page_books = parse_page(resp.text, url)
            print(f"Page {n}: {len(page_books)} items")
            results.extend(page_books)
            if n < pages:
                time.sleep(delay)
    except KeyboardInterrupt:
        print("Interrupted. Saving what was collected.")
    return results


def save(books: list[Book], out: str) -> None:
    if not books:
        print("Nothing collected, no files written.")
        return
    rows = [asdict(b) for b in books]
    with open(f"{out}.csv", "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(Book.__dataclass_fields__))
        writer.writeheader()
        writer.writerows(rows)
    try:
        import pandas as pd

        pd.DataFrame(rows).to_excel(f"{out}.xlsx", index=False)
        print(f"Saved {len(rows)} rows to {out}.csv and {out}.xlsx")
    except ImportError:
        print(f"Saved {len(rows)} rows to {out}.csv (install pandas and openpyxl for Excel)")


def main() -> None:
    ap = argparse.ArgumentParser(description="Polite scraper demo for books.toscrape.com")
    ap.add_argument("--pages", type=int, default=2, help="number of listing pages (max 50)")
    ap.add_argument("--delay", type=float, default=2.0, help="seconds between requests (min 1)")
    ap.add_argument("--out", default="books", help="output file name without extension")
    args = ap.parse_args()
    pages = max(1, min(args.pages, 50))
    delay = max(1.0, args.delay)
    save(scrape(pages, delay), args.out)


if __name__ == "__main__":
    main()

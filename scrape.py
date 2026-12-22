"""Scrape a product catalogue into a formatted Excel report.

Demo target: https://books.toscrape.com (a site built for scraping practice).
Walks every category, follows pagination, and writes:
  - "Products" sheet: one row per item, filterable, with clickable links
  - "Summary" sheet: count, average / min / max price per category

Usage:
    python scrape.py                     # all categories -> books.xlsx
    python scrape.py --out report.xlsx --delay 0.5 --limit 5
"""

import argparse
import re
import time
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}


def get(session, url, retries=3, delay=1.0):
    """GET with simple retry and backoff, returns parsed HTML."""
    for attempt in range(1, retries + 1):
        try:
            r = session.get(url, timeout=20)
            r.raise_for_status()
            r.encoding = "utf-8"
            return BeautifulSoup(r.text, "html.parser")
        except requests.RequestException as e:
            if attempt == retries:
                raise
            print(f"  retry {attempt} for {url}: {e}")
            time.sleep(delay * attempt * 2)


def categories(session):
    soup = get(session, BASE)
    for a in soup.select("div.side_categories ul li ul li a"):
        yield a.get_text(strip=True), urljoin(BASE, a["href"])


def scrape_category(session, name, url, delay):
    rows = []
    while url:
        soup = get(session, url)
        for card in soup.select("article.product_pod"):
            link = card.h3.a
            price_txt = card.select_one("p.price_color").get_text(strip=True)
            rating_cls = card.select_one("p.star-rating")["class"]
            rating = next((RATINGS[c] for c in rating_cls if c in RATINGS), None)
            rows.append({
                "Title": link["title"],
                "Category": name,
                "Price (GBP)": float(re.sub(r"[^\d.]", "", price_txt)),
                "Rating": rating,
                "In stock": "In stock" in card.select_one("p.availability").get_text(),
                "URL": urljoin(url, link["href"]),
            })
        nxt = soup.select_one("li.next a")
        url = urljoin(url, nxt["href"]) if nxt else None
        time.sleep(delay)
    return rows


def write_excel(rows, path):
    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="1F5F4A")
    header_font = Font(bold=True, color="FFFFFF")

    ws = wb.active
    ws.title = "Products"
    cols = list(rows[0].keys())
    ws.append(cols)
    for r in rows:
        ws.append([r[c] for c in cols])
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        url_cell = row[cols.index("URL")]
        url_cell.hyperlink = url_cell.value
        url_cell.font = Font(color="0563C1", underline="single")
        row[cols.index("Price (GBP)")].number_format = "£#,##0.00"

    # Summary per category, written as formulas so it updates if rows are edited
    ss = wb.create_sheet("Summary")
    ss.append(["Category", "Items", "Avg price", "Min price", "Max price", "Avg rating"])
    last = len(rows) + 1
    cat_rng = f"Products!$B$2:$B${last}"
    price_rng = f"Products!$C$2:$C${last}"
    rate_rng = f"Products!$D$2:$D${last}"
    for i, cat in enumerate(sorted({r["Category"] for r in rows}), start=2):
        ss.append([
            cat,
            f"=COUNTIF({cat_rng},A{i})",
            f"=AVERAGEIF({cat_rng},A{i},{price_rng})",
            f"=MINIFS({price_rng},{cat_rng},A{i})",
            f"=MAXIFS({price_rng},{cat_rng},A{i})",
            f"=AVERAGEIF({cat_rng},A{i},{rate_rng})",
        ])
        for c in "CDE":
            ss[f"{c}{i}"].number_format = "£#,##0.00"
        ss[f"F{i}"].number_format = "0.0"

    for sheet in (ws, ss):
        for cell in sheet[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(vertical="center")
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for idx, col in enumerate(sheet.columns, start=1):
            width = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[get_column_letter(idx)].width = min(max(width + 2, 10), 60)
    ss.column_dimensions["B"].width = 8
    for c in "CDEF":
        ss.column_dimensions[c].width = 12
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", default="books.xlsx")
    ap.add_argument("--delay", type=float, default=0.3, help="seconds between page requests")
    ap.add_argument("--limit", type=int, default=0, help="only the first N categories (0 = all)")
    args = ap.parse_args()

    session = requests.Session()
    session.headers["User-Agent"] = "Mozilla/5.0 (catalogue-report script)"

    rows = []
    cats = list(categories(session))
    if args.limit:
        cats = cats[: args.limit]
    for n, (name, url) in enumerate(cats, start=1):
        got = scrape_category(session, name, url, args.delay)
        rows.extend(got)
        print(f"[{n}/{len(cats)}] {name}: {len(got)} items")

    write_excel(rows, args.out)
    print(f"Saved {len(rows)} rows to {args.out}")


if __name__ == "__main__":
    main()

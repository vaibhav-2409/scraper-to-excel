# Scraper to Excel

Small example of the kind of job I do: pull a product catalogue off a website and hand back a clean Excel file.

It walks every category on [books.toscrape.com](https://books.toscrape.com) (a site made for scraping practice), follows the pagination, and writes `books.xlsx` with two sheets:

- **Products**: 1,000 rows with title, category, price, star rating, stock and a clickable link. Header is frozen and filterable.
- **Summary**: item count, average/min/max price and average rating per category. These are Excel formulas, so they update if you edit or delete rows.

The output from my last run is in the repo: [`books.xlsx`](books.xlsx).

## Run it

```bash
pip install -r requirements.txt
python scrape.py                       # everything -> books.xlsx
python scrape.py --limit 5 --out test.xlsx --delay 0.5
```

It waits between requests (`--delay`), retries failed pages with backoff, and takes about a minute for the whole site.

## Adapting it

For a different site, the parts that change are the CSS selectors in `scrape_category()` and the category list in `categories()`. Pages that load data with JavaScript need Playwright or the site's JSON API instead of `requests`. I check which one a site needs before quoting.

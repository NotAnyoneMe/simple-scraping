# Bookshop.org Kids Books Scraper

A simple Python web scraper that pulls book listings from a Bookshop.org list page and exports the results to an Excel (`.xlsx`) file.

## What it does

The script fetches one or more pages of a Bookshop.org list (by default, *Indie Booksellers' Most Recommended Kids Books 2026*), parses each book card on the page, and collects:

- **Title**
- **Book type** (e.g. Hardcover, Paperback)
- **Regular price**
- **Sale price**
- **Cover image URL**

<img width="1081" height="827" alt="image" src="https://github.com/user-attachments/assets/722efe70-b7c7-498f-b83f-b3b49ecafcba" />


The collected data is then written to a formatted `.xlsx` spreadsheet using `openpyxl`, with a bold header row and auto-sized columns.

## Requirements

- Python 3.8+
- Dependencies:
  ```bash
  pip install requests beautifulsoup4 openpyxl
  ```

## Usage

Run the script directly:

```bash
python main.py
```

By default it scrapes pages `1`, `2`, and `3` of the list and saves the output to `books.xlsx` in the current directory.

To scrape different pages or use it in your own code:

```python
from main import Scrape

scr = Scrape()
books = scr.get_all_books(pages=[1, 2, 3, 4])
scr.to_excel_file(books, filename="kids_books.xlsx")
```

## How it works

1. **`fetch_page(page_num)`** — Requests a single page using Bookshop.org's pagination query params (`new-list-page`, `curated`, `page`), parses the HTML with BeautifulSoup, and extracts each book card's fields using CSS class / attribute selectors.
2. **`get_all_books(pages)`** — Loops over a list of page numbers and aggregates results from `fetch_page`.
3. **`to_excel_file(books, filename)`** — Writes the aggregated book data to an Excel workbook with a styled header row and auto-fit column widths.

## Output

A spreadsheet (`books.xlsx` by default) with one row per book and the following columns:

| Title | Book Type | Regular Price | Sale Price | Cover URL |
|-------|-----------|----------------|------------|-----------|

## Notes & Limitations

- **Selector fragility**: The scraper relies on specific CSS class names (e.g. `mx-auto grid max-w-[1024px] ...`) and `aria-label` attributes from Bookshop.org's current HTML. If the site updates its markup, the selectors in `fetch_page` will need to be updated accordingly.
- **Rate limiting / etiquette**: The script sends one request per page with no delay between requests. For scraping many pages, consider adding a short `time.sleep()` between requests to avoid hammering the server.
- **Error handling**: Each page fetch is wrapped in a try/except block — failed pages are logged and skipped rather than stopping the whole run.
- **Terms of service**: Always check a site's `robots.txt` and terms of service before scraping, and use scraped data responsibly.

## License

This script is provided as-is for personal/educational use.

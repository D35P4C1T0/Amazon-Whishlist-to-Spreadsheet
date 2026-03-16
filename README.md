# Amazon Wishlist to Spreadsheet

Small Python CLI that exports a public Amazon Italy wishlist or shopping list to an Excel `.xlsx` file.

It uses a lightweight default stack:

- `requests` for download
- `beautifulsoup4` for parsing
- `openpyxl` for Excel output

If the list content is not present in the raw HTML, the script can optionally fall back to Playwright.

## Features

- Accepts public `amazon.it` list URLs
- Extracts product name, description, price, and product URL when available
- Normalizes whitespace and Italian-style prices
- Deduplicates repeated products
- Writes a simple Excel workbook without requiring pandas

## Requirements

- Python 3.10+
- A public Amazon Italy list URL

## Install

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

Optional browser fallback:

```bash
.venv/bin/python -m pip install playwright
.venv/bin/python -m playwright install chromium
```

## Usage

Run the CLI directly:

```bash
.venv/bin/python amazon_list_exporter.py "<public-amazon-it-list-url>" --output wishlist.xlsx
```

Or use the helper script:

```bash
./run_export.sh "<public-amazon-it-list-url>" wishlist.xlsx
```

Disable the Playwright fallback:

```bash
.venv/bin/python amazon_list_exporter.py "<public-amazon-it-list-url>" --no-browser-fallback
```

## Output

The generated workbook always includes:

- `name`
- `description`
- `price`

It also includes `url` when a product link is available.

## Tests

```bash
.venv/bin/python -m unittest discover -s tests -v
```

## Notes

- Only public `amazon.it` lists are supported.
- Amazon may change its markup at any time, so selectors may need periodic updates.
- This repository intentionally avoids including real wishlist URLs, exported spreadsheets, or personal data.

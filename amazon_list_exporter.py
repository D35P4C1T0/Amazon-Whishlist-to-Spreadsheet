#!/usr/bin/env python3
"""Export a public Amazon Italy shopping list to an .xlsx file."""

from __future__ import annotations

import argparse
import importlib
import re
import sys
from pathlib import Path
from typing import Iterable
from urllib.parse import urljoin, urlparse


DEFAULT_OUTPUT = "amazon_list.xlsx"
REQUEST_TIMEOUT = 30
USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/132.0.0.0 Safari/537.36"
)

ITEM_CONTAINER_SELECTORS = [
    '[data-itemid]',
    '[data-testid*="item"]',
    '[id^="item_"]',
    '[id^="wl-list-item"]',
    ".g-item-sortable",
    ".a-spacing-none.g-span12",
    ".a-fixed-left-grid",
    ".a-box-group",
]

FIELD_SELECTORS = {
    "name": [
        'a[id*="itemName"]',
        '[data-testid*="item"] h1',
        '[data-testid*="item"] h2',
        '[data-testid*="item"] h3',
        ".a-link-normal .a-text-bold",
        ".a-size-base-plus",
        ".a-size-medium",
        ".a-size-base.a-color-base",
        "img[alt]",
        "a[href*='/dp/']",
        "a[href*='/gp/product/']",
    ],
    "description": [
        'span[id^="item-byline"]',
        '[id^="item-byline"]',
        '[data-testid*="description"]',
        ".a-color-secondary",
        ".a-spacing-top-mini",
    ],
    "price": [
        '[data-testid*="price"]',
        ".a-price .a-offscreen",
        ".a-price-whole",
        ".a-color-price",
        ".price-section",
    ],
    "url": [
        'a[href*="/dp/"]',
        'a[href*="/gp/product/"]',
        "a.a-link-normal",
    ],
}

PRICE_RE = re.compile(
    r"(?P<currency>EUR|€)?\s*(?P<amount>\d{1,3}(?:[.\s]\d{3})*(?:,\d{2})|\d+(?:,\d{2}))\s*(?P<suffix>€|EUR)?",
    re.IGNORECASE,
)

BLOCKED_PAGE_PATTERNS = [
    "lista non disponibile",
    "list is unavailable",
    "non hai l'autorizzazione",
    "you do not have permission",
    "private list",
    "lista privata",
    "enter the characters you see below",
    "inserisci i caratteri che vedi qui sotto",
]

PUBLIC_PAGE_MARKERS = [
    "g-item-sortable",
    "itemName_",
    "list_c_wl_lv_vv_lig_dp_it",
    'id="viewItemCount"',
]


class ExporterError(RuntimeError):
    """Base error for the exporter."""


class DependencyError(ExporterError):
    """Raised when an optional dependency is required but not installed."""


class FetchError(ExporterError):
    """Raised when the list page cannot be downloaded."""


class ParseError(ExporterError):
    """Raised when the list page cannot be parsed into items."""


def load_dependency(module_name: str, package_name: str | None = None):
    """Import a dependency lazily to keep the module importable without extras."""
    try:
        return importlib.import_module(module_name)
    except ModuleNotFoundError as exc:
        package = package_name or module_name
        raise DependencyError(
            f"Missing dependency '{package}'. Install it with: python3 -m pip install {package}"
        ) from exc


def normalize_text(value: str | None) -> str:
    """Trim and collapse whitespace while preserving readable text."""
    if not value:
        return ""
    value = value.replace("\xa0", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_price(text: str | None) -> str:
    """Extract the first recognizable Italian-style price from free text."""
    normalized = normalize_text(text)
    if not normalized:
        return ""

    match = PRICE_RE.search(normalized)
    if not match:
        return ""

    amount = re.sub(r"\s+", "", match.group("amount"))
    currency = (match.group("suffix") or match.group("currency") or "").upper()
    if currency in {"€", "EUR"}:
        return f"{amount} €"
    return amount


def validate_amazon_it_url(url: str) -> str:
    """Validate that the input is an Amazon Italy URL."""
    parsed = urlparse(url)
    if parsed.scheme not in {"http", "https"}:
        raise ValueError("The URL must start with http:// or https://.")
    if not parsed.netloc:
        raise ValueError("The URL is missing a hostname.")

    hostname = parsed.netloc.lower()
    if hostname.startswith("www."):
        hostname = hostname[4:]
    if hostname != "amazon.it":
        raise ValueError("Only public Amazon Italy list URLs are supported.")

    return url


def detect_access_issue(html: str) -> str | None:
    """Return an access error message if the page looks private or blocked."""
    lowered = html.lower()
    for marker in PUBLIC_PAGE_MARKERS:
        if marker.lower() in lowered:
            return None
    for pattern in BLOCKED_PAGE_PATTERNS:
        if pattern in lowered:
            return "The Amazon list is not publicly accessible."
    return None


def fetch_page(url: str, timeout: int = REQUEST_TIMEOUT) -> str:
    """Download a list page using plain HTTP."""
    requests = load_dependency("requests")

    headers = {
        "User-Agent": USER_AGENT,
        "Accept-Language": "it-IT,it;q=0.9,en-US;q=0.8,en;q=0.7",
    }
    try:
        response = requests.get(url, headers=headers, timeout=timeout)
    except requests.RequestException as exc:
        raise FetchError(f"Failed to download page: {exc}") from exc

    if response.status_code in {401, 403}:
        raise FetchError("The Amazon list is not publicly accessible.")
    if response.status_code >= 400:
        raise FetchError(f"Amazon returned HTTP {response.status_code}.")

    access_issue = detect_access_issue(response.text)
    if access_issue:
        raise FetchError(access_issue)

    return response.text


def fetch_page_with_playwright(url: str, timeout: int = REQUEST_TIMEOUT) -> str:
    """Render a page with Playwright when the HTML response has no usable items."""
    playwright_api = load_dependency("playwright.sync_api", "playwright")
    sync_playwright = playwright_api.sync_playwright

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        page = browser.new_page(locale="it-IT")
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout * 1000)
            scroll_until_stable(page)
            page.wait_for_timeout(1200)
            html = page.content()
        finally:
            browser.close()

    access_issue = detect_access_issue(html)
    if access_issue:
        raise FetchError(access_issue)

    return html


def scroll_until_stable(page, max_rounds: int = 8) -> None:
    """Scroll to load lazy-rendered list items without hanging forever."""
    last_height = -1
    stable_rounds = 0
    for _ in range(max_rounds):
        height = page.evaluate("document.body.scrollHeight")
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(700)
        if height == last_height:
            stable_rounds += 1
            if stable_rounds >= 2:
                break
        else:
            stable_rounds = 0
        last_height = height


def extract_text(node) -> str:
    if node is None:
        return ""
    if getattr(node, "name", None) == "img":
        return normalize_text(node.get("alt"))
    return normalize_text(node.get_text(" ", strip=True))


def first_text(container, selectors: Iterable[str]) -> str:
    for selector in selectors:
        node = container.select_one(selector)
        text = extract_text(node)
        if text:
            return text
    return ""


def first_url(container, selectors: Iterable[str], base_url: str) -> str:
    for selector in selectors:
        node = container.select_one(selector)
        if node is None:
            continue
        href = normalize_text(node.get("href"))
        if href:
            return urljoin(base_url, href)
    return ""


def strip_embedded_price(text: str, price: str) -> str:
    if not text or not price:
        return text
    return normalize_text(text.replace(price, ""))


def clean_description(text: str, price: str = "") -> str:
    text = normalize_text(text)
    if not text:
        return ""

    text = strip_embedded_price(text, price)
    lowered = text.lower()
    if lowered in {"prezzo consigliato:", "consigliato:", "price:", "price"}:
        return ""

    if not re.search(r"[a-zA-Z]", text) and re.search(r"\d", text):
        return ""

    if normalize_price(text):
        compact = re.sub(r"[\s,.\u20ac]", "", text.lower())
        if compact.isdigit():
            return ""

    return text


def canonicalize_product_url(url: str) -> str:
    url = normalize_text(url)
    if not url:
        return ""

    parsed = urlparse(url)
    match = re.search(r"/(?:dp|gp/product)/([A-Z0-9]{10})", parsed.path, re.IGNORECASE)
    if match:
        return f"{parsed.scheme or 'https'}://{parsed.netloc}/dp/{match.group(1).upper()}"

    clean_path = parsed.path.rstrip("/")
    return f"{parsed.scheme or 'https'}://{parsed.netloc}{clean_path}" if parsed.netloc else clean_path


def item_score(item: dict[str, str]) -> tuple[int, int]:
    filled_fields = sum(1 for key in ("name", "description", "price", "url") if item.get(key))
    text_weight = sum(len(item.get(key, "")) for key in ("description", "price"))
    return filled_fields, text_weight


def parse_item_container(container, base_url: str) -> dict[str, str] | None:
    name = first_text(container, FIELD_SELECTORS["name"])
    description = clean_description(first_text(container, FIELD_SELECTORS["description"]))
    price = normalize_price(first_text(container, FIELD_SELECTORS["price"]))
    url = first_url(container, FIELD_SELECTORS["url"], base_url)

    if not price:
        price = normalize_price(container.get_text(" ", strip=True))
    description = clean_description(description, price)
    if not name and url:
        name = normalize_text(url.rstrip("/").split("/")[-1].replace("-", " "))

    if not name:
        return None

    return {
        "name": name,
        "description": description,
        "price": price,
        "url": url,
    }


def fallback_link_items(soup, base_url: str) -> list[dict[str, str]]:
    seen_urls: set[str] = set()
    items: list[dict[str, str]] = []

    for link in soup.select('a[href*="/dp/"], a[href*="/gp/product/"]'):
        url = urljoin(base_url, normalize_text(link.get("href")))
        if not url or url in seen_urls:
            continue
        name = extract_text(link)
        if not name:
            continue
        seen_urls.add(url)
        container_text = normalize_text(link.parent.get_text(" ", strip=True)) if link.parent else ""
        items.append(
            {
                "name": name,
                "description": "",
                "price": normalize_price(container_text),
                "url": url,
            }
        )

    return items


def parse_items(html: str, base_url: str = "https://www.amazon.it") -> list[dict[str, str]]:
    """Parse product rows out of the raw list HTML."""
    access_issue = detect_access_issue(html)
    if access_issue:
        raise ParseError(access_issue)

    bs4 = load_dependency("bs4", "beautifulsoup4")
    soup = bs4.BeautifulSoup(html, "html.parser")

    containers = []
    seen_nodes = set()
    for selector in ITEM_CONTAINER_SELECTORS:
        for node in soup.select(selector):
            node_id = id(node)
            if node_id not in seen_nodes:
                containers.append(node)
                seen_nodes.add(node_id)

    items = []
    for container in containers:
        item = parse_item_container(container, base_url)
        if item:
            items.append(item)

    if not items:
        items = fallback_link_items(soup, base_url)

    return deduplicate(items)


def deduplicate(items: Iterable[dict[str, str]]) -> list[dict[str, str]]:
    """Merge repeated products while preserving the first-seen order."""
    deduped: list[dict[str, str]] = []
    index_by_key: dict[str, int] = {}

    for item in items:
        name = normalize_text(item.get("name"))
        description = clean_description(item.get("description"), item.get("price", ""))
        price = normalize_price(item.get("price"))
        url = normalize_text(item.get("url"))
        canonical_url = canonicalize_product_url(url)

        key = canonical_url.lower() or name.lower()
        if not key:
            continue

        normalized_item = {
            "name": name,
            "description": description,
            "price": price,
            "url": canonical_url or url,
        }

        existing_index = index_by_key.get(key)
        if existing_index is None:
            index_by_key[key] = len(deduped)
            deduped.append(normalized_item)
            continue

        current = deduped[existing_index]
        merged = {
            "name": current["name"] if len(current["name"]) >= len(normalized_item["name"]) else normalized_item["name"],
            "description": current["description"] if len(current["description"]) >= len(normalized_item["description"]) else normalized_item["description"],
            "price": current["price"] or normalized_item["price"],
            "url": current["url"] or normalized_item["url"],
        }
        if item_score(normalized_item) > item_score(current):
            merged["price"] = normalized_item["price"] or current["price"]
        deduped[existing_index] = merged

    return deduped


def write_xlsx(items: Iterable[dict[str, str]], path: str | Path) -> Path:
    """Write rows to an .xlsx workbook using openpyxl."""
    openpyxl = load_dependency("openpyxl")
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Amazon List"

    rows = list(items)
    include_url = any(item.get("url") for item in rows)
    headers = ["name", "description", "price"]
    if include_url:
        headers.append("url")

    sheet.append(headers)
    for item in rows:
        row = [item.get("name", ""), item.get("description", ""), item.get("price", "")]
        if include_url:
            row.append(item.get("url", ""))
        sheet.append(row)

    for column_cells in sheet.columns:
        values = [len(str(cell.value)) for cell in column_cells if cell.value]
        width = min(max(values, default=10) + 2, 80)
        column_letter = column_cells[0].column_letter
        sheet.column_dimensions[column_letter].width = width

    output_path = Path(path)
    workbook.save(output_path)
    return output_path


def export_list(url: str, output_path: str | Path | None = None, use_browser_fallback: bool = True) -> Path:
    """Download, parse, de-duplicate, and export a public Amazon list."""
    validate_amazon_it_url(url)

    html = fetch_page(url)
    items = parse_items(html, base_url=url)

    if not items and use_browser_fallback:
        html = fetch_page_with_playwright(url)
        items = parse_items(html, base_url=url)

    items = deduplicate(items)
    if not items:
        raise ParseError("Zero products were found in the list.")

    target = output_path or DEFAULT_OUTPUT
    return write_xlsx(items, target)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Export a public Amazon Italy shopping list to an .xlsx file."
    )
    parser.add_argument("url", help="Public Amazon Italy shopping list URL")
    parser.add_argument(
        "-o",
        "--output",
        default=DEFAULT_OUTPUT,
        help=f"Output .xlsx file path (default: {DEFAULT_OUTPUT})",
    )
    parser.add_argument(
        "--no-browser-fallback",
        action="store_true",
        help="Disable the optional Playwright fallback.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        result = export_list(
            args.url,
            output_path=args.output,
            use_browser_fallback=not args.no_browser_fallback,
        )
    except (DependencyError, ExporterError, ValueError) as exc:
        parser.exit(1, f"Error: {exc}\n")

    print(f"Wrote {result}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

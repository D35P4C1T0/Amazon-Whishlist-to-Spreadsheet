import tempfile
import unittest
from pathlib import Path

from amazon_list_exporter import (
    canonicalize_product_url,
    clean_description,
    deduplicate,
    detect_access_issue,
    normalize_price,
    normalize_text,
    parse_items,
    validate_amazon_it_url,
    write_xlsx,
)


class NormalizeTextTests(unittest.TestCase):
    def test_collapses_whitespace(self):
        self.assertEqual(normalize_text("  Caffe   macinato \n 250g "), "Caffe macinato 250g")


class NormalizePriceTests(unittest.TestCase):
    def test_extracts_euro_price(self):
        self.assertEqual(normalize_price("Prezzo: EUR 12,49"), "12,49 €")

    def test_returns_empty_string_when_missing(self):
        self.assertEqual(normalize_price("Prezzo non disponibile"), "")


class DescriptionCleaningTests(unittest.TestCase):
    def test_discards_price_only_description(self):
        self.assertEqual(clean_description("80 , 90 €"), "")

    def test_discards_price_label_only_description(self):
        self.assertEqual(clean_description("Prezzo consigliato:", "74,99 €"), "")


class DeduplicateTests(unittest.TestCase):
    def test_deduplicates_by_url_and_content(self):
        items = [
            {
                "name": "Prodotto",
                "description": "Descrizione",
                "price": "19,99 €",
                "url": "https://www.amazon.it/dp/B09VPHVT2Z?psc=1&ref_=abc",
            },
            {
                "name": "Prodotto ",
                "description": " Descrizione ",
                "price": "EUR 19,99",
                "url": "https://www.amazon.it/dp/B09VPHVT2Z?psc=1&ref_=xyz",
            },
            {
                "name": "Altro",
                "description": "",
                "price": "",
                "url": "",
            },
        ]

        deduped = deduplicate(items)

        self.assertEqual(len(deduped), 2)
        self.assertEqual(deduped[0]["price"], "19,99 €")
        self.assertEqual(deduped[0]["url"], "https://www.amazon.it/dp/B09VPHVT2Z")


class CanonicalizeUrlTests(unittest.TestCase):
    def test_canonicalizes_amazon_product_urls(self):
        self.assertEqual(
            canonicalize_product_url("https://www.amazon.it/dp/B09VPHVT2Z/?psc=1&ref_=abc"),
            "https://www.amazon.it/dp/B09VPHVT2Z",
        )


class ParseItemsTests(unittest.TestCase):
    def test_extracts_and_deduplicates_items_from_html(self):
        html = """
        <html>
          <body>
            <div data-itemid="1">
              <a href="/dp/ABC123" class="a-link-normal">
                <span class="a-size-base-plus">Macchina da caffe</span>
              </a>
              <span class="a-color-secondary">Capsule compatibili, 1 litro</span>
              <span class="a-price"><span class="a-offscreen">EUR 79,90</span></span>
            </div>
            <div data-itemid="2">
              <a href="/dp/ABC123" class="a-link-normal">
                <span class="a-size-base-plus">Macchina da caffe</span>
              </a>
              <span class="a-color-secondary">Capsule compatibili, 1 litro</span>
              <span class="a-price"><span class="a-offscreen">79,90 €</span></span>
            </div>
            <div data-itemid="3">
              <a href="/dp/XYZ987" class="a-link-normal">
                <img alt="Tazza termica" src="cup.jpg" />
              </a>
            </div>
          </body>
        </html>
        """

        items = parse_items(html)

        self.assertEqual(len(items), 2)
        self.assertEqual(items[0]["name"], "Macchina da caffe")
        self.assertEqual(items[0]["description"], "Capsule compatibili, 1 litro")
        self.assertEqual(items[0]["price"], "79,90 €")
        self.assertEqual(items[1]["name"], "Tazza termica")
        self.assertEqual(items[1]["description"], "")
        self.assertEqual(items[1]["price"], "")


class AccessDetectionTests(unittest.TestCase):
    def test_public_list_marker_overrides_header_signin_text(self):
        html = """
        <html>
          <body>
            <div>Ciao, accedi</div>
            <li class="g-item-sortable">
              <a id="itemName_123" href="/dp/ABC123">Prodotto</a>
            </li>
          </body>
        </html>
        """

        self.assertIsNone(detect_access_issue(html))


class WriteXlsxTests(unittest.TestCase):
    def test_writes_expected_headers_and_values(self):
        items = [
            {
                "name": "Macchina da caffe",
                "description": "Capsule compatibili, 1 litro",
                "price": "79,90 €",
                "url": "https://www.amazon.it/dp/ABC123",
            },
            {
                "name": "Tazza termica",
                "description": "",
                "price": "",
                "url": "",
            },
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            output = Path(tmpdir) / "list.xlsx"
            write_xlsx(items, output)

            from openpyxl import load_workbook

            workbook = load_workbook(output)
            sheet = workbook.active

            self.assertEqual(
                [sheet["A1"].value, sheet["B1"].value, sheet["C1"].value, sheet["D1"].value],
                ["name", "description", "price", "url"],
            )
            self.assertEqual(sheet["A2"].value, "Macchina da caffe")
            self.assertEqual(sheet["C2"].value, "79,90 €")
            self.assertEqual(sheet["A3"].value, "Tazza termica")
            self.assertEqual(sheet["D3"].value, None)


class UrlValidationTests(unittest.TestCase):
    def test_accepts_amazon_it(self):
        url = "https://www.amazon.it/hz/wishlist/ls/EXAMPLE"
        self.assertEqual(validate_amazon_it_url(url), url)

    def test_rejects_other_domains(self):
        with self.assertRaises(ValueError):
            validate_amazon_it_url("https://www.amazon.com/hz/wishlist/ls/EXAMPLE")


if __name__ == "__main__":
    unittest.main()

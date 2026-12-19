import csv
import tempfile
import unittest
from pathlib import Path

from pdf_invoice_csv import convert_folder


class TestPdfInvoiceCsvLite(unittest.TestCase):
    def test_convert_samples(self):
        samples = Path(__file__).parent / "samples"
        with tempfile.TemporaryDirectory() as tmp:
            out_csv = Path(tmp) / "invoices.csv"
            rows = convert_folder(samples, out_csv)
            self.assertEqual(len(rows), 5)
            raw = out_csv.read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
            with out_csv.open("r", encoding="utf-8-sig", newline="") as f:
                parsed = list(csv.DictReader(f))
            self.assertEqual(len(parsed), 5)
            self.assertEqual(parsed[0]["invoice_number"], "INV-AWS-2026-1001")
            self.assertEqual(parsed[0]["total"], "453.6")


if __name__ == "__main__":
    unittest.main()

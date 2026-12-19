# pdf-invoice-csv-lite

100% offline, zero-dependency Python CLI that batch-converts local PDF invoices and receipts into a clean, Excel-ready UTF-8-BOM CSV. No cloud upload, no API keys, no SaaS subscription.

## Quickstart
```bash
# Requires Python 3.9+ and poppler-utils (pdftotext)
python3 pdf_invoice_csv.py samples -o invoices.csv
```

Sample output on the included 5 PDF invoices:
```text
Converted 5 PDFs -> /tmp/test_lite_invoices.csv | Totals: EUR 166.60, USD 1,052.30
```

## Run Tests
```bash
python3 -m unittest test_cli.py -v
```

## Need Styled 4-Sheet Excel Workbooks, Duplicate Detection & Tax Math Audits?
Upgrade to **Local PDF Invoice & Statement Batch-to-Excel/CSV Pro Toolkit v1.0 (set -e
PRO_DIR="/workspace/auto-earn/product/pdf-invoice-excel-pro"
cd "$PRO_DIR"

python3 - << 'ZIPEOF'
import zipfile
from pathlib import Path

root = Path(".")
out_zip = root / "pdf-invoice-excel-pro-v1.0.zip"
include = [
    "pdf_invoice_excel_pro.py",
    "generate_samples.py",
    "category_rules.json",
    "README.md",
    "LICENSE",
    "tests/test_pro_suite.py",
]
with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
    for rel in include:
        zf.write(root / rel, arcname=f"pdf-invoice-excel-pro/{rel}")
    for sub in ("sample_invoices", "output"):
        for p in sorted((root / sub).rglob("*")):
            if p.is_file() and "__pycache__" not in p.parts and not p.name.endswith(".pyc"):
                zf.write(p, arcname=f"pdf-invoice-excel-pro/{p.relative_to(root)}")
print(f"Created {out_zip} ({out_zip.stat().st_size} bytes)")
ZIPEOF

# Now build the free open-source GitHub lead-gen repo: pdf-invoice-csv-lite
LITE_DIR="/workspace/auto-earn/github-pdf-invoice-csv-lite"
rm -rf "$LITE_DIR"
mkdir -p "$LITE_DIR/samples"

# Copy 5 clean sample PDFs from Pro
for f in 2026-10_aws_cloud.pdf 2026-10_openai_api.pdf 2026-10_figma_team.pdf 2026-11_cloudflare_pro.pdf 2026-11_hetzner_eu.pdf; do
  cp "$PRO_DIR/sample_invoices/$f" "$LITE_DIR/samples/$f"
done

cat << 'EOF' > "$LITE_DIR/pdf_invoice_csv.py"
#!/usr/bin/env python3
"""
pdf-invoice-csv-lite: Zero-dependency local CLI that batch-converts PDF invoices/receipts
into a clean Excel-ready UTF-8-BOM CSV (uses local pdftotext + Python 3.9+ stdlib).
"""
from __future__ import annotations

import argparse
import csv
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Dict, List, Optional


def extract_text(pdf_path: Path) -> str:
    pdftotext = shutil.which("pdftotext")
    if not pdftotext:
        raise RuntimeError("pdftotext (poppler-utils) not found in PATH.")
    proc = subprocess.run([pdftotext, "-layout", str(pdf_path), "-"], capture_output=True, text=True, check=False)
    if proc.returncode != 0:
        raise RuntimeError(f"pdftotext failed on {pdf_path}: {proc.stderr.strip()}")
    return proc.stdout


def _find(patterns: List[str], text: str, flags: int = re.IGNORECASE) -> str:
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            return m.group(1).strip()
    return ""


def _money(raw: str) -> Optional[float]:
    cleaned = re.sub(r"[^0-9.\-]", "", raw or "")
    return round(float(cleaned), 2) if cleaned else None


def parse_pdf(pdf_path: Path) -> Dict[str, object]:
    txt = extract_text(pdf_path)
    vendor = _find([r"(?:Vendor|From|Billed By|Merchant)\s*[:\-]\s*(.+)"], txt, re.IGNORECASE | re.MULTILINE) or pdf_path.stem
    inv_no = _find([r"(?:Invoice\s*(?:Number|No\.?|#)|Receipt\s*(?:Number|No\.?|#))\s*[:\-]?\s*([A-Za-z0-9\-_/]+)", r"\b(INV-[A-Za-z0-9\-]+)\b"], txt)
    inv_date = _find([r"(?:Invoice\s*Date|Date\s*Issued|Date)\s*[:\-]\s*(\d{4}-\d{2}-\d{2}|\d{2}/\d{2}/\d{4})"], txt)
    currency = _find([r"Currency\s*[:\-]\s*([A-Z]{3})", r"\b(USD|EUR|GBP|CAD|AUD|JPY|TWD)\b"], txt, re.MULTILINE) or "USD"
    subtotal = _money(_find([r"Subtotal\s*[:\-]?\s*(?:[A-Z]{3}\s*)?[\$€£]?\s*([0-9,]+\.\d{2})"], txt))
    tax = _money(_find([r"(?:Tax|VAT|GST)\s*[:\-]?\s*(?:[A-Z]{3}\s*)?[\$€£]?\s*([0-9,]+\.\d{2})"], txt))
    total = _money(_find([r"(?<![A-Za-z])(?:Total\s*Due|Amount\s*Due|Grand\s*Total|Total)\s*[:\-]?\s*(?:[A-Z]{3}\s*)?[\$€£]?\s*([0-9,]+\.\d{2})"], txt))
    status = _find([r"(?:Payment\s*Status|Status)\s*[:\-]\s*(Paid|Unpaid|Overdue|Pending)"], txt) or "Unknown"
    return {
        "file_name": pdf_path.name,
        "vendor": vendor,
        "invoice_number": inv_no,
        "invoice_date": inv_date,
        "currency": currency,
        "subtotal": subtotal,
        "tax": tax,
        "total": total,
        "payment_status": status,
    }


def convert_folder(input_dir: Path, out_csv: Path) -> List[Dict[str, object]]:
    pdfs = sorted(input_dir.rglob("*.pdf"))
    if not pdfs:
        raise FileNotFoundError(f"No .pdf files found in {input_dir}")
    rows = [parse_pdf(p) for p in pdfs]
    fields = ["file_name", "vendor", "invoice_number", "invoice_date", "currency", "subtotal", "tax", "total", "payment_status"]
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    return rows


def main() -> int:
    ap = argparse.ArgumentParser(description="Convert local PDF invoices to clean Excel-ready CSV (100% offline)")
    ap.add_argument("input_dir", type=Path, help="Folder of PDF invoices")
    ap.add_argument("-o", "--output", type=Path, default=Path("invoices.csv"), help="Output CSV path")
    args = ap.parse_args()
    rows = convert_folder(args.input_dir, args.output)
    totals = {}
    for r in rows:
        c = str(r["currency"])
        totals[c] = round(totals.get(c, 0.0) + float(r["total"] or 0.0), 2)
    summary = ", ".join(f"{c} {v:,.2f}" for c, v in sorted(totals.items()))
    print(f"Converted {len(rows)} PDFs -> {args.output} | Totals: {summary}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
EOF

cat << 'EOF' > "$LITE_DIR/test_cli.py"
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
EOF

cat << 'EOF' > "$LITE_DIR/LICENSE"
MIT License

Copyright (c) 2026 SolDevTools

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
EOF

cd "$LITE_DIR"
python3 -m unittest test_cli.py -v
CLI_OUT=$(python3 pdf_invoice_csv.py samples -o /tmp/test_lite_invoices.csv)
echo "$CLI_OUT"

cat << EOF > "$LITE_DIR/README.md"
# pdf-invoice-csv-lite

100% offline, zero-dependency Python CLI that batch-converts local PDF invoices and receipts into a clean, Excel-ready UTF-8-BOM CSV. No cloud upload, no API keys, no SaaS subscription.

## Quickstart
\`\`\`bash
# Requires Python 3.9+ and poppler-utils (pdftotext)
python3 pdf_invoice_csv.py samples -o invoices.csv
\`\`\`

Sample output on the included 5 PDF invoices:
\`\`\`text
$CLI_OUT
\`\`\`

## Run Tests
\`\`\`bash
python3 -m unittest test_cli.py -v
\`\`\`

## Need Styled 4-Sheet Excel Workbooks, Duplicate Detection & Tax Math Audits?
Upgrade to **Local PDF Invoice & Statement Batch-to-Excel/CSV Pro Toolkit v1.0 ($19 — PayPal, Card, Apple Pay, Google Pay, USDC/SOL accepted)**:
- Generates a styled 4-sheet \`.xlsx\` Excel workbook (\`Summary\`, \`Invoices\`, \`Monthly_Rollup\`, \`Duplicates_&_Anomalies\`)
- Catches duplicate invoice numbers/file hashes and flags \`subtotal + tax != total\` math mismatches automatically
- Auto-categorizes vendors via customizable JSON rules and normalizes multi-currency totals to USD
- Self-contained dark-mode interactive HTML Financial Audit Dashboard with SVG monthly spend chart & live search

Browse & get the Pro Toolkit: https://soldevtools.sell.app/product/pdf-invoice-to-excel-duplicate-auditor-pro-v10
EOF

git init -b main
git config user.name "tlf2232003-lgtm"
git config user.email "67g61yfe@mail.grokbot.com"
git add .
git commit -m "Initial release: local zero-dependency PDF invoice to CSV CLI"
gh auth setup-git
gh repo create tlf2232003-lgtm/pdf-invoice-csv-lite --public --source=. --remote=origin --push \
  --description "100% offline, zero-dependency Python CLI to batch-convert local PDF invoices & receipts into clean Excel-ready CSV."
gh repo edit tlf2232003-lgtm/pdf-invoice-csv-lite \
  --homepage "https://soldevtools.sell.app/product/pdf-invoice-to-excel-duplicate-auditor-pro-v10" \
  --add-topic pdf --add-topic invoice --add-topic csv --add-topic excel \
  --add-topic python --add-topic cli --add-topic automation --add-topic accounting
gh repo view tlf2232003-lgtm/pdf-invoice-csv-lite --json url,homepageUrl9 — PayPal, Card, Apple Pay, Google Pay, USDC/SOL accepted)**:
- Generates a styled 4-sheet `.xlsx` Excel workbook (`Summary`, `Invoices`, `Monthly_Rollup`, `Duplicates_&_Anomalies`)
- Catches duplicate invoice numbers/file hashes and flags `subtotal + tax != total` math mismatches automatically
- Auto-categorizes vendors via customizable JSON rules and normalizes multi-currency totals to USD
- Self-contained dark-mode interactive HTML Financial Audit Dashboard with SVG monthly spend chart & live search

Browse & get the Pro Toolkit: https://soldevtools.sell.app/product/pdf-invoice-to-excel-duplicate-auditor-pro-v10

## More Free Offline Tools

- Free browser calculators: https://tlf2232003-lgtm.github.io/dev-finance-tools/
- pdf-invoice-csv-lite (PyPI): https://pypi.org/project/pdf-invoice-csv-lite/ — offline PDF invoices/receipts to CSV
- Open-source MIT repos: https://github.com/tlf2232003-lgtm/pdf-invoice-csv-lite · https://github.com/tlf2232003-lgtm/llm-cost-auditor-lite · https://github.com/tlf2232003-lgtm/sol-fee-inspector · https://github.com/tlf2232003-lgtm/tablesnap-chrome-extension
- Pro automation toolkits: https://soldevtools.sell.app

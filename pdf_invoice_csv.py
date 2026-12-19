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

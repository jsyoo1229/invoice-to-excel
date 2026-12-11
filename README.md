# PDF Invoice to Excel Automation

[한국어 사용법](README.ko.md)

![Sample processing results](portfolio-cover.png)

Extract vendor, invoice number, date, currency and total from a folder of text-based PDFs. Open the resulting Excel workbook to filter invoices, compare suspected duplicates with their original source, and review documents with missing or ambiguous fields.

## Run
Use Python 3.10 or later. From the project folder:

    python -m pip install -r requirements.txt
    python -m zipfile -e samples.zip .
    python invoices.py samples results.xlsx

The demo includes 100 fictional PDFs. Expected output: 94 accepted invoices, 4 duplicates and 2 documents missing totals. See demo.xlsx for the result.

## Supported layouts
One invoice per PDF, one labelled field per line. For example:

    Vendor: Harbor Paper
    Invoice number: INV-0001
    Invoice date: 2026-12-01
    Grand total: USD 125.50

Supported currency codes are USD, EUR and GBP. See PATTERNS for label aliases. Image-only scans go to Review. Vendor and invoice number together identify duplicates, with the first file in filename order retained. Later files keep their own amounts for comparison. Each run replaces the named output workbook.

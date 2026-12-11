"""Process text-based PDF invoices into a local Excel register."""
import argparse
import re
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

PATTERNS = [
    r"(?:Supplier|Vendor):\s*(.+)",
    r"Invoice (?:number|no\.?|#):?\s*([\w./-]+)",
    r"(?:Invoice date|Date):\s*(\d{4}-\d\d-\d\d)",
    r"(?:Grand total|Total due|Total):\s*(USD|EUR|GBP)\s+((?:\d+|\d{1,3}(?:,\d{3})+)\.\d\d)",
]
COLUMNS = ["Source PDF", "Vendor", "Invoice ID", "Invoice date", "Currency", "Total"]


def extract(path):
    with pdfplumber.open(path) as pdf:
        lines = [line.strip() for page in pdf.pages for line in (page.extract_text() or "").splitlines()]
    fields = []
    for label, pattern in zip(["vendor", "invoice number", "date", "total"], PATTERNS):
        matches = {match.groups() for line in lines if (match := re.fullmatch(pattern, line, re.I))}
        if len(matches) != 1:
            raise ValueError(f"Missing or conflicting {label}")
        fields.extend(matches.pop())
    vendor, number, issued, currency, amount = fields
    return [path.name, vendor, number, date.fromisoformat(issued), currency.upper(), Decimal(amount.replace(",", ""))]


def append(sheet, row):
    sheet.append(row)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def convert(folder, output):
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    invoices, duplicates, review = [book.create_sheet(name) for name in ("Invoices", "Duplicates", "Review")]
    invoices.append(COLUMNS)
    duplicates.append(COLUMNS + ["First source"])
    review.append(["Source PDF", "Reason"])
    seen = {}
    for path in sorted(folder.iterdir()):
        if not path.is_file() or path.suffix.lower() != ".pdf":
            continue
        try:
            row = extract(path)
        except Exception as error:
            append(review, [path.name, str(error) or type(error).__name__])
            continue
        key = tuple(value.casefold() for value in row[1:3])
        if key in seen:
            append(duplicates, row + [seen[key]])
        else:
            seen[key] = path.name
            append(invoices, row)
    summary.append(["Processing result", "PDF count"])
    for sheet in (invoices, duplicates, review):
        summary.append([sheet.title, sheet.max_row - 1])
    summary.append(["Files processed", sum(s.max_row - 1 for s in (invoices, duplicates, review))])
    for sheet in book:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="19464B")
            cell.font = Font(bold=True, color="FFFFFF")
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = min(90, max(len(str(cell.value)) for cell in col) + 4)
    with TemporaryDirectory(dir=output.parent) as temp:
        staged = Path(temp) / "register.xlsx"
        book.save(staged)
        staged.replace(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.suffix.lower() != ".xlsx":
        parser.error("Choose an .xlsx output file")
    convert(args.folder, args.output)

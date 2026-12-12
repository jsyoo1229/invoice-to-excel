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
    r"(?:Supplier|Vendor|공급자|거래처|공급처):\s*(.+)",
    r"(?:Invoice (?:number|no\.?|#)|문서번호|거래번호|전표번호):?\s*([\w./-]+)",
    r"(?:Invoice date|Date|발행일|거래일|작성일):\s*(\d{4}[-./]\d{1,2}[-./]\d{1,2})",
    r"(?:Grand total|Total due|Total|합계금액|총액|합계):\s*(?:(USD|EUR|GBP|KRW|₩)\s*)?((?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d\d)?)\s*(원)?",
]
COLUMNS = ["Source PDF", "Vendor", "Invoice ID", "Invoice date", "Currency", "Total"]


HEADERS = (
    {"거래처", "공급자", "공급처"},
    {"문서번호", "거래번호", "전표번호"},
    {"발행일", "거래일", "작성일"},
    {"합계금액", "총액", "합계"},
)


def statement_lines(page):
    """Convert one record under a Korean header into labelled fields."""
    lines = [line.strip() for line in (page.extract_text() or "").splitlines()]
    for index, line in enumerate(lines):
        headers = line.split()
        if len(headers) != 4 or not all(len(group.intersection(headers)) == 1 for group in HEADERS):
            continue
        if index + 1 >= len(lines):
            continue
        values = lines[index + 1].split()
        # The vendor may have spaces when it is the first column.
        if headers[0] in HEADERS[0]:
            values = lines[index + 1].rsplit(None, 3)
        if len(values) == 4:
            for header, value in zip(headers, values):
                yield f"{header}: {value}"
        if index + 2 < len(lines) and re.search(r"\d{4}[-./]\d{1,2}[-./]\d{1,2}", lines[index + 2]):
            raise ValueError("복수 거래 행 확인 필요 / Multiple statement rows")
    yield from lines


def extract(path, lang="en", assume_krw=False):
    with pdfplumber.open(path) as pdf:
        lines = [line for page in pdf.pages for line in statement_lines(page)]
    lines = [re.sub(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일$", r"\1-\2-\3", line)
             if line.startswith(("거래일:", "발행일:", "작성일:")) else line for line in lines]
    fields = []
    korean = lang == "ko"
    labels = ["거래처", "문서번호", "발행일", "합계금액"] if korean else ["vendor", "invoice number", "date", "total"]
    for label, pattern in zip(labels, PATTERNS):
        matches = {match.groups() for line in lines if (match := re.fullmatch(pattern, line, re.I))}
        if len(matches) != 1:
            raise ValueError(f"{label} 누락 또는 값 불일치" if korean else f"Missing or conflicting {label}")
        fields.extend(matches.pop())
    vendor, number, issued, currency, amount, suffix = fields
    currency = (currency or "").upper()
    if currency == "₩" or (not currency and suffix):
        currency = "KRW"
    if not currency and assume_krw and any(re.match(r"^(합계금액|총액|합계):", line) for line in lines):
        currency = "KRW"
    if not currency or (currency != "KRW" and (suffix or "." not in amount)):
        raise ValueError("통화 또는 금액 형식 확인 필요" if korean else "Invalid currency or amount")
    try:
        issued = date(*map(int, re.split(r"[-./]", issued)))
    except ValueError:
        raise ValueError("유효하지 않은 발행일" if korean else "Invalid date") from None
    return [path.name, vendor, number, issued, currency, Decimal(amount.replace(",", ""))]


def append(sheet, row):
    sheet.append(row)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def convert(folder, output, lang="en", assume_krw=False):
    korean = lang == "ko"
    book = Workbook()
    summary = book.active
    summary.title = "요약" if korean else "Summary"
    names = ("거래명세서", "중복", "확인 필요") if korean else ("Invoices", "Duplicates", "Review")
    columns = ["원본 PDF", "거래처", "문서번호", "발행일", "통화", "합계금액"] if korean else COLUMNS
    invoices, duplicates, review = [book.create_sheet(name) for name in names]
    invoices.append(columns)
    duplicates.append(columns + ["최초 원본" if korean else "First source"])
    review.append(["원본 PDF", "사유"] if korean else ["Source PDF", "Reason"])
    seen = {}
    for path in sorted(folder.iterdir()):
        if not path.is_file() or path.suffix.lower() != ".pdf":
            continue
        try:
            row = extract(path, lang, assume_krw)
        except Exception as error:
            append(review, [path.name, str(error) or type(error).__name__])
            continue
        key = tuple(value.casefold() for value in row[1:3])
        if key in seen:
            append(duplicates, row + [seen[key]])
        else:
            seen[key] = path.name
            append(invoices, row)
    summary.append(["처리 결과", "PDF 건수"] if korean else ["Processing result", "PDF count"])
    for sheet in (invoices, duplicates, review):
        summary.append([sheet.title, sheet.max_row - 1])
    summary.append(["총 처리 건수" if korean else "Files processed", sum(s.max_row - 1 for s in (invoices, duplicates, review))])
    for sheet in book:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="19464B")
            cell.font = Font(bold=True, color="FFFFFF")
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = min(90, max(sum(2 if ord(c) > 127 else 1 for c in str(cell.value)) for cell in col) + 4)
    for sheet in (invoices, duplicates):
        for row in list(sheet.rows)[1:]:
            if row[4].value == "KRW":
                row[5].number_format = '#,##0"원"' if row[5].value % 1 == 0 else '#,##0.00"원"'
    with TemporaryDirectory(dir=output.parent) as temp:
        staged = Path(temp) / "register.xlsx"
        book.save(staged)
        staged.replace(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--lang", choices=("en", "ko"), default="en", help="Workbook language / 엑셀 표시 언어")
    parser.add_argument("--assume-krw", action="store_true", help="Treat unmarked Korean totals as KRW")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".xlsx":
        parser.error(".xlsx 파일을 지정하세요" if args.lang == "ko" else "Choose an .xlsx output file")
    convert(args.folder, args.output, args.lang, args.assume_krw)
    if args.lang == "ko":
        print(f"거래명세서 정리 완료 · {args.output}")

"""Generate fictional Korean statements. Requires reportlab."""
from pathlib import Path

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen.canvas import Canvas


def make_samples(folder):
    folder.mkdir(exist_ok=True)
    font = "HYSMyeongJo-Medium"
    pdfmetrics.registerFont(UnicodeCIDFont(font))
    for number, vendor, total in [
        ("A-101", "한빛문구", "132,000원"),
        ("A-102", "새봄상사", "88,000원"),
    ]:
        page = Canvas(str(folder / f"{number}.pdf"))
        page.setFont(font, 26)
        page.drawString(60, 750, "거래명세서")
        page.setFont(font, 15)
        for index, line in enumerate([
            f"거래처: {vendor}", f"문서번호: {number}",
            "발행일: 2026.11.02", f"합계금액: {total}",
        ]):
            page.drawString(60, 675 - index * 42, line)
        page.drawString(60, 420, "시연용 가상 자료")
        page.save()


if __name__ == "__main__":
    make_samples(Path("samples_ko"))

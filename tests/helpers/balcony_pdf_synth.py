"""Synthetic balcony kit PDF for slice tests. No client files."""

from __future__ import annotations

from pathlib import Path

from reportlab.lib.pagesizes import A3, landscape
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

_FONT_PATH = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")
_FONT_NAME = "DejaVuSansBalcony"


def dejavu_available() -> bool:
    return _FONT_PATH.is_file()


def build_synthetic_balcony_pdf(path: Path) -> Path:
    if not dejavu_available():
        raise FileNotFoundError("DejaVuSans.ttf is required for synthetic Cyrillic PDF.")
    pdfmetrics.registerFont(TTFont(_FONT_NAME, str(_FONT_PATH)))
    page = landscape(A3)
    width, height = page
    doc = canvas.Canvas(str(path), pagesize=page)
    doc.setFont(_FONT_NAME, 14)

    doc.drawString(40, height - 40, "Заявка на балконные плиты")
    doc.showPage()

    doc.setFont(_FONT_NAME, 14)
    doc.drawString(width * 0.62, height - 50, "Спецификация")
    doc.drawString(width * 0.62, height - 80, "ПБ1")
    doc.drawString(width * 0.62, height - 110, "Бетон 1,09")
    doc.drawString(40, 120, "Ведомость расхода стали")
    doc.drawString(40, 95, "Плита балконная ПБ1")
    doc.drawString(40, 70, "A500C 29,32")
    # Stamp says ПБ2; it must not assign the table mark.
    doc.drawString(width * 0.72, 40, "Штамп ПБ2")
    doc.drawString(width * 0.72, 22, "Разраб.")
    doc.showPage()

    doc.setFont(_FONT_NAME, 14)
    doc.drawString(width * 0.62, height - 50, "Спецификация")
    doc.drawString(width * 0.62, height - 80, "ПБ13")
    doc.drawString(40, 90, "Ведомость деталей")
    doc.drawString(width * 0.72, 40, "Штамп ПБ13")
    doc.drawString(width * 0.72, 22, "Разраб.")
    doc.save()
    return path


def build_vector_balcony_pdf(path: Path) -> Path:
    """Drawing sheets without a text layer: tables are rectangles, like a KJ export."""
    a1 = (2384.0, 1684.0)
    a2 = (1684.0, 1191.0)
    doc = canvas.Canvas(str(path), pagesize=a1)

    # Page 1: A1 sheet with spec on the right, steel at the bottom, stamp corner.
    _draw_grid(doc, 1840, 200, 2360, 1660, cols=6, rows=18)
    _draw_grid(doc, 830, 40, 1780, 190, cols=10, rows=4)
    _draw_grid(doc, 1843, 20, 2360, 175, cols=5, rows=4)
    doc.showPage()

    # Page 2: A2 sheet without a steel schedule.
    doc.setPageSize(a2)
    _draw_grid(doc, 1144, 190, 1660, 1170, cols=6, rows=16)
    _draw_grid(doc, 1144, 20, 1660, 175, cols=5, rows=4)
    doc.save()
    return path


def _draw_grid(doc: canvas.Canvas, x0: float, y0: float, x1: float, y1: float, *, cols: int, rows: int) -> None:
    doc.rect(x0, y0, x1 - x0, y1 - y0, stroke=1, fill=0)
    for col in range(1, cols):
        x = x0 + (x1 - x0) * col / cols
        doc.line(x, y0, x, y1)
    for row in range(1, rows):
        y = y0 + (y1 - y0) * row / rows
        doc.line(x0, y, x1, y)


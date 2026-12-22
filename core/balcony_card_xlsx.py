"""Fill the official 04.08.2026 individual-product workbook. Formulas stay."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

TEMPLATE_PATH = Path(__file__).resolve().parents[1] / "templates" / "ind_izd_calc_2026-08-04.xlsx"
SHEET_CALC = "1 вид бетона"
SHEET_KP = "КП 1 вид бетона"
MAX_MARKS = 50
DEFAULT_CONCRETE_LABEL = "Бетон В "

CONCRETE_CLASSES = ("15", "20", "22.5", "25", "30Р", "30Г", "40Г")
_CONCRETE_CLASS_CELLS: dict[str, int | float | str] = {
    "15": 15,
    "20": 20,
    "22.5": 22.5,
    "25": 25,
    "30Р": "30Р",
    "30Г": "30Г",
    "40Г": "40Г",
}

STEEL_ROWS = tuple(list(range(13, 23)) + list(range(24, 36)) + list(range(37, 48)) + [49, 50])
ROLLED_ROWS = tuple(range(52, 83))
EMBED_ROWS = tuple(range(85, 101))
CONSUMABLE_ROWS = (103, 104, 105, 108, 109)
ITEM_QTY_ROWS = STEEL_ROWS + ROLLED_ROWS + EMBED_ROWS + CONSUMABLE_ROWS

_UNSAFE_FILENAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


class BalconyCardXlsxError(ValueError):
    """Workbook fill refused: too many marks or a formula cell."""


@dataclass
class BalconyExportItem:
    mark_name: str
    qty: int
    concrete_m3: float
    qty_by_row: dict[int, float] = field(default_factory=dict)


@dataclass
class BalconyExportEmbed:
    template_row: int
    name: str | None = None
    unit_price: float | None = None


@dataclass
class BalconyCardExport:
    title: str
    customer_name: str | None = None
    concrete_class: str | None = None
    concrete_label: str | None = None
    items: list[BalconyExportItem] = field(default_factory=list)
    embeds: list[BalconyExportEmbed] = field(default_factory=list)


def mark_columns(index: int) -> tuple[str, str]:
    """Return (value_col, qty_col) for mark n (1-based). Mark 1 is G/H, mark 50 is DA/DB."""
    if index < 1 or index > MAX_MARKS:
        raise BalconyCardXlsxError(f"Номер марки должен быть от 1 до {MAX_MARKS}.")
    value_idx = 7 + (index - 1) * 2  # column G
    return get_column_letter(value_idx), get_column_letter(value_idx + 1)


def input_cells_for_map() -> list[str]:
    """Addresses of s1 input cells on sheet «1 вид бетона», without the sheet prefix."""
    cells = ["FM7", "B10"]
    for row in EMBED_ROWS:
        cells.append(f"B{row}")
        cells.append(f"E{row}")
    for index in range(1, MAX_MARKS + 1):
        value_col, qty_col = mark_columns(index)
        cells.append(f"{value_col}5")
        cells.append(f"{qty_col}4")
        cells.append(f"{value_col}10")
        for row in ITEM_QTY_ROWS:
            cells.append(f"{value_col}{row}")
    return cells


def fill_balcony_template(
    card: BalconyCardExport,
    *,
    template_path: Path | None = None,
) -> bytes:
    """Copy official workbook and write input cells only. Formulas stay."""
    if len(card.items) > MAX_MARKS:
        raise BalconyCardXlsxError(f"На карточке больше {MAX_MARKS} марок.")
    path = template_path or TEMPLATE_PATH
    workbook = load_workbook(path)
    calc = workbook[SHEET_CALC]
    kp = workbook[SHEET_KP]
    _write_header(calc, kp, card)
    _write_embeds(calc, card.embeds)
    for index, item in enumerate(card.items, start=1):
        _write_item(calc, index, item)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def safe_xlsx_filename(title: str) -> str:
    raw = (title or "").strip()
    name = Path(raw).name.replace("..", "")
    name = _UNSAFE_FILENAME.sub("_", name).strip(" .")
    if not name:
        name = "balcony-card"
    if name.lower().endswith(".xlsx"):
        return name
    return f"{name}.xlsx"


def _write_header(calc: Worksheet, kp: Worksheet, card: BalconyCardExport) -> None:
    if card.concrete_class:
        _write_input(calc, "FM7", _concrete_class_value(card.concrete_class))
    label = (card.concrete_label or "").strip()
    if label:
        _write_input(calc, "B10", label)
    customer = (card.customer_name or "").strip()
    if customer:
        _write_input(kp, "A12", customer)


def _concrete_class_value(concrete_class: str) -> int | float | str:
    key = concrete_class.strip()
    if key not in _CONCRETE_CLASS_CELLS:
        raise BalconyCardXlsxError(f"Неизвестный класс бетона: {concrete_class}")
    return _CONCRETE_CLASS_CELLS[key]


def _write_embeds(calc: Worksheet, embeds: list[BalconyExportEmbed]) -> None:
    by_row = {embed.template_row: embed for embed in embeds}
    for row in EMBED_ROWS:
        embed = by_row.get(row)
        if embed is None:
            continue
        name = (embed.name or "").strip()
        if name:
            _write_input(calc, f"B{row}", name)
        if embed.unit_price is None:
            continue
        addr = f"E{row}"
        if _is_formula(calc[addr].value):
            continue
        _write_input(calc, addr, float(embed.unit_price))


def _write_item(calc: Worksheet, index: int, item: BalconyExportItem) -> None:
    value_col, qty_col = mark_columns(index)
    _write_input(calc, f"{value_col}5", item.mark_name)
    _write_input(calc, f"{qty_col}4", int(item.qty))
    _write_input(calc, f"{value_col}10", float(item.concrete_m3))
    for row in ITEM_QTY_ROWS:
        raw = item.qty_by_row.get(row, 0) or 0
        _write_input(calc, f"{value_col}{row}", float(raw))


def _write_input(sheet: Worksheet, address: str, value: object) -> None:
    cell = sheet[address]
    if isinstance(cell, MergedCell):
        raise BalconyCardXlsxError(f"Нельзя писать в объединённую ячейку {address}.")
    if _is_formula(cell.value):
        raise BalconyCardXlsxError(f"Ячейка {address} содержит формулу и не перезаписывается.")
    cell.value = value


def _is_formula(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")

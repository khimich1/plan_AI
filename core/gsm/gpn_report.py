"""Pure parser for Gazprom Neft transaction .xlsx reports (no DB / no app.*)."""

from __future__ import annotations

import math
from datetime import date, datetime, time
from io import BytesIO
from typing import Any

import openpyxl

from core.gsm.transactions import (
    ParsedTxFile,
    ParsedTxRow,
    classify_service,
    norm_card,
)

_HEADER_MARKER = "Номер карты"
_FOOTER_MARKER = "Итого:"
_RECONCILE_EPS = 0.01

_COL_CARD = "Номер карты"
_COL_DATE = "Дата транзакции"
_COL_TIME = "Время транзакции"
_COL_PRODUCT = "Товар"
_COL_QTY = "Количество"
_COL_UNIT = "Единица измерения"
_COL_AMOUNT = "Сумма к оплате"
_COL_BRAND = "Принадлежность АЗС"
_COL_CITY = "Город АЗС"
_COL_ADDRESS = "Адрес АЗС"
_COL_COORDS = "Координаты"


class GpnParseError(Exception):
    """Workbook cannot be read or has no «Номер карты» header.

    The caller marks that one file ``ok: false`` and keeps the rest of the batch.
    A numeric card cell is not this error.
    """


def parse_gpn_xlsx(content: bytes, *, filename: str) -> ParsedTxFile:
    """Отчёт ГПН .xlsx → строки. Сторно остаётся отдельной строкой с минусом."""
    try:
        workbook = openpyxl.load_workbook(
            BytesIO(content),
            data_only=True,
            read_only=True,
        )
    except Exception as exc:
        raise GpnParseError(f"{filename}: не удалось прочитать xlsx") from exc
    try:
        return _parse_workbook(workbook, filename)
    finally:
        workbook.close()


def _parse_workbook(workbook: openpyxl.Workbook, filename: str) -> ParsedTxFile:
    try:
        sheet = workbook.worksheets[0]
    except IndexError as exc:
        raise GpnParseError(f"{filename}: в книге нет листов") from exc

    header_row: tuple[Any, ...] | None = None
    data_rows: list[tuple[int, tuple[Any, ...]]] = []
    seen_header = False
    for row_number, raw in enumerate(sheet.iter_rows(values_only=True), start=1):
        row = tuple(raw)
        first = _text(row[0] if row else None)
        if not seen_header:
            if first == _HEADER_MARKER:
                header_row = row
                seen_header = True
            continue
        if not first or first == _FOOTER_MARKER:
            if first == _FOOTER_MARKER:
                data_rows.append((row_number, row))
            break
        data_rows.append((row_number, row))

    if header_row is None:
        raise GpnParseError(
            f"{filename}: не найдена строка шапки «{_HEADER_MARKER}»"
        )

    columns = _header_index(header_row)
    warnings: list[str] = []
    rows: list[ParsedTxRow] = []
    sum_liters = 0.0
    sum_amount = 0.0
    footer_liters: float | None = None
    footer_amount: float | None = None

    for row_number, row in data_rows:
        if _text(_at(row, columns.get(_COL_CARD, 0))) == _FOOTER_MARKER or _text(
            row[0] if row else None
        ) == _FOOTER_MARKER:
            footer_liters = _number(_at(row, columns.get(_COL_QTY)))
            footer_amount = _number(_at(row, columns.get(_COL_AMOUNT)))
            continue

        card_number = _card_number(
            _at(row, columns.get(_COL_CARD, 0)),
            filename=filename,
            row_number=row_number,
            warnings=warnings,
        )
        if card_number is None:
            continue

        ts = _timestamp(
            _at(row, columns.get(_COL_DATE)),
            _at(row, columns.get(_COL_TIME)),
        )
        if ts is None:
            warnings.append(
                f"{filename}: строка {row_number}: нет даты транзакции, строка пропущена"
            )
            continue

        product = _text(_at(row, columns.get(_COL_PRODUCT)))
        service_type = classify_service(product)
        qty = _number(_at(row, columns.get(_COL_QTY)))
        amount = _number(_at(row, columns.get(_COL_AMOUNT))) or 0.0
        lat, lon, coord_warning = _coordinates(_at(row, columns.get(_COL_COORDS)))
        if coord_warning:
            warnings.append(f"{filename}: строка {row_number}: {coord_warning}")

        sum_liters += qty or 0.0
        sum_amount += amount
        rows.append(
            ParsedTxRow(
                ts=ts,
                card_number=card_number,
                service=product,
                service_type=service_type,
                fuel_grade=product if service_type == "fuel" else None,
                qty_liters=qty,
                amount=amount,
                unit=_text(_at(row, columns.get(_COL_UNIT))),
                brand=_text(_at(row, columns.get(_COL_BRAND))),
                city=_text(_at(row, columns.get(_COL_CITY))),
                raw_address=_text(_at(row, columns.get(_COL_ADDRESS))),
                lat=lat,
                lon=lon,
            )
        )

    sum_liters = round(sum_liters, 2)
    sum_amount = round(sum_amount, 2)
    if footer_liters is not None and abs(sum_liters - footer_liters) > _RECONCILE_EPS:
        warnings.append(
            f"{filename}: Кол-во {sum_liters:.2f} ≠ Итоги {footer_liters:.2f}"
        )
    if footer_amount is not None and abs(sum_amount - footer_amount) > _RECONCILE_EPS:
        warnings.append(
            f"{filename}: Сумма {sum_amount:.2f} ≠ Итоги {footer_amount:.2f}"
        )

    return ParsedTxFile(
        filename=filename,
        rows=tuple(rows),
        sum_liters=sum_liters,
        sum_amount=sum_amount,
        footer_liters=footer_liters,
        footer_amount=footer_amount,
        warnings=tuple(warnings),
    )


def _header_index(row: tuple[Any, ...]) -> dict[str, int]:
    found: dict[str, int] = {}
    for index, cell in enumerate(row):
        name = _text(cell)
        if name and name not in found:
            found[name] = index
    return found


def _at(row: tuple[Any, ...], index: int | None) -> Any:
    if index is None or index >= len(row):
        return None
    return row[index]


def _text(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return str(int(value))
        return str(value).strip()
    if isinstance(value, int):
        return str(value)
    return str(value).strip()


def _number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            return None
        return round(float(value), 2)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text or text in {"-", "—"}:
        return None
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def _card_number(
    value: Any,
    *,
    filename: str,
    row_number: int,
    warnings: list[str],
) -> str | None:
    """Whole numbers become digit strings via ``norm_card``. Fractions are skipped."""
    if isinstance(value, bool):
        warnings.append(
            f"{filename}: строка {row_number}: номер карты не целое число, строка пропущена"
        )
        return None
    if isinstance(value, (int, float)):
        whole = isinstance(value, int) or (
            isinstance(value, float) and math.isfinite(value) and value.is_integer()
        )
        if not whole:
            warnings.append(
                f"{filename}: строка {row_number}: номер карты не целое число, строка пропущена"
            )
            return None
        text = norm_card(value)
        if not text:
            warnings.append(
                f"{filename}: строка {row_number}: пустой номер карты, строка пропущена"
            )
            return None
        return text
    text = norm_card(value)
    if not text:
        warnings.append(
            f"{filename}: строка {row_number}: пустой номер карты, строка пропущена"
        )
        return None
    return text


def _timestamp(date_value: Any, time_value: Any) -> datetime | None:
    parsed = _parse_date_cell(date_value)
    if parsed is None:
        return None
    day, clock = parsed
    if clock is not None:
        return datetime.combine(day, clock)
    extra = _parse_time_cell(time_value)
    if extra is not None:
        return datetime.combine(day, extra)
    return datetime.combine(day, time.min)


def _parse_date_cell(value: Any) -> tuple[date, time | None] | None:
    if isinstance(value, datetime):
        clock = value.time().replace(microsecond=0)
        return value.date(), clock if clock != time.min else None
    if isinstance(value, date):
        return value, None
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    patterns = (
        ("%d.%m.%Y %H:%M:%S", True),
        ("%d.%m.%Y %H:%M", True),
        ("%Y-%m-%d %H:%M:%S", True),
        ("%Y-%m-%dT%H:%M:%S", True),
        ("%d.%m.%Y", False),
        ("%Y-%m-%d", False),
    )
    for fmt, has_time in patterns:
        try:
            parsed = datetime.strptime(text, fmt)
        except ValueError:
            continue
        clock = parsed.time().replace(microsecond=0) if has_time else None
        return parsed.date(), clock
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    clock = parsed.time().replace(microsecond=0)
    return parsed.date(), clock if clock != time.min else None


def _parse_time_cell(value: Any) -> time | None:
    if isinstance(value, datetime):
        return value.time().replace(microsecond=0)
    if isinstance(value, time):
        return value.replace(microsecond=0)
    if not isinstance(value, str):
        return None
    text = value.strip()
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    return None


def _coordinates(value: Any) -> tuple[float | None, float | None, str | None]:
    """Return lat, lon, and a warning when the cell is present but not a pair.

    An empty cell is not a warning: the transaction row is kept either way.
    """
    if value is None:
        return None, None, None
    if isinstance(value, str) and not value.strip():
        return None, None, None
    text = str(value).strip()
    parts = [part.strip() for part in text.split(",")]
    if len(parts) != 2:
        return None, None, f"неразобранные координаты «{text}»"
    try:
        lat = float(parts[0])
        lon = float(parts[1])
    except ValueError:
        return None, None, f"неразобранные координаты «{text}»"
    if not math.isfinite(lat) or not math.isfinite(lon):
        return None, None, f"неразобранные координаты «{text}»"
    return lat, lon, None

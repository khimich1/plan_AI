from __future__ import annotations

import logging
import sqlite3
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Mapping

from core.cargo_delivery_pricing import (
    cargo_delivery_trips_count,
    compute_fbs_lm_delivery,
    delivery_service_charge_rub,
    total_order_cargo_weight_kg,
)
from core.exceptions import PriceNotFoundError, UnpricedPlatesError
from core.bridge_pile_price_db import get_bridge_pile_price
from core.composite_pile_price_db import get_composite_pile_price
from core.fbs_price_db import get_fbs_price
from core.march_price_db import get_march_price, normalize_march_mark
from core.pile_price_db import get_pile_price
from core.price_db import length_m_to_price_length_dm
from core.kp_order_data import line_discount_percent
from core.step_price_db import get_step_price, normalize_step_mark

_log = logging.getLogger(__name__)

VAT_RATE = 0.22
# max(KP_offers.kp_id) в plita.db на момент включения формулы был 26.
VAT_PER_LINE_FROM_KP_ID = 27
_KOPECK = Decimal("0.01")
_VAT_INCLUDED_RATE = Decimal(22) / Decimal(122)


def _quantize_rub(amount: Decimal | float | int | str) -> Decimal:
    if isinstance(amount, Decimal):
        value = amount
    else:
        value = Decimal(str(amount))
    return value.quantize(_KOPECK, rounding=ROUND_HALF_UP)


def vat_included_from_line_sums(line_sums_rub: list[Decimal]) -> Decimal:
    """НДС «в том числе 22%»: round(сумма × 22/122) по строке, не сумма × 0,22."""
    total = Decimal("0.00")
    for amount in line_sums_rub:
        line = _quantize_rub(amount)
        total += (line * _VAT_INCLUDED_RATE).quantize(_KOPECK, rounding=ROUND_HALF_UP)
    return total


def uses_per_line_included_vat(kp_id: int | None) -> bool:
    """Новая формула для id начиная с порога и для расчёта ещё без номера."""
    return kp_id is None or kp_id >= VAT_PER_LINE_FROM_KP_ID


def coerce_fbs_lm_delivery_enabled(raw: Any) -> bool:
    """Флаг котла ФБС/ЛС/ЛМ: True только при явной отметке; None/0/пусто → False."""
    return _coerce_delivery_flag(raw)


def coerce_long_pile_delivery_enabled(raw: Any) -> bool:
    """Флаг длинных свай: True только при явной отметке; None/0/пусто → False."""
    return _coerce_delivery_flag(raw)


def coerce_delivery_sum_enabled(raw: Any) -> bool:
    """Флаг суммы доставки: True только при явной отметке; None/0/пусто → False."""
    return _coerce_delivery_flag(raw)


def manual_delivery_sum_rub(enabled: bool, raw: Any) -> float:
    """Введённая сумма, если флаг включён. Иначе 0, отрицательное отсекается до 0."""
    if not coerce_delivery_sum_enabled(enabled):
        return 0.0
    return round(max(0.0, float(raw or 0.0)), 2)


def _coerce_delivery_flag(raw: Any) -> bool:
    if isinstance(raw, bool):
        return raw
    if raw is None:
        return False
    if isinstance(raw, (int, float)):
        return int(raw) != 0
    text = str(raw).strip().lower()
    return text in {"1", "true", "yes", "on"}


def _resolve_plita_catalog_db_path(explicit: str | None, fallback_db_path: str) -> str:
    """Каталоги (сваи, веса ФБС/ЛС/ЛМ) живут в plita.db, не в pb.db."""
    if explicit:
        return explicit
    try:
        from core.config.settings import get_settings

        return str(get_settings().plita_db_path)
    except Exception:
        return fallback_db_path


def _resolve_pile_catalog_db_path(explicit: str | None, fallback_db_path: str) -> str:
    """Каталог свай живёт в plita.db, не в pb.db (прайс)."""
    return _resolve_plita_catalog_db_path(explicit, fallback_db_path)


def _resolve_weight_catalog_db_path(explicit: str | None, fallback_db_path: str) -> str:
    """Справочник весов ФБС/ЛС/ЛМ живёт в plita.db, не в pb.db."""
    return _resolve_plita_catalog_db_path(explicit, fallback_db_path)


def _pile_catalog_lookup(catalog_db_path: str):
    from core.pile_catalog import load_pile_catalog, resolve_catalog_for_mark

    entries = load_pile_catalog(catalog_db_path)
    return lambda mark: resolve_catalog_for_mark(mark, entries)


def _compute_pile_delivery_breakdown(
    order_data: list[dict[str, Any]],
    *,
    overrides: dict[str, int] | None,
    catalog_db_path: str,
):
    from core.pile_trip_pricing import compute_pile_trips

    return compute_pile_trips(
        order_data,
        overrides,
        _pile_catalog_lookup(catalog_db_path),
    )


def _long_pile_quote_rows(
    order_data: list[dict[str, Any]],
    *,
    overrides: dict[str, int] | None,
    catalog_db_path: str,
    tariffs: Any,
) -> tuple[Any, list[dict[str, Any]], list[str], float]:
    from core.pile_trip_pricing import compute_long_pile_groups, quote_long_pile_lengths

    split = compute_long_pile_groups(
        order_data,
        overrides,
        _pile_catalog_lookup(catalog_db_path),
    )
    quotes = quote_long_pile_lengths(split, tariffs)
    rows: list[dict[str, Any]] = []
    pending: list[str] = []
    total = 0.0
    for quote in quotes:
        if quote.pending_marks:
            pending.extend(quote.pending_marks)
        if quote.ready:
            total += quote.amount
        rows.append(
            {
                "length_key": quote.length_key,
                "trips": quote.trips,
                "trip_cost": quote.trip_cost,
                "pending_marks": list(quote.pending_marks),
                "ready": quote.ready,
                "amount": quote.amount,
                "qty": quote.qty,
            }
        )
    return split.short, rows, pending, round(total, 2)


def lookup_pile_price(
    mark: str,
    concrete_grade: str,
    *,
    db_path: str,
) -> float:
    """Return pile unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    price = get_pile_price(mark, concrete_grade, db_path)
    if price is None:
        raise PriceNotFoundError(
            f"Свая не найдена в прайсе: {mark}, {concrete_grade}"
        )
    return price


def lookup_step_price(
    mark: str,
    *,
    db_path: str,
) -> float:
    """Return stair-step unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    price = get_step_price(normalize_step_mark(mark), db_path)
    if price is None:
        raise PriceNotFoundError(f"Ступень не найдена в прайсе: {mark}")
    return price


def lookup_march_price(
    mark: str,
    concrete_grade: str,
    *,
    db_path: str,
) -> float:
    """Return stair-march unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    price = get_march_price(normalize_march_mark(mark), concrete_grade, db_path)
    if price is None:
        raise PriceNotFoundError(
            f"Марш не найден в прайсе: {mark}, {concrete_grade}"
        )
    return price


def lookup_bridge_pile_price(
    mark: str,
    concrete_grade: str,
    *,
    db_path: str,
) -> float:
    """Return bridge-pile unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    price = get_bridge_pile_price(mark, concrete_grade, db_path)
    if price is None:
        raise PriceNotFoundError(
            f"Мостовая свая не найдена в прайсе: {mark}, {concrete_grade}"
        )
    return price


def lookup_composite_pile_price(
    mark: str,
    concrete_grade: str,
    *,
    db_path: str,
) -> float:
    """Return composite-pile section unit price or raise ``PriceNotFoundError``."""
    price = get_composite_pile_price(mark, concrete_grade, db_path)
    if price is None:
        raise PriceNotFoundError(
            f"Секция составной сваи не найдена в прайсе: {mark}, {concrete_grade}"
        )
    return price


def lookup_fbs_price(
    mark: str,
    concrete_grade: str,
    *,
    db_path: str,
) -> float:
    """Return FBS unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    price = get_fbs_price(mark, concrete_grade, db_path)
    if price is None:
        raise PriceNotFoundError(
            f"ФБС не найден в прайсе: {mark}, {concrete_grade}"
        )
    return price


def lookup_plate_price(
    length_m: float,
    width_m: float,
    load_class: int = 800,
    *,
    db_path: str,
) -> float:
    """Return plate unit price from ``pb.db`` or raise ``PriceNotFoundError``."""
    _ = width_m  # width is part of the public contract for callers / future pricing rules
    try:
        length_dm = length_m_to_price_length_dm(length_m)
        load_code = int(load_class) // 100
        con = sqlite3.connect(db_path)
        try:
            cur = con.cursor()
            row = cur.execute(
                "SELECT price FROM prices WHERE length_dm = ? AND load_code = ?",
                (length_dm, load_code),
            ).fetchone()
        finally:
            con.close()
        if row is None or float(row[0]) <= 0:
            raise PriceNotFoundError(
                f"Цена не найдена: length_dm={length_dm}, load_code={load_code}"
            )
        return float(row[0])
    except PriceNotFoundError:
        raise
    except Exception as exc:
        _log.warning(
            "Ошибка получения цены (length_m=%s, load_class=%s): %s",
            length_m,
            load_class,
            exc,
            exc_info=True,
        )
        raise PriceNotFoundError(
            f"Ошибка получения цены для length_m={length_m}, load_class={load_class}"
        ) from exc


def _is_pile_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "pile"


def _is_step_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "step"


def _is_march_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "march"


def _is_bridge_pile_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "bridge_pile"


def _is_composite_pile_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "composite_pile"


def _is_fbs_item(item: dict[str, Any]) -> bool:
    return str(item.get("product_kind", "") or "").lower() == "fbs"


def is_pile_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is a pile position (empty list → False)."""
    return bool(order_data) and all(_is_pile_item(item) for item in order_data)


def is_step_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is a stair-step position (empty list → False)."""
    return bool(order_data) and all(_is_step_item(item) for item in order_data)


def is_march_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is a stair-march position (empty list → False)."""
    return bool(order_data) and all(_is_march_item(item) for item in order_data)


def is_bridge_pile_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is a bridge-pile position (empty list → False)."""
    return bool(order_data) and all(_is_bridge_pile_item(item) for item in order_data)


def is_composite_pile_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is a composite-pile section (empty list → False)."""
    return bool(order_data) and all(_is_composite_pile_item(item) for item in order_data)


def is_fbs_order(order_data: list[dict[str, Any]]) -> bool:
    """True when every line is an FBS position (empty list → False)."""
    return bool(order_data) and all(_is_fbs_item(item) for item in order_data)


def position_label(item: dict[str, Any]) -> str:
    if _is_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        if mark:
            return f"{mark} ({grade})"
        return f"Свая ({grade})"

    if _is_bridge_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        if mark:
            return f"{mark} ({grade})"
        return f"Мостовая свая ({grade})"

    if _is_composite_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        if mark:
            return f"{mark} ({grade})"
        return f"Составная свая ({grade})"

    if _is_fbs_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        if mark:
            return f"{mark} ({grade})"
        return f"ФБС ({grade})"

    if _is_march_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        if mark:
            return f"{mark} ({grade})"
        return f"Марш ({grade})"

    if _is_step_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        return mark or "Ступень"

    name = str(item.get("name", "") or "").strip()
    if name:
        return name
    length_m = item.get("length_m", 0)
    width_m = item.get("width_m", 0)
    load_class = int(item.get("load_class", 800) or 800)
    return f"ПБ {length_m}-{width_m}-{load_class // 100}п"


def _stored_unit_price_is_positive(item: Mapping[str, Any]) -> bool:
    price = item.get("unit_price")
    if isinstance(price, bool) or not isinstance(price, (int, float)):
        return False
    return float(price) > 0


def lines_without_positive_price(
    order_data: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Строки без положительной unit_price. Число в прайсе строку не оценивает."""
    return [
        item
        for item in order_data
        if isinstance(item, dict) and not _stored_unit_price_is_positive(item)
    ]


def _lookup_catalog_price(item: Mapping[str, Any], *, db_path: str) -> float:
    if _is_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        return lookup_pile_price(mark, grade, db_path=db_path)
    if _is_bridge_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        return lookup_bridge_pile_price(mark, grade, db_path=db_path)
    if _is_composite_pile_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        return lookup_composite_pile_price(mark, grade, db_path=db_path)
    if _is_fbs_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        return lookup_fbs_price(mark, grade, db_path=db_path)
    if _is_march_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        grade = str(item.get("concrete_grade") or "B25").strip()
        return lookup_march_price(mark, grade, db_path=db_path)
    if _is_step_item(item):
        mark = str(item.get("mark") or item.get("name") or "").strip()
        return lookup_step_price(mark, db_path=db_path)
    length_m = float(item.get("length_m", 0) or 0)
    width_m = float(item.get("width_m", 0) or 0)
    load_class = int(item.get("load_class", 800) or 800)
    return lookup_plate_price(length_m, width_m, load_class, db_path=db_path)


def has_unpriced_lines(
    order_data: list[dict[str, Any]],
    *,
    db_path: str,
) -> bool:
    """True, если строка без положительной своей цены и прайс её не закрывает.

    Уже записанная положительная ``unit_price`` (в том числе договорная) считается
    ценой и в спрос не попадает. ``0.0`` ценой не является.
    """
    for item in order_data:
        if not isinstance(item, dict):
            continue
        if _stored_unit_price_is_positive(item):
            continue
        try:
            catalog_price = _lookup_catalog_price(item, db_path=db_path)
        except PriceNotFoundError:
            return True
        if catalog_price <= 0:
            return True
    return False


def collect_unpriced_positions(
    order_data: list[dict[str, Any]],
    *,
    db_path: str,
) -> list[str]:
    unpriced: list[str] = []
    seen: set[str] = set()
    for item in order_data:
        if item.get("unit_price") is not None:
            continue
        try:
            if _is_pile_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                grade = str(item.get("concrete_grade") or "B25").strip()
                lookup_pile_price(mark, grade, db_path=db_path)
            elif _is_bridge_pile_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                grade = str(item.get("concrete_grade") or "B25").strip()
                lookup_bridge_pile_price(mark, grade, db_path=db_path)
            elif _is_composite_pile_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                grade = str(item.get("concrete_grade") or "B25").strip()
                lookup_composite_pile_price(mark, grade, db_path=db_path)
            elif _is_fbs_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                grade = str(item.get("concrete_grade") or "B25").strip()
                lookup_fbs_price(mark, grade, db_path=db_path)
            elif _is_march_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                grade = str(item.get("concrete_grade") or "B25").strip()
                lookup_march_price(mark, grade, db_path=db_path)
            elif _is_step_item(item):
                mark = str(item.get("mark") or item.get("name") or "").strip()
                lookup_step_price(mark, db_path=db_path)
            else:
                length_m = float(item.get("length_m", 0) or 0)
                width_m = float(item.get("width_m", 0) or 0)
                load_class = int(item.get("load_class", 800) or 800)
                lookup_plate_price(length_m, width_m, load_class, db_path=db_path)
        except PriceNotFoundError:
            label = position_label(item)
            if label not in seen:
                seen.add(label)
                unpriced.append(label)
    return unpriced


def ensure_order_priced(
    order_data: list[dict[str, Any]],
    *,
    db_path: str,
) -> None:
    positions = collect_unpriced_positions(order_data, db_path=db_path)
    if positions:
        _log.warning("Непрорасценённые позиции: %s", positions)
        raise UnpricedPlatesError(positions)


def format_phone(phone: str) -> str:
    """Форматирует телефон в вид +7 (XXX) XXX-XX-XX."""
    if not phone:
        return ""

    digits = "".join(filter(str.isdigit, phone))
    if digits.startswith("7") and len(digits) == 11:
        return f"+7 ({digits[1:4]}) {digits[4:7]}-{digits[7:9]}-{digits[9:11]}"
    return digits


def calculate_total_cost(
    order_data: list[dict[str, Any]],
    discount_percent: float = 0,
    logistics_cost: float = 0,
    *,
    db_path: str,
    require_all_priced: bool = True,
    pile_logistics_cost: float = 0,
    pile_trip_overrides: dict[str, int] | None = None,
    pile_catalog_db_path: str | None = None,
    fbs_lm_delivery_enabled: bool = False,
    weight_catalog_db_path: str | None = None,
    long_pile_delivery_enabled: bool = False,
    long_pile_delivery: Any = None,
    kp_id: int | None = None,
    delivery_sum_enabled: bool = False,
    delivery_sum_rub: float = 0,
) -> dict[str, Any]:
    """
    Рассчитывает общую стоимость заказа.

    unit_price в позициях считается уже с НДС. Скидка берётся из процента строки,
    пустая колонка — процент шапки, без обрезки до 0…100. Доставка в множитель не входит.
    Итого к оплате: сумма изделий после скидки + услуга по доставке грузов.
    Без флага суммы это стоимость рейса × число машин. С флагом котлы в
    деньгах равны 0, а доставка — округлённая delivery_sum_rub.

    НДС: для kp_id ниже VAT_PER_LINE_FROM_KP_ID — плиты после скидки × VAT_RATE,
    доставка в базу не входит. Для нового id и расчёта без номера — НДС по
    напечатанным строкам (изделия и доставка), round(сумма × 22/122) на строку.

    subtotal = total_with_vat - vat_amount (согласованная разбивка для документов и архива).
    """
    if require_all_priced:
        ensure_order_priced(order_data, db_path=db_path)
    total_qty = 0
    plates_total_with_vat = 0.0
    product_line_sums: list[Decimal] = []
    header_percent = float(discount_percent or 0.0)

    for item in order_data:
        qty = item.get("qty", 0)

        if "unit_price" in item and item["unit_price"] is not None:
            unit_price = item["unit_price"]
        elif not require_all_priced:
            unit_price = 0.0
        elif _is_pile_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            grade = str(item.get("concrete_grade") or "B25").strip()
            unit_price = lookup_pile_price(mark, grade, db_path=db_path)
        elif _is_bridge_pile_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            grade = str(item.get("concrete_grade") or "B25").strip()
            unit_price = lookup_bridge_pile_price(mark, grade, db_path=db_path)
        elif _is_composite_pile_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            grade = str(item.get("concrete_grade") or "B25").strip()
            unit_price = lookup_composite_pile_price(mark, grade, db_path=db_path)
        elif _is_fbs_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            grade = str(item.get("concrete_grade") or "B25").strip()
            unit_price = lookup_fbs_price(mark, grade, db_path=db_path)
        elif _is_march_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            grade = str(item.get("concrete_grade") or "B25").strip()
            unit_price = lookup_march_price(mark, grade, db_path=db_path)
        elif _is_step_item(item):
            mark = str(item.get("mark") or item.get("name") or "").strip()
            unit_price = lookup_step_price(mark, db_path=db_path)
        else:
            length_m = item.get("length_m", 0)
            width_m = item.get("width_m", 0)
            load_class = item.get("load_class", 800)
            unit_price = lookup_plate_price(
                length_m, width_m, load_class, db_path=db_path
            )

        line_percent = line_discount_percent(item, header_percent)
        discount_factor = 1.0 - line_percent / 100.0
        discounted_price = float(unit_price) * discount_factor
        item_cost = discounted_price * qty

        total_qty += qty
        plates_total_with_vat += item_cost
        product_line_sums.append(_quantize_rub(item_cost))

    trip_cost = max(0.0, float(logistics_cost or 0.0))
    cargo_kg = total_order_cargo_weight_kg(order_data, product_types={"plates"})
    plate_delivery_total = delivery_service_charge_rub(trip_cost, cargo_kg)

    pile_trip = max(0.0, float(pile_logistics_cost or 0.0))
    catalog_path = _resolve_pile_catalog_db_path(pile_catalog_db_path, db_path)
    long_enabled = coerce_long_pile_delivery_enabled(long_pile_delivery_enabled)
    long_pile_lengths: list[dict[str, Any]] = []
    long_pile_pending_marks: list[str] = []
    long_pile_delivery_total = 0.0
    if long_enabled:
        pile_breakdown, long_pile_lengths, long_pile_pending_marks, long_pile_delivery_total = (
            _long_pile_quote_rows(
                order_data,
                overrides=pile_trip_overrides,
                catalog_db_path=catalog_path,
                tariffs=long_pile_delivery,
            )
        )
    else:
        pile_breakdown = _compute_pile_delivery_breakdown(
            order_data,
            overrides=pile_trip_overrides,
            catalog_db_path=catalog_path,
        )
    pile_delivery_total = (
        round(pile_trip * pile_breakdown.total_trips, 2) if pile_breakdown.ready else 0.0
    )
    fbs_lm_delivery_total = 0.0
    fbs_lm_cargo_kg = 0.0
    fbs_lm_trips = 0
    fbs_lm_delivery_ready = True
    fbs_lm_pending_marks: list[str] = []
    if fbs_lm_delivery_enabled:
        weight_path = _resolve_weight_catalog_db_path(weight_catalog_db_path, db_path)
        fbs_lm_breakdown = compute_fbs_lm_delivery(
            order_data,
            trip_cost=trip_cost,
            catalog_db_path=weight_path,
        )
        fbs_lm_cargo_kg = fbs_lm_breakdown.cargo_kg
        fbs_lm_trips = fbs_lm_breakdown.trips
        fbs_lm_delivery_ready = fbs_lm_breakdown.ready
        fbs_lm_pending_marks = list(fbs_lm_breakdown.pending_marks)
        fbs_lm_delivery_total = (
            round(trip_cost * fbs_lm_breakdown.trips, 2) if fbs_lm_breakdown.ready else 0.0
        )
    delivery_sum_on = coerce_delivery_sum_enabled(delivery_sum_enabled)
    applied_delivery_sum = manual_delivery_sum_rub(delivery_sum_on, delivery_sum_rub)
    if delivery_sum_on:
        plate_delivery_total = 0.0
        pile_delivery_total = 0.0
        fbs_lm_delivery_total = 0.0
        long_pile_delivery_total = 0.0
        delivery_total = applied_delivery_sum
    else:
        delivery_total = (
            plate_delivery_total
            + pile_delivery_total
            + fbs_lm_delivery_total
            + long_pile_delivery_total
        )
    total_with_vat = round(plates_total_with_vat + delivery_total, 2)
    plate_trips = cargo_delivery_trips_count(cargo_kg)
    if uses_per_line_included_vat(kp_id):
        delivery_lines = kp_delivery_export_lines(
            {
                "plate_delivery_total": plate_delivery_total,
                "pile_delivery_total": pile_delivery_total,
                "fbs_lm_delivery_total": fbs_lm_delivery_total,
                "pile_delivery_ready": pile_breakdown.ready,
                "fbs_lm_delivery_ready": fbs_lm_delivery_ready,
                "long_pile_lengths": long_pile_lengths,
                "long_pile_delivery_enabled": long_enabled,
                "plate_trips": plate_trips,
                "pile_trips": pile_breakdown.total_trips,
                "fbs_lm_trips": fbs_lm_trips,
                "delivery_sum_enabled": delivery_sum_on,
                "delivery_sum_rub": applied_delivery_sum,
            },
            plate_trip_cost=trip_cost,
            pile_trip_cost=pile_trip,
        )
        line_sums = list(product_line_sums)
        line_sums.extend(_quantize_rub(line["amount"]) for line in delivery_lines)
        vat_amount = float(vat_included_from_line_sums(line_sums))
    else:
        vat_amount = round(plates_total_with_vat * VAT_RATE, 2)
    subtotal = round(total_with_vat - vat_amount, 2)
    return {
        "total_qty": total_qty,
        "subtotal": subtotal,
        "vat_amount": vat_amount,
        "total_with_vat": total_with_vat,
        "plate_delivery_total": plate_delivery_total,
        "pile_delivery_total": pile_delivery_total,
        "pile_trips": pile_breakdown.total_trips,
        "pile_trip_pending_marks": list(pile_breakdown.pending_marks),
        "pile_delivery_ready": pile_breakdown.ready,
        "plate_trips": plate_trips,
        "fbs_lm_delivery_total": fbs_lm_delivery_total,
        "fbs_lm_cargo_kg": fbs_lm_cargo_kg,
        "fbs_lm_trips": fbs_lm_trips,
        "fbs_lm_delivery_ready": fbs_lm_delivery_ready,
        "fbs_lm_pending_marks": fbs_lm_pending_marks,
        "long_pile_delivery_enabled": long_enabled,
        "long_pile_delivery_total": long_pile_delivery_total,
        "long_pile_lengths": long_pile_lengths,
        "long_pile_pending_marks": long_pile_pending_marks,
        "delivery_sum_enabled": delivery_sum_on,
        "delivery_sum_rub": applied_delivery_sum,
    }


def _long_pile_export_rows(totals: Mapping[str, Any]) -> list[dict[str, Any]]:
    from core.pile_trip_pricing import format_long_pile_delivery_label

    rows: list[dict[str, Any]] = []
    raw_rows = totals.get("long_pile_lengths") or []
    if not isinstance(raw_rows, list):
        return rows
    for row in raw_rows:
        if not isinstance(row, Mapping):
            continue
        amount = float(row.get("amount") or 0.0)
        if not row.get("ready") or amount <= 0:
            continue
        length_key = int(row.get("length_key") or 0)
        trip_cost = row.get("trip_cost")
        rows.append(
            {
                "label": format_long_pile_delivery_label(length_key),
                "trips": int(row.get("trips") or 0),
                "unit_price": max(0.0, float(trip_cost or 0.0)),
                "amount": amount,
            }
        )
    return rows


def kp_delivery_export_lines(
    totals: Mapping[str, Any],
    *,
    plate_trip_cost: float,
    pile_trip_cost: float,
) -> list[dict[str, Any]]:
    """Строки доставки для PDF/XLSX: плиты, сваи, длинные сваи и/или ФБС/ЛС/ЛМ.

    При включённой сумме доставки — одна строка, если сумма больше нуля.
    """
    if coerce_delivery_sum_enabled(totals.get("delivery_sum_enabled")):
        amount = manual_delivery_sum_rub(True, totals.get("delivery_sum_rub"))
        if amount <= 0:
            return []
        return [
            {
                "label": "Услуга по доставке грузов",
                "trips": 1,
                "unit_price": amount,
                "amount": amount,
                "unit": "",
            }
        ]
    plate_amount = float(totals.get("plate_delivery_total") or 0.0)
    pile_amount = float(totals.get("pile_delivery_total") or 0.0)
    fbs_amount = float(totals.get("fbs_lm_delivery_total") or 0.0)
    pile_ready = bool(totals.get("pile_delivery_ready", True))
    fbs_ready = bool(totals.get("fbs_lm_delivery_ready", True))
    long_rows = _long_pile_export_rows(totals)
    show_pile = pile_ready and pile_amount > 0
    show_plate = plate_amount > 0
    show_fbs = fbs_ready and fbs_amount > 0
    show_long = bool(long_rows)
    plate_label = (
        "Доставка плит"
        if (show_pile or show_fbs or show_long)
        else "Услуга по доставке грузов"
    )
    fbs_label = (
        "Доставка ФБС/ЛС/ЛМ"
        if (show_plate or show_pile or show_long)
        else "Услуга по доставке грузов"
    )
    long_enabled = bool(totals.get("long_pile_delivery_enabled"))
    if long_enabled and not (show_plate or show_fbs or show_long):
        pile_label = "Услуга по доставке грузов"
    else:
        pile_label = "Доставка свай"
    lines: list[dict[str, Any]] = []
    if show_plate:
        lines.append(
            {
                "label": plate_label,
                "trips": int(totals.get("plate_trips") or 0),
                "unit_price": max(0.0, float(plate_trip_cost or 0.0)),
                "amount": plate_amount,
            }
        )
    if show_pile:
        lines.append(
            {
                "label": pile_label,
                "trips": int(totals.get("pile_trips") or 0),
                "unit_price": max(0.0, float(pile_trip_cost or 0.0)),
                "amount": pile_amount,
            }
        )
    lines.extend(long_rows)
    if show_fbs:
        lines.append(
            {
                "label": fbs_label,
                "trips": int(totals.get("fbs_lm_trips") or 0),
                "unit_price": max(0.0, float(plate_trip_cost or 0.0)),
                "amount": fbs_amount,
            }
        )
    return lines

"""Отпечаток состава плит, сборка дорожек из черновика и выбор метров котировки.

Сборка читает уже посчитанный план резов. Оптимизатор и PDF схемы не вызываются.
"""

from __future__ import annotations

import json
import logging
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from core.config.constants import TRACK_LENGTH_M
from core.domain.plate_order import PlateOrder, normalize_load_code
from core.optimization.layout_runtime_snapshot import (
    build_layout_runtime_snapshot_from_plate_order_context,
)
from core.plate_order_context import PlateOrderContext
from core.visualization.layout import split_sequence_into_tracks
from viz_modules.layout_sequence.builder import build_layout_sequence

logger = logging.getLogger(__name__)

_NON_PLATE_KINDS = frozenset(
    {
        "pile",
        "piles",
        "fbs",
        "step",
        "steps",
        "march",
        "marches",
        "bridge_pile",
        "bridge_piles",
        "composite_pile",
        "composite_piles",
    }
)


def plate_fingerprint(plates: Sequence[Mapping]) -> str:
    """Каноническая строка мультимножества живых плитных строк. Порядок не важен."""
    rows = [
        [length, width, qty, load]
        for length, width, qty, load in _live_plate_rows(plates)
    ]
    rows.sort()
    return json.dumps(rows, ensure_ascii=False, separators=(",", ":"))


def sum_plate_length_m(plates: Sequence[Mapping]) -> float:
    """Сумма length × qty по тем же живым плитным строкам, что и отпечаток."""
    total = 0.0
    for length, _width, qty, _load in _live_plate_rows(plates, rounded=False):
        total += length * qty
    return total


def quote_length_m(
    *,
    plates: Sequence[Mapping],
    packed_m: float | None,
    fingerprint: str | None,
) -> tuple[float, str]:
    """Возвращает (метры, 'snapshot' | 'plate_sum')."""
    live = plate_fingerprint(plates)
    if (
        fingerprint
        and fingerprint == live
        and packed_m is not None
        and packed_m > 0
    ):
        return float(packed_m), "snapshot"
    return sum_plate_length_m(plates), "plate_sum"


def _live_plate_rows(
    plates: Sequence[Mapping],
    *,
    rounded: bool = True,
) -> list[tuple[float, float, int, int | float]]:
    rows: list[tuple[float, float, int, int | float]] = []
    for plate in plates:
        if not isinstance(plate, Mapping) or _is_non_plate(plate):
            continue
        length = _float_field(plate, "length_m", "length")
        width = _float_field(plate, "width_m", "width")
        load = _load_class(plate)
        qty = _positive_qty(plate.get("qty"))
        if length is None or width is None or load is None or qty is None:
            continue
        if rounded:
            length = round(length, 3)
            width = round(width, 3)
        rows.append((length, width, qty, load))
    return rows


def _is_non_plate(plate: Mapping) -> bool:
    for key in ("product_kind", "product_type"):
        kind = str(plate.get(key) or "").strip().lower()
        if kind in _NON_PLATE_KINDS:
            return True
    return False


def _float_field(plate: Mapping, *keys: str) -> float | None:
    for key in keys:
        if key not in plate or plate[key] is None or plate[key] == "":
            continue
        try:
            return float(plate[key])
        except (TypeError, ValueError):
            return None
    return None


def _load_class(plate: Mapping) -> int | float | None:
    raw = None
    for key in ("load_class", "load_code", "load"):
        if key in plate and plate[key] is not None and plate[key] != "":
            raw = plate[key]
            break
    if raw is None:
        return None
    try:
        value = float(raw)
    except (TypeError, ValueError):
        return None
    if abs(value - round(value)) < 1e-6:
        return int(round(value))
    return round(value, 1)


@dataclass(frozen=True, slots=True)
class LayoutSnapshot:
    """Метры укладки, число дорожек и отпечаток. Пустой снимок — все три поля None."""

    packed_m: float | None
    track_count: int | None
    fingerprint: str | None
    empty_reason: str | None = None


def plate_rows_from_order(order: Mapping[str, Any] | PlateOrder) -> list[dict[str, Any]]:
    """Живые плитные строки заказа: длина, ширина, количество, класс нагрузки."""
    return _rows_from_order(_coerce_order(order))


def build_layout_snapshot(
    order: Mapping[str, Any] | PlateOrder,
    optimization: Mapping[str, Any] | None,
) -> LayoutSnapshot:
    """Собрать снимок из order + optimization черновика. Ошибка раскладки не летит наружу."""
    try:
        plate_order = _coerce_order(order)
        fingerprint = plate_fingerprint(_rows_from_order(plate_order))
        tracks = _tracks_from_draft(plate_order, optimization)
    except Exception as exc:
        logger.warning("снимок укладки пуст: %s", exc)
        return LayoutSnapshot(None, None, None, empty_reason=str(exc))
    if not tracks:
        return LayoutSnapshot(None, None, None, empty_reason="пустой план")
    packed_m = sum(float(track.get("length") or 0) for track in tracks)
    if packed_m <= 0:
        return LayoutSnapshot(None, None, None, empty_reason="нулевые метры")
    return LayoutSnapshot(
        packed_m=float(packed_m),
        track_count=len(tracks),
        fingerprint=fingerprint,
    )


def _coerce_order(order: Mapping[str, Any] | PlateOrder) -> PlateOrder:
    if type(order) is PlateOrder:
        return order
    if isinstance(order, Mapping):
        return PlateOrder.from_dict(dict(order))
    raise TypeError(f"неизвестный заказ: {type(order).__name__}")


def _rows_from_order(order: PlateOrder) -> list[dict[str, Any]]:
    """Строки плит из plate_load_details. Нагрузка заказа — код, в отпечатке — класс."""
    rows: list[dict[str, Any]] = []
    for key, qty in order.plate_load_details.items():
        length, width, load = key[0], key[1], key[2]
        code = normalize_load_code(load, default=8)
        rows.append(
            {
                "length_m": float(length),
                "width_m": float(width),
                "qty": qty,
                "load_class": int(round(float(code) * 100)),
                "product_type": "plates",
            }
        )
    return rows


def _tracks_from_draft(
    order: PlateOrder,
    optimization: Mapping[str, Any] | None,
) -> list[dict[str, Any]]:
    opt = optimization if isinstance(optimization, Mapping) else {}
    ctx = PlateOrderContext.fresh_empty()
    ctx.hydrate_from_order(order)
    ctx.load_optimization_snapshot(
        optimization_result=_mapping_or_none(opt.get("optimization_result")),
        plan_by_load=_mapping_or_none(opt.get("plan_by_load")),
        load_to_reinforcement_map=_mapping_or_none(opt.get("load_to_reinforcement_map")),
    )
    runtime = build_layout_runtime_snapshot_from_plate_order_context(ctx)
    sequence = build_layout_sequence(runtime=runtime)
    if not sequence:
        return []
    tracks = split_sequence_into_tracks(sequence, TRACK_LENGTH_M) or []
    return list(tracks)


def _mapping_or_none(value: Any) -> dict | None:
    if value is None:
        return None
    if isinstance(value, Mapping):
        return dict(value)
    raise TypeError(f"ожидался объект плана, получено {type(value).__name__}")


def _positive_qty(raw: object) -> int | None:
    try:
        qty = float(raw)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return None
    if qty <= 0 or abs(qty - round(qty)) > 1e-6:
        return None
    return int(round(qty))

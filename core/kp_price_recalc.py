"""Пересчёт строк КП после цены экономиста. Без новой оптимизации и без сметы производства."""

from __future__ import annotations

from core.catalog_price_demand import (
    KIND_PLATE,
    cell_for_item,
)
from core.price_db import length_m_to_price_length_dm
from core.plate_runtime_state import new_plate_mutable_runtime_empty
from viz_modules.procurement import build_price_rows
from viz_modules.procurement.ports import ProcurementDeps


def line_matches_cell(item: dict, product_kind: str, cell_key: str) -> bool:
    identity = cell_for_item(item)
    if identity is None:
        return False
    kind, key, _label = identity
    return kind == product_kind and key == cell_key


def unit_price_for_line(item: dict, product_kind: str, catalog_price: float) -> float:
    if product_kind == KIND_PLATE:
        # В поле экономист пишет цену плиты 1,2 м; в строку КП попадает доля ширины и рез.
        return _plate_client_unit_price(item, catalog_price)
    return float(catalog_price)


def _plate_client_unit_price(item: dict, catalog_price: float) -> float:
    length_m = float(item.get("length_m") or 0)
    width_m = float(item.get("width_m") or 0)
    load_class = int(item.get("load_class") or 800)
    load_code = load_class // 100
    length_raw = str(item.get("length_dm_raw") or "").strip() or str(
        length_m_to_price_length_dm(length_m)
    )
    qty = int(item.get("qty") or 0)
    details = {
        (length_m, width_m, float(load_code), length_raw): max(qty, 1),
    }
    deps = ProcurementDeps(
        db_path=":memory:",
        get_price=lambda _length_m, _load_code, _db_path: float(catalog_price),
        get_raw_material_cost=lambda _plate_name, _db_path: None,
        get_reinforcement=(
            lambda _length_m, _load_code, source="erm", db_path=":memory:", allow_fallback=True: None
        ),
    )
    rows, _total = build_price_rows(
        {},
        deps=deps,
        plate_load_details=details,
        runtime=new_plate_mutable_runtime_empty(),
    )
    if not rows:
        return 0.0
    return _money(rows[0][7])


def _money(cell: object) -> float:
    return float(str(cell).replace(" ", "").replace("\u00a0", "").replace(",", "."))

"""Клиентская смета не подменяет отсутствующую цену плиты стоимостью реза."""

from __future__ import annotations

import pytest

from core.config.constants import LONG_CUT_PRICE_PER_M
from core.plate_runtime_state import new_plate_mutable_runtime_empty
from viz_modules.procurement import build_price_rows
from viz_modules.procurement.ports import ProcurementDeps

_LENGTH_M = 1.3
_WIDTH_M = 0.26
_LOAD = 8
_DETAILS = {(_LENGTH_M, _WIDTH_M, float(_LOAD), "13"): 2}
_CATALOG_1_2M = 1200.0


def _deps(price: float | None) -> ProcurementDeps:
    return ProcurementDeps(
        db_path=":memory:",
        get_price=lambda length_m, load_code, db_path: price,
        get_raw_material_cost=lambda plate_name, db_path: None,
        get_reinforcement=lambda length_m, load_code, source="erm", db_path=":memory:", allow_fallback=True: None,
    )


def _money(cell: object) -> float:
    return float(str(cell).replace(" ", "").replace(",", "."))


def _rows(price: float | None, price_table: dict | None = None) -> tuple[list, float]:
    runtime = new_plate_mutable_runtime_empty()
    return build_price_rows(
        price_table or {},
        deps=_deps(price),
        plate_load_details=_DETAILS,
        runtime=runtime,
    )


def test_missing_base_price_does_not_bill_the_longitudinal_cut() -> None:
    rows, total = _rows(None)

    assert len(rows) == 1
    assert _money(rows[0][7]) == pytest.approx(0.0)
    assert _money(rows[0][8]) == pytest.approx(0.0)
    assert total == pytest.approx(0.0)


def test_zero_base_price_without_xlsx_fallback_stays_zero() -> None:
    rows, total = _rows(0.0)

    assert _money(rows[0][7]) == pytest.approx(0.0)
    assert total == pytest.approx(0.0)


def test_priced_narrow_plate_keeps_width_share_and_longitudinal_cut() -> None:
    rows, _total = _rows(_CATALOG_1_2M)

    width_share = _CATALOG_1_2M * (_WIDTH_M / 1.2)
    cut = LONG_CUT_PRICE_PER_M * _LENGTH_M
    assert _money(rows[0][7]) == pytest.approx(width_share + cut)
    assert _money(rows[0][8]) == pytest.approx((width_share + cut) * 2)


def test_xlsx_fallback_still_prices_when_db_price_is_missing() -> None:
    rows, _total = _rows(None, price_table={13: {8: _CATALOG_1_2M}})

    width_share = _CATALOG_1_2M * (_WIDTH_M / 1.2)
    cut = LONG_CUT_PRICE_PER_M * _LENGTH_M
    assert _money(rows[0][7]) == pytest.approx(width_share + cut)

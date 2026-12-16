"""Отпечаток v1, выбор метров и сборка дорожек из черновика. ILP не вызывается."""

from __future__ import annotations

import core.optimization.orchestrator as optimization_orchestrator
import core.visualization as visualization
from core.domain.plate_order import PlateOrder
from core.production.layout_snapshot import (
    LayoutSnapshot,
    build_layout_snapshot,
    plate_fingerprint,
    quote_length_m,
)


def _plate(**overrides: object) -> dict:
    row = {
        "length_m": 6.0,
        "width_m": 1.2,
        "qty": 2,
        "load_class": 800,
        "concrete_grade": "М400",
    }
    row.update(overrides)
    return row


def test_fingerprint_ignores_row_order_and_concrete_grade() -> None:
    first = _plate(length_m=6.0, width_m=1.2, qty=2, load_class=800, concrete_grade="М400")
    second = _plate(length_m=4.2, width_m=0.32, qty=1, load_class=1000, concrete_grade="М500")
    other_grade = dict(second)
    other_grade["concrete_grade"] = "М600"

    assert plate_fingerprint([first, second]) == plate_fingerprint([other_grade, first])


def test_fingerprint_skips_non_plates_and_zero_qty() -> None:
    live = _plate()
    extras = [
        {"product_type": "piles", "qty": 3, "mark": "С60.30", "length_m": 6.0},
        {"product_kind": "fbs", "qty": 2, "mark": "ФБС24"},
        {"product_type": "steps", "qty": 4, "mark": "ЛС"},
        {"product_kind": "march", "qty": 1, "mark": "ЛМ"},
        _plate(qty=0),
    ]

    assert plate_fingerprint([*extras, live]) == plate_fingerprint([live])


def test_fingerprint_changes_when_length_width_qty_or_load_changes() -> None:
    base = plate_fingerprint([_plate()])

    assert plate_fingerprint([_plate(length_m=6.5)]) != base
    assert plate_fingerprint([_plate(width_m=1.0)]) != base
    assert plate_fingerprint([_plate(qty=3)]) != base
    assert plate_fingerprint([_plate(load_class=1000)]) != base


def test_fingerprint_rounds_length_and_width_to_3_decimals() -> None:
    exact = plate_fingerprint([_plate(length_m=6.0, width_m=1.2)])
    noisy = plate_fingerprint([_plate(length_m=6.0004, width_m=1.1996)])

    assert noisy == exact


def test_quote_uses_snapshot_when_fingerprint_matches_and_packed_positive() -> None:
    plates = [_plate(length_m=6.0, qty=2), {"product_type": "piles", "qty": 1}]
    fingerprint = plate_fingerprint(plates)

    meters, source = quote_length_m(plates=plates, packed_m=9.5, fingerprint=fingerprint)

    assert meters == 9.5
    assert source == "snapshot"


def test_quote_falls_back_to_plate_sum_without_live_snapshot() -> None:
    plates = [
        _plate(length_m=6.0, qty=2),
        _plate(length_m=4.0, qty=1, load_class=1000),
        {"product_type": "fbs", "qty": 5, "length_m": 2.4},
        _plate(qty=0, length_m=9.0),
    ]
    live = plate_fingerprint(plates)

    assert quote_length_m(plates=plates, packed_m=None, fingerprint=live) == (16.0, "plate_sum")
    assert quote_length_m(plates=plates, packed_m=0, fingerprint=live) == (16.0, "plate_sum")
    assert quote_length_m(plates=plates, packed_m=-1, fingerprint=live) == (16.0, "plate_sum")
    assert quote_length_m(plates=plates, packed_m=9.5, fingerprint=None) == (16.0, "plate_sum")
    assert quote_length_m(plates=plates, packed_m=9.5, fingerprint="") == (16.0, "plate_sum")
    assert quote_length_m(plates=plates, packed_m=9.5, fingerprint="broken") == (16.0, "plate_sum")


def _solid_draft() -> tuple[dict, dict]:
    order = PlateOrder(
        plates_1_2=[5.5],
        plate_load_details={(5.5, 1.2, 8, ""): 1},
    )
    plan = {
        "plate_assignments": [
            {
                "plate_uid": "plate-1",
                "length": 5.5,
                "width": 1200,
                "load_code": 8,
            }
        ],
        "primary_cuts": [
            {
                "qty": 1,
                "width": 1200,
                "rest": 0,
                "lengths": [5.5],
                "plate_uids": ["plate-1"],
                "load_code": 8,
            }
        ],
        "secondary_cuts": [],
        "transverse_cuts": [],
    }
    optimization = {
        "optimization_result": plan,
        "plan_by_load": {"all": plan},
        "load_to_reinforcement_map": {"8": ["all"]},
    }
    return order.to_dict(), optimization


def test_draft_cut_plan_returns_track_meters_without_ilp(monkeypatch) -> None:
    called = {"ilp": 0, "visualize": 0}

    def _ilp(*_args, **_kwargs):
        called["ilp"] += 1
        raise AssertionError("ILP")

    def _visualize(*_args, **_kwargs):
        called["visualize"] += 1
        raise AssertionError("visualize_plan")

    monkeypatch.setattr(
        optimization_orchestrator,
        "optimize_with_cascading_longitudinal_cuts",
        _ilp,
    )
    monkeypatch.setattr(visualization, "visualize_plan", _visualize)

    order, optimization = _solid_draft()
    snapshot = build_layout_snapshot(order, optimization)

    assert isinstance(snapshot, LayoutSnapshot)
    assert snapshot.track_count == 1
    assert snapshot.packed_m == 5.5
    assert snapshot.fingerprint == plate_fingerprint(
        [{"length_m": 5.5, "width_m": 1.2, "qty": 1, "load_class": 800}]
    )
    assert called == {"ilp": 0, "visualize": 0}


def test_empty_or_broken_cut_plan_returns_empty_snapshot() -> None:
    order, _optimization = _solid_draft()
    broken = {
        "optimization_result": {"primary_cuts": "не список"},
        "plan_by_load": {"all": {"primary_cuts": "не список"}},
        "load_to_reinforcement_map": {},
    }

    empty = build_layout_snapshot(order, {})
    invalid = build_layout_snapshot(order, broken)
    missing = build_layout_snapshot(order, None)

    for snapshot in (empty, invalid, missing):
        assert snapshot.packed_m is None
        assert snapshot.track_count is None
        assert snapshot.fingerprint is None

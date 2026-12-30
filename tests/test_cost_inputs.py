"""Тесты репозитория cost_* и правила нулевых накладных (P1-05)."""

from __future__ import annotations

import math
from pathlib import Path

import pytest

from core.cost_inputs import (
    ZeroOverheadConfirmationRequired,
    load_cost_state,
    update_article_prices,
    update_group_params,
    update_recipes,
)


def _db(tmp_path: Path) -> str:
    return str(tmp_path / "pb.db")


@pytest.mark.parametrize("bad_price", [0.0, -5.0, float("nan"), float("inf"), 10_000_000.01])
def test_update_article_price_rejects_zero_nan_inf_over_max(
    tmp_path: Path, bad_price: float
) -> None:
    db_path = _db(tmp_path)
    before = load_cost_state(db_path)

    with pytest.raises(ValueError):
        update_article_prices(db_path, {"cement": bad_price}, actor=1)

    after = load_cost_state(db_path)
    assert after.articles["cement"].price == before.articles["cement"].price
    assert after.sha256 == before.sha256


def test_update_unknown_article_or_group_raises(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    load_cost_state(db_path)

    with pytest.raises(ValueError, match="неизвестн"):
        update_article_prices(db_path, {"unknown_metal_99": 50.0}, actor=1)

    with pytest.raises(ValueError, match="неизвестн"):
        update_group_params(
            db_path,
            "plates",
            {"general_rub_m3": 100.0},
        )

    with pytest.raises(ValueError, match="неизвестн"):
        update_recipes(
            db_path,
            "plates",
            {"B15": {"cement_kg_m3": 300, "sand_kg_m3": 990, "crushed_kg_m3": 950}},
        )

    with pytest.raises(ValueError, match="неизвестн"):
        update_recipes(
            db_path,
            "step",
            {"B30": {"cement_kg_m3": 380, "sand_kg_m3": 940, "crushed_kg_m3": 950}},
        )


def test_zero_overhead_without_confirmation_rejected(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    before = load_cost_state(db_path)

    zero_params = {
        "general_rub_m3": 0.0,
        "payroll_rub_m3": 0.0,
        "forming_rub_m3": 0.0,
        "other_rub_m3": 0.0,
        "inflation_rate": 0.03,
        "markup_coef": 1.35,
        "vat_coef": 1.22,
        "surcharge_coef": 1.05,
        "additive_pct_of_cement": 0.0,
    }

    with pytest.raises(ZeroOverheadConfirmationRequired):
        update_group_params(db_path, "fbs", zero_params)

    for bad_comment in (None, "", "   ", "1234", "а б в г"):
        with pytest.raises(ZeroOverheadConfirmationRequired):
            update_group_params(
                db_path,
                "fbs",
                zero_params,
                confirm_zero_overhead=True,
                comment=bad_comment,
            )

    after = load_cost_state(db_path)
    assert after.groups["fbs"].zero_overhead_confirmed is False
    assert after.groups["fbs"].zero_overhead_comment is None
    assert after.sha256 == before.sha256


def test_zero_overhead_with_confirmation_saved(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    load_cost_state(db_path)

    updated = update_group_params(
        db_path,
        "fbs",
        {
            "general_rub_m3": 0.0,
            "payroll_rub_m3": 0.0,
            "forming_rub_m3": 0.0,
            "other_rub_m3": 0.0,
            "inflation_rate": 0.03,
            "markup_coef": 1.40,
            "vat_coef": 1.22,
            "surcharge_coef": 1.05,
            "additive_pct_of_cement": 0.0,
        },
        confirm_zero_overhead=True,
        comment="  Согласовано с экономистом на Q1  ",
        actor=7,
    )

    fbs = updated.groups["fbs"]
    assert fbs.zero_overhead_confirmed is True
    assert fbs.zero_overhead_comment == "Согласовано с экономистом на Q1"
    assert fbs.markup_coef == pytest.approx(1.40)
    assert fbs.updated_by == 7


def test_nonzero_overhead_clears_confirmation_flag(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    load_cost_state(db_path)

    update_group_params(
        db_path,
        "fbs",
        {
            "general_rub_m3": 0.0,
            "payroll_rub_m3": 0.0,
            "forming_rub_m3": 0.0,
            "other_rub_m3": 0.0,
            "inflation_rate": 0.03,
            "markup_coef": 1.35,
            "vat_coef": 1.22,
            "surcharge_coef": 1.05,
            "additive_pct_of_cement": 0.0,
        },
        confirm_zero_overhead=True,
        comment="Временный ноль",
    )

    restored = update_group_params(
        db_path,
        "fbs",
        {
            "general_rub_m3": 1500.0,
            "payroll_rub_m3": 1000.0,
            "forming_rub_m3": 0.0,
            "other_rub_m3": 300.0,
            "inflation_rate": 0.03,
            "markup_coef": 1.35,
            "vat_coef": 1.22,
            "surcharge_coef": 1.05,
            "additive_pct_of_cement": 0.0,
        },
    )

    fbs = restored.groups["fbs"]
    assert fbs.zero_overhead_confirmed is False
    assert fbs.zero_overhead_comment is None
    assert fbs.general_rub_m3 == pytest.approx(1500.0)


def test_units_roundtrip(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    state0 = load_cost_state(db_path)
    assert state0.articles["clamp"].unit == "pcs"
    assert state0.articles["embed_mn4"].unit == "pcs"
    assert state0.articles["lumber"].unit == "m3"
    assert state0.articles["cement"].unit == "kg"

    state1 = update_article_prices(
        db_path,
        {"clamp": 4.5, "lumber": 11200.0, "embed_mn4": 2250.0},
        actor=3,
    )
    assert state1.sha256 != state0.sha256
    assert state1.articles["clamp"].unit == "pcs"
    assert state1.articles["clamp"].price == pytest.approx(4.5)
    assert state1.articles["lumber"].unit == "m3"
    assert state1.articles["lumber"].price == pytest.approx(11200.0)
    assert state1.articles["embed_mn4"].unit == "pcs"
    assert state1.articles["embed_mn4"].price == pytest.approx(2250.0)
    assert state1.articles["clamp"].updated_by == 3

    state2 = load_cost_state(db_path)
    assert state2.sha256 == state1.sha256


def test_update_recipes_validates_and_persists(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    load_cost_state(db_path)

    updated = update_recipes(
        db_path,
        "bridge_pile",
        {
            "B25": {
                "cement_kg_m3": 360.0,
                "sand_kg_m3": 945.0,
                "crushed_kg_m3": 955.0,
                "crushed_article": "crushed_5",
            }
        },
    )
    rec = updated.recipes[("bridge_pile", "B25")]
    assert rec.cement_kg_m3 == pytest.approx(360.0)
    assert rec.crushed_article == "crushed_5"

    with pytest.raises(ValueError):
        update_recipes(
            db_path,
            "bridge_pile",
            {"B25": {"cement_kg_m3": -1.0, "sand_kg_m3": 950.0, "crushed_kg_m3": 950.0}},
        )

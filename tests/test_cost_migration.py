"""Тесты сида чистой БД, переноса из pile_cost_* и дозаполнения legacy-БД (P1-03)."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest

from app.services.pile_cost_service import PileCostService
from core.cost_catalog import ARTICLES, COST_GROUPS
from core.cost_inputs import COST_TABLES, seed_and_migrate_cost_inputs
from core.pile_cost import (
    ARTICLE_A500C_10,
    ARTICLE_A500C_12,
    ARTICLE_ADDITIVE,
    ARTICLE_AI_10,
    ARTICLE_CEMENT,
    ARTICLE_CRUSHED_20,
    ARTICLE_CRUSHED_5,
    ARTICLE_SAND,
    ARTICLE_WIRE_5,
)
from core.pile_cost_inputs import (
    _DEFAULT_ARTICLE_PRICES,
    _DEFAULT_OVERHEAD,
    _DEFAULT_RECIPES,
    ensure_pile_cost_inputs_schema,
    load_pile_cost_inputs,
)

_LEGACY_9_ARTICLES = (
    ARTICLE_CEMENT,
    ARTICLE_CRUSHED_20,
    ARTICLE_CRUSHED_5,
    ARTICLE_SAND,
    ARTICLE_ADDITIVE,
    ARTICLE_WIRE_5,
    ARTICLE_AI_10,
    ARTICLE_A500C_10,
    ARTICLE_A500C_12,
)


def _db(tmp_path: Path) -> str:
    return str(tmp_path / "pb.db")


def _dump_cost_tables(db_path: str) -> dict[str, list[tuple]]:
    conn = sqlite3.connect(db_path)
    try:
        out: dict[str, list[tuple]] = {}
        for table in COST_TABLES:
            rows = conn.execute(f"SELECT * FROM {table} ORDER BY 1").fetchall()
            out[table] = rows
        return out
    finally:
        conn.close()


def _seed_legacy_9_db(db_path: str, *, cement_price: float = 7.75) -> None:
    ensure_pile_cost_inputs_schema(db_path)
    conn = sqlite3.connect(db_path)
    try:
        rows = []
        for code in _LEGACY_9_ARTICLES:
            price = cement_price if code == ARTICLE_CEMENT else _DEFAULT_ARTICLE_PRICES[code]
            rows.append((code, price))
        conn.executemany(
            "INSERT INTO pile_cost_article_price (article, price) VALUES (?, ?)",
            rows,
        )
        conn.executemany(
            """
            INSERT INTO pile_cost_recipe (concrete_grade, cement_kg_m3, sand_kg_m3, crushed_kg_m3)
            VALUES (?, ?, ?, ?)
            """,
            [
                (g, r.cement_kg_m3, r.sand_kg_m3, r.crushed_kg_m3)
                for g, r in _DEFAULT_RECIPES.items()
            ],
        )
        conn.execute(
            """
            INSERT INTO pile_cost_overhead (id, general, payroll, forming, other)
            VALUES (1, ?, ?, ?, ?)
            """,
            (
                _DEFAULT_OVERHEAD.general,
                _DEFAULT_OVERHEAD.payroll,
                _DEFAULT_OVERHEAD.forming,
                _DEFAULT_OVERHEAD.other,
            ),
        )
        conn.commit()
    finally:
        conn.close()


def test_clean_db_seeds_48_articles_all_recipes_and_6_groups(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    seed_and_migrate_cost_inputs(db_path)

    conn = sqlite3.connect(db_path)
    try:
        art_count = conn.execute("SELECT COUNT(*) FROM cost_article_price").fetchone()[0]
        rec_count = conn.execute("SELECT COUNT(*) FROM cost_recipe").fetchone()[0]
        grp_count = conn.execute("SELECT COUNT(*) FROM cost_group_params").fetchone()[0]
        groups = {
            r[0] for r in conn.execute("SELECT group_kind FROM cost_group_params").fetchall()
        }
    finally:
        conn.close()

    assert art_count == len(ARTICLES) == 48
    assert rec_count == 22
    assert grp_count == 6
    assert groups == set(COST_GROUPS)


def test_migration_preserves_economist_prices_from_pile_cost(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    _seed_legacy_9_db(db_path, cement_price=8.10)

    conn = sqlite3.connect(db_path)
    try:
        conn.execute("UPDATE pile_cost_overhead SET general = 3500 WHERE id = 1")
        conn.execute("UPDATE pile_cost_recipe SET cement_kg_m3 = 305 WHERE concrete_grade = 'B15'")
        conn.commit()
    finally:
        conn.close()

    seed_and_migrate_cost_inputs(db_path)

    conn = sqlite3.connect(db_path)
    try:
        cement = conn.execute(
            "SELECT price FROM cost_article_price WHERE article = 'cement'"
        ).fetchone()[0]
        pile_general = conn.execute(
            "SELECT general_rub_m3 FROM cost_group_params WHERE group_kind = 'pile'"
        ).fetchone()[0]
        pile_b15_cement = conn.execute(
            "SELECT cement_kg_m3 FROM cost_recipe WHERE group_kind = 'pile' AND concrete_grade = 'B15'"
        ).fetchone()[0]
        march_b15_cement = conn.execute(
            "SELECT cement_kg_m3 FROM cost_recipe WHERE group_kind = 'march' AND concrete_grade = 'B15'"
        ).fetchone()[0]
    finally:
        conn.close()

    assert cement == pytest.approx(8.10)
    assert pile_general == pytest.approx(3500.0)
    assert pile_b15_cement == pytest.approx(305.0)
    assert march_b15_cement == pytest.approx(300.0)


def test_legacy_db_with_9_articles_is_backfilled_and_pile_preview_works(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    _seed_legacy_9_db(db_path, cement_price=7.75)

    loaded = load_pile_cost_inputs(db_path)
    assert len(loaded.prices.prices) == 29
    assert loaded.prices.unit_price("wire_4_8") == pytest.approx(78.06)

    svc = PileCostService(db_path)
    preview = svc.preview()
    assert preview.new == 1585
    view = svc.view("С60.30-6")
    assert view.breakdown is not None
    by_grade = {item.concrete_grade: item.buyer_price for item in view.breakdown.grades}
    assert by_grade["B15"] == pytest.approx(13697.80, abs=0.01)


def test_legacy_backfill_preserves_edited_price_in_pile_cost(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    _seed_legacy_9_db(db_path, cement_price=9.25)

    loaded = load_pile_cost_inputs(db_path)
    assert len(loaded.prices.prices) == 29
    assert loaded.prices.unit_price(ARTICLE_CEMENT) == pytest.approx(9.25)
    assert loaded.prices.unit_price("wire_4_8") == pytest.approx(78.06)


def test_migration_is_idempotent(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    _seed_legacy_9_db(db_path, cement_price=8.10)
    seed_and_migrate_cost_inputs(db_path)
    first = _dump_cost_tables(db_path)

    seed_and_migrate_cost_inputs(db_path)
    second = _dump_cost_tables(db_path)

    assert second == first


def test_fbs_seeded_with_zero_overhead_unconfirmed(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    seed_and_migrate_cost_inputs(db_path)

    conn = sqlite3.connect(db_path)
    try:
        row = conn.execute(
            """
            SELECT general_rub_m3, payroll_rub_m3, forming_rub_m3, other_rub_m3,
                   inflation_rate, markup_coef, vat_coef, surcharge_coef,
                   zero_overhead_confirmed, zero_overhead_comment
            FROM cost_group_params WHERE group_kind = 'fbs'
            """
        ).fetchone()
    finally:
        conn.close()

    assert row == (0.0, 0.0, 0.0, 0.0, 0.03, 1.35, 1.22, 1.05, 0, None)


def test_bridge_recipes_use_granite_for_b25_and_b30(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    seed_and_migrate_cost_inputs(db_path)

    conn = sqlite3.connect(db_path)
    try:
        rows = dict(
            conn.execute(
                "SELECT concrete_grade, crushed_article FROM cost_recipe WHERE group_kind = 'bridge_pile'"
            ).fetchall()
        )
        march_b30 = conn.execute(
            "SELECT crushed_article FROM cost_recipe WHERE group_kind = 'march' AND concrete_grade = 'B30'"
        ).fetchone()[0]
        comp_b30 = conn.execute(
            "SELECT crushed_article FROM cost_recipe WHERE group_kind = 'composite_pile' AND concrete_grade = 'B30'"
        ).fetchone()[0]
        pile_b30 = conn.execute(
            "SELECT crushed_article FROM cost_recipe WHERE group_kind = 'pile' AND concrete_grade = 'B30_granite'"
        ).fetchone()[0]
    finally:
        conn.close()

    assert rows == {"B25": "crushed_5", "B30": "crushed_5"}
    assert march_b30 == "crushed_20"
    assert comp_b30 == "crushed_20"
    assert pile_b30 == "crushed_5"


def test_save_pile_cost_inputs_mirrors_to_cost_tables(tmp_path: Path) -> None:
    from core.pile_cost import Overhead, PriceBook, Recipe
    from core.pile_cost_inputs import PileCostInputs, save_pile_cost_inputs

    db_path = _db(tmp_path)
    loaded = load_pile_cost_inputs(db_path)

    new_prices = dict(loaded.prices.prices)
    new_prices[ARTICLE_CEMENT] = 8.95
    new_prices["wire_4_8"] = 82.10
    new_recipes = dict(loaded.recipes)
    new_recipes["B15"] = Recipe(cement_kg_m3=310, sand_kg_m3=980, crushed_kg_m3=955)
    new_overhead = Overhead(general=3300, payroll=3600, forming=45, other=620)

    save_pile_cost_inputs(
        PileCostInputs(
            prices=PriceBook(new_prices),
            recipes=new_recipes,
            overhead=new_overhead,
        ),
        db_path,
    )

    conn = sqlite3.connect(db_path)
    try:
        cement = conn.execute(
            "SELECT price FROM cost_article_price WHERE article = 'cement'"
        ).fetchone()[0]
        wire = conn.execute(
            "SELECT price FROM cost_article_price WHERE article = 'wire_4_8'"
        ).fetchone()[0]
        rec = conn.execute(
            "SELECT cement_kg_m3, sand_kg_m3, crushed_kg_m3, crushed_article FROM cost_recipe WHERE group_kind = 'pile' AND concrete_grade = 'B15'"
        ).fetchone()
        ov = conn.execute(
            "SELECT general_rub_m3, payroll_rub_m3, forming_rub_m3, other_rub_m3 FROM cost_group_params WHERE group_kind = 'pile'"
        ).fetchone()
    finally:
        conn.close()

    assert cement == pytest.approx(8.95)
    assert wire == pytest.approx(82.10)
    assert rec == (310.0, 980.0, 955.0, "crushed_20")
    assert ov == (3300.0, 3600.0, 45.0, 620.0)


def test_mirror_does_not_touch_other_groups(tmp_path: Path) -> None:
    from core.pile_cost import Overhead, PriceBook, Recipe
    from core.pile_cost_inputs import PileCostInputs, save_pile_cost_inputs

    db_path = _db(tmp_path)
    seed_and_migrate_cost_inputs(db_path)

    conn = sqlite3.connect(db_path)
    try:
        conn.execute("UPDATE cost_article_price SET price = 140.0 WHERE article = 'lubricant'")
        conn.execute("UPDATE cost_article_price SET price = 5.5 WHERE article = 'clamp'")
        conn.execute(
            "UPDATE cost_recipe SET cement_kg_m3 = 285 WHERE group_kind = 'fbs' AND concrete_grade = 'B7_5'"
        )
        conn.execute(
            "UPDATE cost_group_params SET payroll_rub_m3 = 3777 WHERE group_kind = 'march'"
        )
        conn.commit()
    finally:
        conn.close()

    loaded = load_pile_cost_inputs(db_path)
    new_prices = dict(loaded.prices.prices)
    new_prices[ARTICLE_CEMENT] = 9.0
    save_pile_cost_inputs(
        PileCostInputs(
            prices=PriceBook(new_prices),
            recipes=dict(loaded.recipes),
            overhead=Overhead(general=4000, payroll=3500, forming=40, other=606),
        ),
        db_path,
    )

    conn = sqlite3.connect(db_path)
    try:
        lub = conn.execute("SELECT price FROM cost_article_price WHERE article = 'lubricant'").fetchone()[0]
        clamp = conn.execute("SELECT price FROM cost_article_price WHERE article = 'clamp'").fetchone()[0]
        fbs_c = conn.execute(
            "SELECT cement_kg_m3 FROM cost_recipe WHERE group_kind = 'fbs' AND concrete_grade = 'B7_5'"
        ).fetchone()[0]
        march_pay = conn.execute(
            "SELECT payroll_rub_m3 FROM cost_group_params WHERE group_kind = 'march'"
        ).fetchone()[0]
    finally:
        conn.close()

    assert lub == pytest.approx(140.0)
    assert clamp == pytest.approx(5.5)
    assert fbs_c == pytest.approx(285.0)
    assert march_pay == pytest.approx(3777.0)

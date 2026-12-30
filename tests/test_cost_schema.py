"""Тесты DDL таблиц cost_* и ensure_cost_schema (P1-02)."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest

from core.cost_inputs import COST_TABLES, ensure_cost_schema
from core.pile_cost_inputs import ensure_pile_cost_inputs_schema


def _db(tmp_path: Path) -> str:
    return str(tmp_path / "pb.db")


def test_ensure_cost_schema_creates_tables_idempotently(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    ensure_cost_schema(db_path)
    ensure_cost_schema(db_path)

    conn = sqlite3.connect(db_path)
    try:
        tables = {
            row[0]
            for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")
        }
        assert set(COST_TABLES) <= tables
        for table in COST_TABLES:
            count = conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
            assert count == 0, f"{table} must be empty after ensure_cost_schema"
    finally:
        conn.close()


def test_cost_schema_checks_reject_bad_values(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    ensure_cost_schema(db_path)
    conn = sqlite3.connect(db_path)
    try:
        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                """
                INSERT INTO cost_article_price
                    (article, display_name, category, unit, price, price_date, updated_at)
                VALUES ('cement', 'Цемент', 'concrete', 'kg', 0, '2026-12-29', '2026-12-30T00:00:00')
                """
            )
        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                """
                INSERT INTO cost_article_price
                    (article, display_name, category, unit, price, price_date, updated_at)
                VALUES ('cement', 'Цемент', 'concrete', 'kg', 10000001, '2026-12-29', '2026-12-30T00:00:00')
                """
            )
        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                """
                INSERT INTO cost_article_price
                    (article, display_name, category, unit, price, price_date, updated_at)
                VALUES ('cement', 'Цемент', 'concrete', 'l', 7.75, '2026-12-29', '2026-12-30T00:00:00')
                """
            )
        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                """
                INSERT INTO cost_recipe
                    (group_kind, concrete_grade, cement_kg_m3, sand_kg_m3, crushed_kg_m3, crushed_article, updated_at)
                VALUES ('plates', 'B15', 300, 990, 950, 'crushed_20', '2026-12-30T00:00:00')
                """
            )
        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                """
                INSERT INTO cost_group_params
                    (group_kind, general_rub_m3, payroll_rub_m3, forming_rub_m3, other_rub_m3,
                     inflation_rate, markup_coef, vat_coef, surcharge_coef, additive_pct_of_cement, updated_at)
                VALUES ('fbs', 0, 0, 0, 0, 3.0, 1.35, 1.22, 1.05, 0.0, '2026-12-30T00:00:00')
                """
            )
    finally:
        conn.close()


def test_pile_cost_tables_untouched(tmp_path: Path) -> None:
    db_path = _db(tmp_path)
    ensure_pile_cost_inputs_schema(db_path)

    def _cols(table: str) -> list[str]:
        conn = sqlite3.connect(db_path)
        try:
            return [row[1] for row in conn.execute(f"PRAGMA table_info({table})")]
        finally:
            conn.close()

    before = {
        t: _cols(t)
        for t in ("pile_cost_article_price", "pile_cost_recipe", "pile_cost_overhead")
    }
    ensure_cost_schema(db_path)
    after = {
        t: _cols(t)
        for t in ("pile_cost_article_price", "pile_cost_recipe", "pile_cost_overhead")
    }
    assert after == before

"""Схема и репозиторий единого справочника себестоимости 6 групп в pb.db."""

from __future__ import annotations

import sqlite3

from core.price_db import DEFAULT_DB, _connect

COST_SCHEMA_META_TABLE = "cost_schema_meta"
COST_ARTICLE_PRICE_TABLE = "cost_article_price"
COST_RECIPE_TABLE = "cost_recipe"
COST_GROUP_PARAMS_TABLE = "cost_group_params"

COST_TABLES: tuple[str, ...] = (
    COST_SCHEMA_META_TABLE,
    COST_ARTICLE_PRICE_TABLE,
    COST_RECIPE_TABLE,
    COST_GROUP_PARAMS_TABLE,
)

_COST_SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS cost_schema_meta (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS cost_article_price (
    article TEXT PRIMARY KEY,
    display_name TEXT NOT NULL,
    category TEXT NOT NULL CHECK (category IN ('concrete', 'metal', 'consumable', 'embed')),
    unit TEXT NOT NULL CHECK (unit IN ('kg', 'pcs', 'm3')),
    price REAL NOT NULL CHECK (price > 0 AND price <= 10000000),
    price_date TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    updated_by INTEGER
);

CREATE TABLE IF NOT EXISTS cost_recipe (
    group_kind TEXT NOT NULL CHECK (group_kind IN ('fbs','march','step','bridge_pile','composite_pile','pile')),
    concrete_grade TEXT NOT NULL,
    cement_kg_m3 REAL NOT NULL CHECK (cement_kg_m3 >= 0),
    sand_kg_m3 REAL NOT NULL CHECK (sand_kg_m3 >= 0),
    crushed_kg_m3 REAL NOT NULL CHECK (crushed_kg_m3 >= 0),
    crushed_article TEXT NOT NULL DEFAULT 'crushed_20',
    updated_at TEXT NOT NULL,
    PRIMARY KEY (group_kind, concrete_grade)
);

CREATE TABLE IF NOT EXISTS cost_group_params (
    group_kind TEXT PRIMARY KEY CHECK (group_kind IN ('fbs','march','step','bridge_pile','composite_pile','pile')),
    general_rub_m3 REAL NOT NULL CHECK (general_rub_m3 >= 0),
    payroll_rub_m3 REAL NOT NULL CHECK (payroll_rub_m3 >= 0),
    forming_rub_m3 REAL NOT NULL CHECK (forming_rub_m3 >= 0),
    other_rub_m3 REAL NOT NULL CHECK (other_rub_m3 >= 0),
    inflation_rate REAL NOT NULL CHECK (inflation_rate >= 0 AND inflation_rate <= 2.0),
    markup_coef REAL NOT NULL CHECK (markup_coef >= 1.0 AND markup_coef <= 5.0),
    vat_coef REAL NOT NULL DEFAULT 1.22 CHECK (vat_coef >= 1.0 AND vat_coef <= 2.0),
    surcharge_coef REAL NOT NULL CHECK (surcharge_coef >= 1.0 AND surcharge_coef <= 2.0),
    additive_pct_of_cement REAL NOT NULL DEFAULT 0.0 CHECK (additive_pct_of_cement >= 0),
    zero_overhead_confirmed INTEGER NOT NULL DEFAULT 0,
    zero_overhead_comment TEXT,
    updated_at TEXT NOT NULL,
    updated_by INTEGER
);
"""


def _ensure_cost_tables(conn: sqlite3.Connection) -> None:
    conn.executescript(_COST_SCHEMA_SQL)


def ensure_cost_schema(db_path: str = DEFAULT_DB) -> None:
    """Создаёт пустые таблицы cost_*. Данные не записывает, pile_cost_* не трогает."""
    conn = _connect(db_path)
    try:
        _ensure_cost_tables(conn)
        conn.commit()
    finally:
        conn.close()

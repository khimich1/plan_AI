"""Схема, сид, миграция и репозиторий единого справочника себестоимости 6 групп в pb.db."""

from __future__ import annotations

import sqlite3
from dataclasses import dataclass
from datetime import datetime, timezone

from core.cost_catalog import ARTICLES
from core.pile_cost import ARTICLE_CRUSHED_20, ARTICLE_CRUSHED_5
from core.pile_cost_inputs import _DEFAULT_ARTICLE_PRICES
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

META_KEY_SCHEMA_VERSION = "schema_version"
META_KEY_INITIAL_SEED = "initial_seed_done"
META_KEY_PILE_LEGACY_BACKFILL = "pile_legacy_backfill_done"

_COST_SCHEMA_STATEMENTS: tuple[str, ...] = (
    """
    CREATE TABLE IF NOT EXISTS cost_schema_meta (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS cost_article_price (
        article TEXT PRIMARY KEY,
        display_name TEXT NOT NULL,
        category TEXT NOT NULL CHECK (category IN ('concrete', 'metal', 'consumable', 'embed')),
        unit TEXT NOT NULL CHECK (unit IN ('kg', 'pcs', 'm3')),
        price REAL NOT NULL CHECK (price > 0 AND price <= 10000000),
        price_date TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        updated_by INTEGER
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS cost_recipe (
        group_kind TEXT NOT NULL CHECK (group_kind IN ('fbs','march','step','bridge_pile','composite_pile','pile')),
        concrete_grade TEXT NOT NULL,
        cement_kg_m3 REAL NOT NULL CHECK (cement_kg_m3 >= 0),
        sand_kg_m3 REAL NOT NULL CHECK (sand_kg_m3 >= 0),
        crushed_kg_m3 REAL NOT NULL CHECK (crushed_kg_m3 >= 0),
        crushed_article TEXT NOT NULL DEFAULT 'crushed_20',
        updated_at TEXT NOT NULL,
        PRIMARY KEY (group_kind, concrete_grade)
    )
    """,
    """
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
    )
    """,
)


@dataclass(frozen=True, slots=True)
class DefaultRecipeDef:
    group_kind: str
    concrete_grade: str
    cement_kg_m3: float
    sand_kg_m3: float
    crushed_kg_m3: float
    crushed_article: str


@dataclass(frozen=True, slots=True)
class DefaultGroupParamsDef:
    group_kind: str
    general_rub_m3: float
    payroll_rub_m3: float
    forming_rub_m3: float
    other_rub_m3: float
    inflation_rate: float
    markup_coef: float
    vat_coef: float
    surcharge_coef: float
    additive_pct_of_cement: float


_BASE_GRADE_MIX: dict[str, tuple[float, float, float]] = {
    "B7_5": (280.0, 1015.0, 950.0),
    "B15": (300.0, 990.0, 950.0),
    "B20": (320.0, 970.0, 950.0),
    "B22_5": (335.0, 960.0, 950.0),
    "B25": (350.0, 950.0, 950.0),
    "B30": (380.0, 940.0, 950.0),
    "B30_granite": (380.0, 940.0, 950.0),
}

_GROUP_GRADE_SPECS: tuple[tuple[str, str, str], ...] = (
    # fbs
    ("fbs", "B7_5", ARTICLE_CRUSHED_20),
    ("fbs", "B20", ARTICLE_CRUSHED_20),
    ("fbs", "B22_5", ARTICLE_CRUSHED_20),
    ("fbs", "B25", ARTICLE_CRUSHED_20),
    # march (B30 подпись «на граните», но формула берёт crushed_20)
    ("march", "B15", ARTICLE_CRUSHED_20),
    ("march", "B20", ARTICLE_CRUSHED_20),
    ("march", "B22_5", ARTICLE_CRUSHED_20),
    ("march", "B25", ARTICLE_CRUSHED_20),
    ("march", "B30", ARTICLE_CRUSHED_20),
    # step
    ("step", "B15", ARTICLE_CRUSHED_20),
    # bridge_pile (гранит в обоих классах)
    ("bridge_pile", "B25", ARTICLE_CRUSHED_5),
    ("bridge_pile", "B30", ARTICLE_CRUSHED_5),
    # composite_pile (B30 подпись «на граните», но формула берёт crushed_20)
    ("composite_pile", "B15", ARTICLE_CRUSHED_20),
    ("composite_pile", "B20", ARTICLE_CRUSHED_20),
    ("composite_pile", "B22_5", ARTICLE_CRUSHED_20),
    ("composite_pile", "B25", ARTICLE_CRUSHED_20),
    ("composite_pile", "B30", ARTICLE_CRUSHED_20),
    # pile
    ("pile", "B15", ARTICLE_CRUSHED_20),
    ("pile", "B20", ARTICLE_CRUSHED_20),
    ("pile", "B22_5", ARTICLE_CRUSHED_20),
    ("pile", "B25", ARTICLE_CRUSHED_20),
    ("pile", "B30_granite", ARTICLE_CRUSHED_5),
)

DEFAULT_COST_RECIPES: tuple[DefaultRecipeDef, ...] = tuple(
    DefaultRecipeDef(
        group_kind=group_kind,
        concrete_grade=grade,
        cement_kg_m3=_BASE_GRADE_MIX[grade][0],
        sand_kg_m3=_BASE_GRADE_MIX[grade][1],
        crushed_kg_m3=_BASE_GRADE_MIX[grade][2],
        crushed_article=crushed_article,
    )
    for group_kind, grade, crushed_article in _GROUP_GRADE_SPECS
)

DEFAULT_COST_GROUP_PARAMS: tuple[DefaultGroupParamsDef, ...] = (
    DefaultGroupParamsDef("fbs", 0.0, 0.0, 0.0, 0.0, 0.03, 1.35, 1.22, 1.05, 0.0),
    DefaultGroupParamsDef("march", 3186.0, 3500.0, 0.0, 606.0, 0.05, 1.34, 1.22, 1.05, 0.007),
    DefaultGroupParamsDef("step", 3186.0, 3000.0, 0.0, 606.0, 0.03, 1.30, 1.22, 1.05, 0.0),
    DefaultGroupParamsDef("bridge_pile", 3186.0, 5000.0, 40.0, 606.0, 0.03, 1.20, 1.22, 1.02, 0.0),
    DefaultGroupParamsDef("composite_pile", 3186.0, 5000.0, 40.0, 606.0, 0.03, 1.20, 1.22, 1.02, 0.0),
    DefaultGroupParamsDef("pile", 3186.0, 3400.0, 40.0, 606.0, 0.03, 1.20, 1.22, 1.02, 0.006),
)


def _now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _ensure_cost_tables(conn: sqlite3.Connection) -> None:
    for stmt in _COST_SCHEMA_STATEMENTS:
        conn.execute(stmt)


def _table_exists(conn: sqlite3.Connection, table_name: str) -> bool:
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?",
        (table_name,),
    ).fetchone()
    return row is not None


def _get_meta(conn: sqlite3.Connection, key: str) -> str | None:
    row = conn.execute(
        f"SELECT value FROM {COST_SCHEMA_META_TABLE} WHERE key = ?",
        (key,),
    ).fetchone()
    return None if row is None else str(row[0])


def _set_meta(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        f"INSERT OR REPLACE INTO {COST_SCHEMA_META_TABLE} (key, value) VALUES (?, ?)",
        (key, value),
    )


def ensure_cost_schema(db_path: str = DEFAULT_DB) -> None:
    """Создаёт пустые таблицы cost_*. Данные не записывает, pile_cost_* не трогает."""
    conn = _connect(db_path)
    try:
        _ensure_cost_tables(conn)
        conn.commit()
    finally:
        conn.close()


def backfill_legacy_pile_articles_in_tx(conn: sqlite3.Connection) -> bool:
    """Однократно дозаполняет legacy pile_cost_article_price недостающими статьями.

    Существующие цены экономиста не перезаписываются (INSERT OR IGNORE).
    Повторный вызов после установки флага pile_legacy_backfill_done ничего не делает.
    """
    conn.execute(_COST_SCHEMA_STATEMENTS[0])
    if _get_meta(conn, META_KEY_PILE_LEGACY_BACKFILL) == "1":
        return False
    if not _table_exists(conn, "pile_cost_article_price"):
        return False
    count_row = conn.execute("SELECT COUNT(*) FROM pile_cost_article_price").fetchone()
    if count_row is None or int(count_row[0]) == 0:
        return False
    conn.executemany(
        "INSERT OR IGNORE INTO pile_cost_article_price (article, price) VALUES (?, ?)",
        list(_DEFAULT_ARTICLE_PRICES.items()),
    )
    _set_meta(conn, META_KEY_PILE_LEGACY_BACKFILL, "1")
    return True


def _seed_and_migrate_in_tx(conn: sqlite3.Connection) -> None:
    _ensure_cost_tables(conn)
    now = _now_iso()

    # 1. Однократное дозаполнение legacy pile_cost_article_price (9 → 29 статей)
    backfill_legacy_pile_articles_in_tx(conn)

    # 2. Статьи сырья: перенос цен из pile_cost_article_price (если есть), остальное — дефолт
    legacy_prices: dict[str, float] = {}
    if _table_exists(conn, "pile_cost_article_price"):
        legacy_prices = {
            str(article): float(price)
            for article, price in conn.execute(
                "SELECT article, price FROM pile_cost_article_price"
            ).fetchall()
        }

    conn.executemany(
        f"""
        INSERT OR IGNORE INTO {COST_ARTICLE_PRICE_TABLE}
            (article, display_name, category, unit, price, price_date, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, ?, ?, NULL)
        """,
        [
            (
                item.code,
                item.display_name,
                item.category,
                item.unit,
                legacy_prices.get(item.code, item.default_price),
                item.price_date,
                now,
            )
            for item in ARTICLES
        ],
    )

    # 3. Рецепты: для pile переносим из pile_cost_recipe (если не пуста), остальные — дефолт
    legacy_pile_recipes: dict[str, tuple[float, float, float]] = {}
    if _table_exists(conn, "pile_cost_recipe"):
        legacy_pile_recipes = {
            str(grade): (float(c), float(s), float(cr))
            for grade, c, s, cr in conn.execute(
                "SELECT concrete_grade, cement_kg_m3, sand_kg_m3, crushed_kg_m3 FROM pile_cost_recipe"
            ).fetchall()
        }

    recipe_rows: list[tuple[str, str, float, float, float, str, str]] = []
    for rec in DEFAULT_COST_RECIPES:
        if rec.group_kind == "pile" and rec.concrete_grade in legacy_pile_recipes:
            c, s, cr = legacy_pile_recipes[rec.concrete_grade]
        else:
            c, s, cr = rec.cement_kg_m3, rec.sand_kg_m3, rec.crushed_kg_m3
        recipe_rows.append(
            (rec.group_kind, rec.concrete_grade, c, s, cr, rec.crushed_article, now)
        )

    conn.executemany(
        f"""
        INSERT OR IGNORE INTO {COST_RECIPE_TABLE}
            (group_kind, concrete_grade, cement_kg_m3, sand_kg_m3, crushed_kg_m3, crushed_article, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        recipe_rows,
    )

    # 4. Параметры групп: для pile переносим накладные из pile_cost_overhead (если есть)
    legacy_pile_overhead: tuple[float, float, float, float] | None = None
    if _table_exists(conn, "pile_cost_overhead"):
        ov = conn.execute(
            "SELECT general, payroll, forming, other FROM pile_cost_overhead WHERE id = 1"
        ).fetchone()
        if ov is not None:
            legacy_pile_overhead = (float(ov[0]), float(ov[1]), float(ov[2]), float(ov[3]))

    group_rows = []
    for grp in DEFAULT_COST_GROUP_PARAMS:
        if grp.group_kind == "pile" and legacy_pile_overhead is not None:
            gen, pay, form, oth = legacy_pile_overhead
        else:
            gen, pay, form, oth = (
                grp.general_rub_m3,
                grp.payroll_rub_m3,
                grp.forming_rub_m3,
                grp.other_rub_m3,
            )
        group_rows.append(
            (
                grp.group_kind,
                gen,
                pay,
                form,
                oth,
                grp.inflation_rate,
                grp.markup_coef,
                grp.vat_coef,
                grp.surcharge_coef,
                grp.additive_pct_of_cement,
                0,
                None,
                now,
            )
        )

    conn.executemany(
        f"""
        INSERT OR IGNORE INTO {COST_GROUP_PARAMS_TABLE}
            (group_kind, general_rub_m3, payroll_rub_m3, forming_rub_m3, other_rub_m3,
             inflation_rate, markup_coef, vat_coef, surcharge_coef, additive_pct_of_cement,
             zero_overhead_confirmed, zero_overhead_comment, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
        """,
        group_rows,
    )

    conn.execute(
        f"INSERT OR IGNORE INTO {COST_SCHEMA_META_TABLE} (key, value) VALUES (?, ?)",
        (META_KEY_SCHEMA_VERSION, "1"),
    )
    conn.execute(
        f"INSERT OR IGNORE INTO {COST_SCHEMA_META_TABLE} (key, value) VALUES (?, ?)",
        (META_KEY_INITIAL_SEED, "1"),
    )


def seed_and_migrate_cost_inputs(db_path: str = DEFAULT_DB) -> None:
    """Создаёт таблицы cost_* и идемпотентно заполняет/переносит данные из pile_cost_*."""
    ensure_cost_schema(db_path)
    conn = _connect(db_path)
    try:
        conn.execute("BEGIN IMMEDIATE")
        _seed_and_migrate_in_tx(conn)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def mirror_pile_inputs_to_cost(conn: sqlite3.Connection, inputs: object) -> None:
    """Одностороннее зеркало save_pile_cost_inputs -> cost_* в той же транзакции."""
    from core.cost_catalog import ARTICLES_BY_CODE

    _seed_and_migrate_in_tx(conn)
    now = _now_iso()

    # Цены 29+ статей из каталога (дополнительные пользовательские коды не трогают каталог)
    prices = inputs.prices.prices  # type: ignore[attr-defined]
    conn.executemany(
        f"UPDATE {COST_ARTICLE_PRICE_TABLE} SET price = ?, updated_at = ? WHERE article = ?",
        [
            (float(price), now, code)
            for code, price in prices.items()
            if code in ARTICLES_BY_CODE
        ],
    )

    # Рецепты группы pile
    recipes = inputs.recipes  # type: ignore[attr-defined]
    conn.executemany(
        f"""
        UPDATE {COST_RECIPE_TABLE}
        SET cement_kg_m3 = ?, sand_kg_m3 = ?, crushed_kg_m3 = ?, updated_at = ?
        WHERE group_kind = 'pile' AND concrete_grade = ?
        """,
        [
            (
                float(rec.cement_kg_m3),
                float(rec.sand_kg_m3),
                float(rec.crushed_kg_m3),
                now,
                grade,
            )
            for grade, rec in recipes.items()
        ],
    )

    # Накладные группы pile
    overhead = inputs.overhead  # type: ignore[attr-defined]
    conn.execute(
        f"""
        UPDATE {COST_GROUP_PARAMS_TABLE}
        SET general_rub_m3 = ?, payroll_rub_m3 = ?, forming_rub_m3 = ?, other_rub_m3 = ?,
            updated_at = ?
        WHERE group_kind = 'pile'
        """,
        (
            float(overhead.general),
            float(overhead.payroll),
            float(overhead.forming),
            float(overhead.other),
            now,
        ),
    )

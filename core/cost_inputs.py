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


class ZeroOverheadConfirmationRequired(ValueError):
    """Накладные равны нулю без явного подтверждения и комментария (BR-05, SR-04)."""


@dataclass(frozen=True, slots=True)
class CostArticlePrice:
    article: str
    display_name: str
    category: str
    unit: str
    price: float
    price_date: str
    updated_at: str
    updated_by: int | None


@dataclass(frozen=True, slots=True)
class CostRecipe:
    group_kind: str
    concrete_grade: str
    cement_kg_m3: float
    sand_kg_m3: float
    crushed_kg_m3: float
    crushed_article: str
    updated_at: str


@dataclass(frozen=True, slots=True)
class CostGroupParams:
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
    zero_overhead_confirmed: bool
    zero_overhead_comment: str | None
    updated_at: str
    updated_by: int | None


@dataclass(frozen=True, slots=True)
class CostState:
    articles: dict[str, CostArticlePrice]
    recipes: dict[tuple[str, str], CostRecipe]
    groups: dict[str, CostGroupParams]
    sha256: str


def _finite_number(label: str, value: object) -> float:
    import math

    if isinstance(value, bool):
        raise ValueError(f"{label} должно быть числом")
    try:
        num = float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label} должно быть числом") from exc
    if not math.isfinite(num):
        raise ValueError(f"{label} должно быть конечным числом")
    return num


def _check_range(label: str, value: object, *, min_val: float, max_val: float | None = None) -> float:
    num = _finite_number(label, value)
    if num < min_val:
        raise ValueError(f"{label} не может быть меньше {min_val}")
    if max_val is not None and num > max_val:
        raise ValueError(f"{label} не может быть больше {max_val}")
    return num


def validate_group_params_update(
    kind: str,
    params: CostGroupParams | dict[str, object],
    *,
    confirm_zero_overhead: bool = False,
    comment: str | None = None,
) -> tuple[dict[str, float], bool, str | None]:
    """Валидирует параметры группы и правило нулевых накладных (BR-05, SR-04).

    Возвращает (очищенные числовые поля, zero_overhead_confirmed, zero_overhead_comment).
    """
    from core.cost_catalog import COST_GROUPS

    if kind not in COST_GROUPS:
        raise ValueError(f"неизвестная группа себестоимости: {kind}")

    def _get(field: str) -> object:
        if isinstance(params, CostGroupParams):
            return getattr(params, field)
        if field not in params:
            raise ValueError(f"не задано поле параметров группы: {field}")
        return params[field]

    cleaned = {
        "general_rub_m3": _check_range("general_rub_m3", _get("general_rub_m3"), min_val=0.0),
        "payroll_rub_m3": _check_range("payroll_rub_m3", _get("payroll_rub_m3"), min_val=0.0),
        "forming_rub_m3": _check_range("forming_rub_m3", _get("forming_rub_m3"), min_val=0.0),
        "other_rub_m3": _check_range("other_rub_m3", _get("other_rub_m3"), min_val=0.0),
        "inflation_rate": _check_range("inflation_rate", _get("inflation_rate"), min_val=0.0, max_val=2.0),
        "markup_coef": _check_range("markup_coef", _get("markup_coef"), min_val=1.0, max_val=5.0),
        "vat_coef": _check_range("vat_coef", _get("vat_coef"), min_val=1.0, max_val=2.0),
        "surcharge_coef": _check_range("surcharge_coef", _get("surcharge_coef"), min_val=1.0, max_val=2.0),
        "additive_pct_of_cement": _check_range(
            "additive_pct_of_cement", _get("additive_pct_of_cement"), min_val=0.0
        ),
    }

    overhead_sum = (
        cleaned["general_rub_m3"]
        + cleaned["payroll_rub_m3"]
        + cleaned["forming_rub_m3"]
        + cleaned["other_rub_m3"]
    )
    if overhead_sum == 0.0:
        if not confirm_zero_overhead:
            raise ZeroOverheadConfirmationRequired(
                f"для группы {kind} сумма накладных равна 0: требуется confirm_zero_overhead=True и комментарий"
            )
        cleaned_comment = (comment or "").strip()
        non_space_len = len("".join(cleaned_comment.split()))
        if non_space_len < 5:
            raise ZeroOverheadConfirmationRequired(
                "комментарий к нулевым накладным должен содержать не менее 5 непробельных символов"
            )
        return cleaned, True, cleaned_comment

    return cleaned, False, None


def _compute_cost_state_sha256(
    articles: dict[str, CostArticlePrice],
    recipes: dict[tuple[str, str], CostRecipe],
    groups: dict[str, CostGroupParams],
) -> str:
    import hashlib
    import json

    payload = {
        "articles": [
            [code, articles[code].unit, articles[code].price]
            for code in sorted(articles)
        ],
        "recipes": [
            [
                gk,
                gr,
                recipes[(gk, gr)].cement_kg_m3,
                recipes[(gk, gr)].sand_kg_m3,
                recipes[(gk, gr)].crushed_kg_m3,
                recipes[(gk, gr)].crushed_article,
            ]
            for gk, gr in sorted(recipes)
        ],
        "groups": [
            [
                gk,
                groups[gk].general_rub_m3,
                groups[gk].payroll_rub_m3,
                groups[gk].forming_rub_m3,
                groups[gk].other_rub_m3,
                groups[gk].inflation_rate,
                groups[gk].markup_coef,
                groups[gk].vat_coef,
                groups[gk].surcharge_coef,
                groups[gk].additive_pct_of_cement,
                groups[gk].zero_overhead_confirmed,
                groups[gk].zero_overhead_comment,
            ]
            for gk in sorted(groups)
        ],
    }
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _read_cost_state_in_tx(conn: sqlite3.Connection) -> CostState:
    articles: dict[str, CostArticlePrice] = {}
    for row in conn.execute(
        f"""
        SELECT article, display_name, category, unit, price, price_date, updated_at, updated_by
        FROM {COST_ARTICLE_PRICE_TABLE}
        ORDER BY article
        """
    ).fetchall():
        item = CostArticlePrice(
            article=str(row[0]),
            display_name=str(row[1]),
            category=str(row[2]),
            unit=str(row[3]),
            price=float(row[4]),
            price_date=str(row[5]),
            updated_at=str(row[6]),
            updated_by=None if row[7] is None else int(row[7]),
        )
        articles[item.article] = item

    recipes: dict[tuple[str, str], CostRecipe] = {}
    for row in conn.execute(
        f"""
        SELECT group_kind, concrete_grade, cement_kg_m3, sand_kg_m3, crushed_kg_m3, crushed_article, updated_at
        FROM {COST_RECIPE_TABLE}
        ORDER BY group_kind, concrete_grade
        """
    ).fetchall():
        rec = CostRecipe(
            group_kind=str(row[0]),
            concrete_grade=str(row[1]),
            cement_kg_m3=float(row[2]),
            sand_kg_m3=float(row[3]),
            crushed_kg_m3=float(row[4]),
            crushed_article=str(row[5]),
            updated_at=str(row[6]),
        )
        recipes[(rec.group_kind, rec.concrete_grade)] = rec

    groups: dict[str, CostGroupParams] = {}
    for row in conn.execute(
        f"""
        SELECT group_kind, general_rub_m3, payroll_rub_m3, forming_rub_m3, other_rub_m3,
               inflation_rate, markup_coef, vat_coef, surcharge_coef, additive_pct_of_cement,
               zero_overhead_confirmed, zero_overhead_comment, updated_at, updated_by
        FROM {COST_GROUP_PARAMS_TABLE}
        ORDER BY group_kind
        """
    ).fetchall():
        grp = CostGroupParams(
            group_kind=str(row[0]),
            general_rub_m3=float(row[1]),
            payroll_rub_m3=float(row[2]),
            forming_rub_m3=float(row[3]),
            other_rub_m3=float(row[4]),
            inflation_rate=float(row[5]),
            markup_coef=float(row[6]),
            vat_coef=float(row[7]),
            surcharge_coef=float(row[8]),
            additive_pct_of_cement=float(row[9]),
            zero_overhead_confirmed=bool(row[10]),
            zero_overhead_comment=None if row[11] is None else str(row[11]),
            updated_at=str(row[12]),
            updated_by=None if row[13] is None else int(row[13]),
        )
        groups[grp.group_kind] = grp

    sha = _compute_cost_state_sha256(articles, recipes, groups)
    return CostState(articles=articles, recipes=recipes, groups=groups, sha256=sha)


def load_cost_state(db_path: str = DEFAULT_DB) -> CostState:
    """Читает единое состояние справочника себестоимости, при необходимости инициализируя БД."""
    ensure_cost_schema(db_path)
    conn = _connect(db_path)
    try:
        conn.execute("BEGIN IMMEDIATE")
        _seed_and_migrate_in_tx(conn)
        state = _read_cost_state_in_tx(conn)
        conn.commit()
        return state
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def update_article_prices(
    db_path: str,
    items: dict[str, float],
    actor: int | None = None,
    *,
    price_date: str | None = None,
) -> CostState:
    """Обновляет цены указанных статей сырья с валидацией через validate_unit_price."""
    from core.cost_catalog import ARTICLES_BY_CODE
    from core.price_validation import validate_unit_price

    validated: list[tuple[str, float]] = []
    for code, raw_price in items.items():
        if code not in ARTICLES_BY_CODE:
            raise ValueError(f"неизвестный код статьи сырья: {code}")
        num = _finite_number(f"цена статьи {code}", raw_price)
        price = validate_unit_price(num, label=f"цена статьи {code}")
        validated.append((code, price))

    ensure_cost_schema(db_path)
    conn = _connect(db_path)
    try:
        conn.execute("BEGIN IMMEDIATE")
        _seed_and_migrate_in_tx(conn)
        now = _now_iso()
        for code, price in validated:
            if price_date is not None:
                conn.execute(
                    f"""
                    UPDATE {COST_ARTICLE_PRICE_TABLE}
                    SET price = ?, price_date = ?, updated_at = ?, updated_by = ?
                    WHERE article = ?
                    """,
                    (price, price_date, now, actor, code),
                )
            else:
                conn.execute(
                    f"""
                    UPDATE {COST_ARTICLE_PRICE_TABLE}
                    SET price = ?, updated_at = ?, updated_by = ?
                    WHERE article = ?
                    """,
                    (price, now, actor, code),
                )
        state = _read_cost_state_in_tx(conn)
        conn.commit()
        return state
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def update_recipes(
    db_path: str,
    group: str,
    items: dict[str, CostRecipe | dict[str, object]],
) -> CostState:
    """Обновляет рецепты бетона указанной группы."""
    from core.cost_catalog import COST_GROUPS

    if group not in COST_GROUPS:
        raise ValueError(f"неизвестная группа себестоимости: {group}")

    allowed_grades = {
        rec.concrete_grade for rec in DEFAULT_COST_RECIPES if rec.group_kind == group
    }
    valid_crushed = {ARTICLE_CRUSHED_20, ARTICLE_CRUSHED_5}

    validated: list[tuple[str, float, float, float, str | None]] = []
    for grade, raw in items.items():
        if grade not in allowed_grades:
            raise ValueError(f"неизвестный класс бетона {grade} для группы {group}")
        if isinstance(raw, CostRecipe):
            c = _check_range("cement_kg_m3", raw.cement_kg_m3, min_val=0.0)
            s = _check_range("sand_kg_m3", raw.sand_kg_m3, min_val=0.0)
            cr = _check_range("crushed_kg_m3", raw.crushed_kg_m3, min_val=0.0)
            cr_art: str | None = raw.crushed_article
        else:
            c = _check_range("cement_kg_m3", raw["cement_kg_m3"], min_val=0.0)
            s = _check_range("sand_kg_m3", raw["sand_kg_m3"], min_val=0.0)
            cr = _check_range("crushed_kg_m3", raw["crushed_kg_m3"], min_val=0.0)
            cr_art = str(raw["crushed_article"]) if "crushed_article" in raw else None
        if cr_art is not None and cr_art not in valid_crushed:
            raise ValueError(f"недопустимая статья щебня: {cr_art}")
        validated.append((grade, c, s, cr, cr_art))

    ensure_cost_schema(db_path)
    conn = _connect(db_path)
    try:
        conn.execute("BEGIN IMMEDIATE")
        _seed_and_migrate_in_tx(conn)
        now = _now_iso()
        for grade, c, s, cr, cr_art in validated:
            if cr_art is not None:
                conn.execute(
                    f"""
                    UPDATE {COST_RECIPE_TABLE}
                    SET cement_kg_m3 = ?, sand_kg_m3 = ?, crushed_kg_m3 = ?, crushed_article = ?, updated_at = ?
                    WHERE group_kind = ? AND concrete_grade = ?
                    """,
                    (c, s, cr, cr_art, now, group, grade),
                )
            else:
                conn.execute(
                    f"""
                    UPDATE {COST_RECIPE_TABLE}
                    SET cement_kg_m3 = ?, sand_kg_m3 = ?, crushed_kg_m3 = ?, updated_at = ?
                    WHERE group_kind = ? AND concrete_grade = ?
                    """,
                    (c, s, cr, now, group, grade),
                )
        state = _read_cost_state_in_tx(conn)
        conn.commit()
        return state
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def update_group_params(
    db_path: str,
    kind: str,
    params: CostGroupParams | dict[str, object],
    *,
    confirm_zero_overhead: bool = False,
    comment: str | None = None,
    actor: int | None = None,
) -> CostState:
    """Обновляет параметры группы с проверкой правила нулевых накладных (BR-05, SR-04)."""
    cleaned, confirmed, saved_comment = validate_group_params_update(
        kind,
        params,
        confirm_zero_overhead=confirm_zero_overhead,
        comment=comment,
    )

    ensure_cost_schema(db_path)
    conn = _connect(db_path)
    try:
        conn.execute("BEGIN IMMEDIATE")
        _seed_and_migrate_in_tx(conn)
        now = _now_iso()
        conn.execute(
            f"""
            UPDATE {COST_GROUP_PARAMS_TABLE}
            SET general_rub_m3 = ?, payroll_rub_m3 = ?, forming_rub_m3 = ?, other_rub_m3 = ?,
                inflation_rate = ?, markup_coef = ?, vat_coef = ?, surcharge_coef = ?,
                additive_pct_of_cement = ?, zero_overhead_confirmed = ?, zero_overhead_comment = ?,
                updated_at = ?, updated_by = ?
            WHERE group_kind = ?
            """,
            (
                cleaned["general_rub_m3"],
                cleaned["payroll_rub_m3"],
                cleaned["forming_rub_m3"],
                cleaned["other_rub_m3"],
                cleaned["inflation_rate"],
                cleaned["markup_coef"],
                cleaned["vat_coef"],
                cleaned["surcharge_coef"],
                cleaned["additive_pct_of_cement"],
                1 if confirmed else 0,
                saved_comment,
                now,
                actor,
                kind,
            ),
        )
        state = _read_cost_state_in_tx(conn)
        conn.commit()
        return state
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

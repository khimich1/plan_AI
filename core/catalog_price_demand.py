"""Спрос на пустую ячейку прайса из сохранённого КП. Таблица в pb.db, не guid_demand."""

from __future__ import annotations

import json
import sqlite3
from dataclasses import dataclass

from core.bridge_pile_price_db import normalize_bridge_pile_mark_for_lookup
from core.composite_pile_text_normalizer import canonicalize_composite_pile_mark
from core.fbs_price_db import normalize_fbs_mark_for_lookup
from core.march_price_db import normalize_march_mark
from core.price_db import length_m_to_price_length_dm
from core.price_validation import validate_unit_price
from core.step_price_db import normalize_step_mark

STATE_OPEN = "open"
STATE_PRICING = "pricing"
STATE_PRICED = "priced"
STATE_REFUSED = "refused"

KIND_PLATE = "plate"
KIND_PILE = "pile"
KIND_STEP = "step"
KIND_MARCH = "march"
KIND_FBS = "fbs"
KIND_BRIDGE = "bridge_pile"
KIND_COMPOSITE = "composite_pile"

_PRODUCT_TYPE_TO_KIND = {
    "plates": KIND_PLATE,
    "piles": KIND_PILE,
    "steps": KIND_STEP,
    "marches": KIND_MARCH,
    "fbs": KIND_FBS,
    "bridge_piles": KIND_BRIDGE,
    "composite_piles": KIND_COMPOSITE,
}

_GRADE_KINDS = frozenset(
    {KIND_PILE, KIND_MARCH, KIND_FBS, KIND_BRIDGE, KIND_COMPOSITE}
)


@dataclass(frozen=True)
class DemandCell:
    product_kind: str
    cell_key: str
    label: str
    state: str
    kp_ids: tuple[int, ...]
    price: float | None

    def parts(self) -> dict:
        loaded = json.loads(self.cell_key)
        return dict(loaded) if isinstance(loaded, dict) else {}


def ensure_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS catalog_price_demand (
            product_kind TEXT NOT NULL,
            cell_key TEXT NOT NULL,
            label TEXT NOT NULL,
            state TEXT NOT NULL,
            kp_ids_json TEXT NOT NULL,
            price REAL,
            PRIMARY KEY (product_kind, cell_key)
        )
        """
    )


def connect(db_path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path, timeout=30.0)
    conn.row_factory = sqlite3.Row
    ensure_schema(conn)
    return conn


def cell_key_for(parts: dict) -> str:
    return json.dumps(parts, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def cell_for_item(item: dict) -> tuple[str, str, str] | None:
    """Вид, ключ ячейки и подпись. None, если строка не из семи видов."""
    kind = _kind_of(item)
    if kind is None:
        return None
    if kind == KIND_PLATE:
        length_m = float(item.get("length_m") or 0)
        load_class = int(item.get("load_class") or 800)
        length_dm = length_m_to_price_length_dm(length_m)
        load_code = load_class // 100
        parts = {"length_dm": length_dm, "load_code": load_code}
        return kind, cell_key_for(parts), f"{length_dm} дм, {load_code}п"
    mark = _normalized_mark(kind, item)
    if not mark:
        return None
    if kind == KIND_STEP:
        return kind, cell_key_for({"mark": mark}), mark
    grade = str(item.get("concrete_grade") or "B25").strip() or "B25"
    parts = {"concrete_grade": grade, "mark": mark}
    return kind, cell_key_for(parts), f"{mark}, {grade}"


def open_cell(
    conn: sqlite3.Connection,
    *,
    product_kind: str,
    cell_key: str,
    label: str,
    kp_id: int,
) -> bool:
    """Дописать kp_id в открытую ячейку. priced и refused не открываются заново."""
    row = _get(conn, product_kind, cell_key)
    if row is None:
        _insert(conn, product_kind, cell_key, label, STATE_OPEN, [int(kp_id)], None)
        return True
    if row.state != STATE_OPEN:
        return False
    ids = list(row.kp_ids)
    if int(kp_id) not in ids:
        ids.append(int(kp_id))
    _update_ids(conn, product_kind, cell_key, ids, label=label)
    return True


def detach_kp(
    conn: sqlite3.Connection,
    kp_id: int,
    keep: set[tuple[str, str]],
) -> None:
    """Снять kp_id с ячеек вне keep. Пустая open-задача удаляется, цена не пишется."""
    for row in _all(conn):
        if int(kp_id) not in row.kp_ids:
            continue
        if (row.product_kind, row.cell_key) in keep:
            continue
        ids = [item for item in row.kp_ids if item != int(kp_id)]
        if row.state == STATE_OPEN and not ids:
            conn.execute(
                "DELETE FROM catalog_price_demand WHERE product_kind = ? AND cell_key = ?",
                (row.product_kind, row.cell_key),
            )
            continue
        _update_ids(conn, row.product_kind, row.cell_key, ids)


def claim_open_cell(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
) -> tuple[DemandCell | None, str | None]:
    """Атомарно переводит ячейку open -> pricing в короткой BEGIN IMMEDIATE транзакции.

    Возвращает (cell, None) победителю или (None, existing_state) при отсутствии/конфликте.
    """
    prev_isolation = conn.isolation_level
    if conn.in_transaction:
        conn.commit()
    conn.isolation_level = None
    try:
        conn.execute("BEGIN IMMEDIATE")
        try:
            cur = conn.execute(
                """
                UPDATE catalog_price_demand
                SET state = ?
                WHERE product_kind = ? AND cell_key = ? AND state = ?
                """,
                (STATE_PRICING, product_kind, cell_key, STATE_OPEN),
            )
            if cur.rowcount == 1:
                claimed = _get(conn, product_kind, cell_key)
                conn.execute("COMMIT")
                return claimed, None
            existing = _get(conn, product_kind, cell_key)
            conn.execute("COMMIT")
            return None, (existing.state if existing is not None else None)
        except BaseException:
            conn.execute("ROLLBACK")
            raise
    finally:
        conn.isolation_level = prev_isolation


def release_claimed_cell(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
) -> None:
    """Возвращает ячейку из pricing в open при ошибке до записи цены."""
    conn.execute(
        """
        UPDATE catalog_price_demand
        SET state = ?
        WHERE product_kind = ? AND cell_key = ? AND state = ?
        """,
        (STATE_OPEN, product_kind, cell_key, STATE_PRICING),
    )


def mark_priced(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
    price: float,
) -> None:
    conn.execute(
        """
        UPDATE catalog_price_demand
        SET state = ?, price = ?
        WHERE product_kind = ? AND cell_key = ?
        """,
        (STATE_PRICED, float(price), product_kind, cell_key),
    )


def mark_refused(conn: sqlite3.Connection, product_kind: str, cell_key: str) -> None:
    conn.execute(
        """
        UPDATE catalog_price_demand
        SET state = ?, price = NULL
        WHERE product_kind = ? AND cell_key = ?
        """,
        (STATE_REFUSED, product_kind, cell_key),
    )


def get_cell(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
) -> DemandCell | None:
    return _get(conn, product_kind, cell_key)


def list_open(conn: sqlite3.Connection) -> list[DemandCell]:
    cur = conn.execute(
        """
        SELECT product_kind, cell_key, label, state, kp_ids_json, price
        FROM catalog_price_demand
        WHERE state = ?
        ORDER BY product_kind, label
        """,
        (STATE_OPEN,),
    )
    return [_from_row(row) for row in cur.fetchall()]


def write_kind_price(db_path: str, product_kind: str, parts: dict, price: float) -> None:
    """Записать число в таблицу прайса вида. Импорт файла завода не трогаем."""
    price = validate_unit_price(price)
    if product_kind == KIND_PLATE:
        _write_plate_price(db_path, parts, price)
        return
    if product_kind == KIND_PILE:
        _write_mark_grade(db_path, "pile_prices", parts, price, init="pile")
        return
    if product_kind == KIND_STEP:
        _write_step_price(db_path, parts, price)
        return
    if product_kind == KIND_MARCH:
        _write_mark_grade(db_path, "march_prices", parts, price, init="march")
        return
    if product_kind == KIND_FBS:
        _write_fbs_price(db_path, parts, price)
        return
    if product_kind == KIND_BRIDGE:
        _write_mark_grade(db_path, "bridge_pile_prices", parts, price, init="bridge")
        return
    if product_kind == KIND_COMPOSITE:
        _write_mark_grade(db_path, "composite_pile_prices", parts, price, init="composite")
        return
    raise ValueError(f"Неизвестный вид: {product_kind}")


def is_refused(conn: sqlite3.Connection, product_kind: str, cell_key: str) -> bool:
    row = _get(conn, product_kind, cell_key)
    return row is not None and row.state == STATE_REFUSED


def _write_plate_price(db_path: str, parts: dict, price: float) -> None:
    from core.price_db import init_schema

    init_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO prices (length_dm, load_code, price)
            VALUES (?, ?, ?)
            ON CONFLICT(length_dm, load_code) DO UPDATE SET price = excluded.price
            """,
            (int(parts["length_dm"]), int(parts["load_code"]), float(price)),
        )


def _write_step_price(db_path: str, parts: dict, price: float) -> None:
    from core.step_price_db import init_step_prices_schema

    init_step_prices_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO step_prices (mark, price)
            VALUES (?, ?)
            ON CONFLICT(mark) DO UPDATE SET price = excluded.price
            """,
            (str(parts["mark"]), float(price)),
        )


def _write_fbs_price(db_path: str, parts: dict, price: float) -> None:
    from core.fbs_price_db import FBS_GRADE_CODES, init_fbs_prices_schema

    grade = str(parts.get("concrete_grade") or "").strip()
    if grade not in FBS_GRADE_CODES:
        raise ValueError(f"Класс бетона ФБС не из прайса: {grade}")
    init_fbs_prices_schema(db_path)
    _upsert_mark_grade(db_path, "fbs_prices", str(parts["mark"]), grade, price)


def _write_mark_grade(
    db_path: str,
    table: str,
    parts: dict,
    price: float,
    *,
    init: str,
) -> None:
    if init == "pile":
        from core.pile_price_db import init_pile_prices_schema

        init_pile_prices_schema(db_path)
    elif init == "march":
        from core.march_price_db import init_march_prices_schema

        init_march_prices_schema(db_path)
    elif init == "bridge":
        from core.bridge_pile_price_db import init_bridge_pile_prices_schema

        init_bridge_pile_prices_schema(db_path)
    elif init == "composite":
        from core.composite_pile_price_db import init_composite_pile_prices_schema

        init_composite_pile_prices_schema(db_path)
    _upsert_mark_grade(
        db_path,
        table,
        str(parts["mark"]),
        str(parts.get("concrete_grade") or "B25"),
        price,
    )


def _upsert_mark_grade(
    db_path: str,
    table: str,
    mark: str,
    grade: str,
    price: float,
) -> None:
    if table not in {
        "pile_prices",
        "march_prices",
        "fbs_prices",
        "bridge_pile_prices",
        "composite_pile_prices",
    }:
        raise ValueError(f"Неизвестная таблица прайса: {table}")
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            f"""
            INSERT INTO {table} (mark, concrete_grade, price)
            VALUES (?, ?, ?)
            ON CONFLICT(mark, concrete_grade) DO UPDATE SET price = excluded.price
            """,
            (mark, grade, float(price)),
        )


def _kind_of(item: dict) -> str | None:
    kind = str(item.get("product_kind") or "").strip().lower()
    if kind in _PRODUCT_TYPE_TO_KIND.values():
        return kind
    product_type = str(item.get("product_type") or "").strip().lower()
    mapped = _PRODUCT_TYPE_TO_KIND.get(product_type)
    if mapped:
        return mapped
    if item.get("length_m") is not None and not item.get("mark"):
        return KIND_PLATE
    return None


def _normalized_mark(kind: str, item: dict) -> str:
    raw = str(item.get("mark") or item.get("name") or "").strip()
    if kind == KIND_STEP:
        return normalize_step_mark(raw)
    if kind == KIND_MARCH:
        return normalize_march_mark(raw)
    if kind == KIND_FBS:
        return normalize_fbs_mark_for_lookup(raw)
    if kind == KIND_BRIDGE:
        return normalize_bridge_pile_mark_for_lookup(raw)
    if kind == KIND_COMPOSITE:
        return canonicalize_composite_pile_mark(raw)
    return raw


def _insert(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
    label: str,
    state: str,
    kp_ids: list[int],
    price: float | None,
) -> None:
    conn.execute(
        """
        INSERT INTO catalog_price_demand (
            product_kind, cell_key, label, state, kp_ids_json, price
        ) VALUES (?, ?, ?, ?, ?, ?)
        """,
        (product_kind, cell_key, label, state, json.dumps(kp_ids), price),
    )


def _update_ids(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
    kp_ids: list[int],
    *,
    label: str | None = None,
) -> None:
    if label is None:
        conn.execute(
            """
            UPDATE catalog_price_demand
            SET kp_ids_json = ?
            WHERE product_kind = ? AND cell_key = ?
            """,
            (json.dumps(kp_ids), product_kind, cell_key),
        )
        return
    conn.execute(
        """
        UPDATE catalog_price_demand
        SET kp_ids_json = ?, label = ?
        WHERE product_kind = ? AND cell_key = ?
        """,
        (json.dumps(kp_ids), label, product_kind, cell_key),
    )


def _get(
    conn: sqlite3.Connection,
    product_kind: str,
    cell_key: str,
) -> DemandCell | None:
    row = conn.execute(
        """
        SELECT product_kind, cell_key, label, state, kp_ids_json, price
        FROM catalog_price_demand
        WHERE product_kind = ? AND cell_key = ?
        """,
        (product_kind, cell_key),
    ).fetchone()
    if row is None:
        return None
    return _from_row(row)


def _all(conn: sqlite3.Connection) -> list[DemandCell]:
    cur = conn.execute(
        """
        SELECT product_kind, cell_key, label, state, kp_ids_json, price
        FROM catalog_price_demand
        """
    )
    return [_from_row(row) for row in cur.fetchall()]


def _from_row(row: sqlite3.Row) -> DemandCell:
    raw_ids = json.loads(row["kp_ids_json"] or "[]")
    price = row["price"]
    return DemandCell(
        product_kind=str(row["product_kind"]),
        cell_key=str(row["cell_key"]),
        label=str(row["label"]),
        state=str(row["state"]),
        kp_ids=tuple(int(item) for item in raw_ids),
        price=None if price is None else float(price),
    )

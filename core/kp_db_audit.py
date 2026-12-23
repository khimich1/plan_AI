"""Plate status audit log persistence (A5 — single implementation)."""

from __future__ import annotations

import sqlite3
from sqlite3 import Cursor
from typing import Optional


def audit_append(
    cur: Cursor,
    *,
    plate_id: Optional[int],
    kp_id: int,
    plate_name: Optional[str],
    plan_id: Optional[str],
    day_number: Optional[int],
    from_status: Optional[str],
    to_status: str,
    qty: int,
    reason: str,
    actor: Optional[str],
    shipment_id: Optional[int] = None,
    origin_plate_id: Optional[int] = None,
    length_m: Optional[float] = None,
    width_m: Optional[float] = None,
    load_class: Optional[int] = None,
) -> None:
    """Insert one row into ``plate_status_log`` (same transaction as caller).

    ``shipment_id`` заполняется только для отгрузок (reason ``sgp_ship``);
    остальные вызовы оставляют NULL.
    ``origin_plate_id`` — ключ спроса: после разреза плана и purge строки
    график всё ещё может отнести выпуск к позициям партии.
    Размеры identity пишутся в журнал, чтобы после purge unlink сверял
    конкретную списанную строку, а не любую марку того же имени.
    """
    if origin_plate_id is None:
        origin_plate_id = _demand_plate_id(cur, plate_id)
    live_dims = _live_plate_dimensions(cur, plate_id)
    if live_dims is not None:
        if length_m is None:
            length_m = live_dims[0]
        if width_m is None:
            width_m = live_dims[1]
        if load_class is None:
            load_class = live_dims[2]
    log_cols = _table_columns(cur, "plate_status_log")
    columns = [
        "plate_id",
        "kp_id",
        "plate_name",
        "plan_id",
        "day_number",
        "from_status",
        "to_status",
        "qty",
        "reason",
        "actor",
        "shipment_id",
        "origin_plate_id",
    ]
    values: list[object] = [
        plate_id,
        int(kp_id),
        plate_name,
        plan_id,
        day_number,
        from_status,
        to_status,
        int(qty),
        reason,
        actor,
        shipment_id,
        origin_plate_id,
    ]
    if "length_m" in log_cols:
        columns.extend(["length_m", "width_m", "load_class"])
        values.extend([length_m, width_m, load_class])
    placeholders = ", ".join("?" for _ in columns)
    cur.execute(
        f"""
        INSERT INTO plate_status_log (
            {", ".join(columns)}
        ) VALUES ({placeholders})
        """,
        values,
    )


def _table_columns(cur: Cursor, table: str) -> set[str]:
    cur.execute(f"PRAGMA table_info({table})")
    return {row[1] for row in cur.fetchall()}


def _live_plate_dimensions(
    cur: Cursor, plate_id: Optional[int]
) -> tuple[object, object, object] | None:
    if plate_id is None:
        return None
    try:
        cur.execute(
            """
            SELECT length_m, width_m, load_class
            FROM kp_plates
            WHERE id = ?
            """,
            (int(plate_id),),
        )
    except sqlite3.OperationalError:
        return None
    row = cur.fetchone()
    if row is None:
        return None
    return row[0], row[1], row[2]


def _demand_plate_id(cur: Cursor, plate_id: Optional[int]) -> Optional[int]:
    if plate_id is None:
        return None
    try:
        cur.execute(
            "SELECT origin_plate_id FROM kp_plates WHERE id = ?",
            (int(plate_id),),
        )
    except sqlite3.OperationalError:
        return int(plate_id)
    row = cur.fetchone()
    if row is None:
        return int(plate_id)
    origin = row[0]
    return int(origin) if origin is not None else int(plate_id)

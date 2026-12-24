#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Свёртка GUID мостовой сваи: ключ цены, одно изделие, прайсовая марка.

Хранение справочника GUID остаётся точным. Модуль только читает справочник
и прайс; точный поиск по марке сюда не входит.
"""

from __future__ import annotations

import sqlite3
from typing import Iterable, Optional, Sequence

from core.bridge_pile_price_db import (
    BRIDGE_PILE_GRADE_CODES,
    normalize_bridge_pile_mark_for_lookup,
)
from core.nomenclature_guid import NomenclatureGuidRow

BRIDGE_KIND = "bridge_pile"
INVOICE_STATUSES = frozenset({"auto", "manual"})
_PRICE_TABLE = "bridge_pile_prices"
_GUID_COLUMNS = (
    "product_kind",
    "mark",
    "guid_1c",
    "guid_1c_u",
    "match_status",
    "match_note",
    "updated_at",
)
_GUID_SELECT = ", ".join(_GUID_COLUMNS)


def fold_key(mark: str) -> str:
    """Ключ цены мостовой: C≡С, T≡Т, B≡В, ГОСТ → заводское написание."""
    return normalize_bridge_pile_mark_for_lookup(mark)


def _table_exists(conn: sqlite3.Connection, table: str) -> bool:
    found = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?",
        (table,),
    ).fetchone()
    return found is not None


def _table_columns(conn: sqlite3.Connection, table: str) -> set[str]:
    if not _table_exists(conn, table):
        return set()
    return {str(row[1]) for row in conn.execute(f"PRAGMA table_info({table})")}


def _row_from_tuple(values: tuple) -> NomenclatureGuidRow:
    return NomenclatureGuidRow(
        product_kind=values[0],
        mark=values[1],
        guid_1c=values[2],
        guid_1c_u=values[3],
        match_status=values[4],
        match_note=values[5],
        updated_at=values[6],
    )


def list_bridge_guid_rows(conn: sqlite3.Connection) -> list[NomenclatureGuidRow]:
    """Все строки справочника вида bridge_pile. Таблицы может ещё не быть."""
    if not _table_exists(conn, "nomenclature_guid"):
        return []
    cur = conn.execute(
        f"SELECT {_GUID_SELECT} FROM nomenclature_guid "
        "WHERE product_kind = ? ORDER BY mark",
        (BRIDGE_KIND,),
    )
    return [_row_from_tuple(values) for values in cur]


def price_marks_for_key(conn: sqlite3.Connection, mark: str) -> list[str]:
    """Марки прайса с тем же ключом, в порядке появления в таблице."""
    key = fold_key(mark)
    if not key or not _table_exists(conn, _PRICE_TABLE):
        return []
    found: list[str] = []
    seen: set[str] = set()
    for (raw,) in conn.execute(f"SELECT DISTINCT mark FROM {_PRICE_TABLE}"):
        text = str(raw or "").strip()
        if not text or text in seen:
            continue
        if fold_key(text) != key:
            continue
        seen.add(text)
        found.append(text)
    return found


def _grade_prices(conn: sqlite3.Connection, mark: str) -> dict[str, float]:
    columns = _table_columns(conn, _PRICE_TABLE)
    if "concrete_grade" not in columns or "price" not in columns:
        return {}
    prices: dict[str, float] = {}
    cur = conn.execute(
        f"SELECT concrete_grade, price FROM {_PRICE_TABLE} WHERE mark = ?",
        (mark,),
    )
    for grade, price in cur:
        code = str(grade or "").strip()
        if code not in BRIDGE_PILE_GRADE_CODES or price is None:
            continue
        prices[code] = float(price)
    return prices


def _prices_agree(conn: sqlite3.Connection, marks: Sequence[str]) -> bool:
    """Цены совпадают на каждом общем классе B25/B30. Нет цены — стопа нет."""
    if len(marks) < 2:
        return True
    by_mark = [_grade_prices(conn, item) for item in marks]
    if all(not item for item in by_mark):
        return True
    for grade in BRIDGE_PILE_GRADE_CODES:
        values = [item[grade] for item in by_mark if grade in item]
        if len(values) >= 2 and len(set(values)) > 1:
            return False
    return True


def is_same_bridge_product(conn: sqlite3.Connection, mark: str) -> bool:
    """Одно изделие: не больше одной прайсовой марки либо цены совпали."""
    marks = price_marks_for_key(conn, mark)
    if len(marks) <= 1:
        return True
    return _prices_agree(conn, marks)


def same_bridge_product(conn: sqlite3.Connection, left: str, right: str) -> bool:
    """Два написания — одно изделие, если ключ один и D-price выполнен.

    Точное совпадение после strip — всегда одно изделие, даже если на свёрнутом
    ключе прайсовые написания с разной ценой.
    """
    left_stripped = str(left or "").strip()
    right_stripped = str(right or "").strip()
    if left_stripped and left_stripped == right_stripped:
        return True
    left_key = fold_key(left)
    right_key = fold_key(right)
    if not left_key or left_key != right_key:
        return False
    return is_same_bridge_product(conn, left)


def _ready_guid(row: NomenclatureGuidRow) -> Optional[str]:
    if row.match_status not in INVOICE_STATUSES:
        return None
    guid = str(row.guid_1c or "").strip()
    return guid or None


def rows_for_fold(conn: sqlite3.Connection, mark: str) -> list[NomenclatureGuidRow]:
    """Строки справочника того же изделия. При разной цене — пусто."""
    if not is_same_bridge_product(conn, mark):
        return []
    key = fold_key(mark)
    if not key:
        return []
    return [row for row in list_bridge_guid_rows(conn) if fold_key(row.mark) == key]


def fold_has_ambiguous(conn: sqlite3.Connection, mark: str) -> bool:
    return any(row.match_status == "ambiguous" for row in rows_for_fold(conn, mark))


def ready_guids_for_fold(conn: sqlite3.Connection, mark: str) -> frozenset[str]:
    """Различные готовые GUID изделия. Несколько строк с одним номером — один GUID."""
    found: set[str] = set()
    for row in rows_for_fold(conn, mark):
        guid = _ready_guid(row)
        if guid:
            found.add(guid)
    return frozenset(found)


def _guid_marks_among(
    conn: sqlite3.Connection,
    marks: Iterable[str],
) -> list[str]:
    wanted = {str(item).strip() for item in marks if str(item).strip()}
    found: list[str] = []
    seen: set[str] = set()
    for row in list_bridge_guid_rows(conn):
        if row.mark in wanted and row.mark not in seen:
            seen.add(row.mark)
            found.append(row.mark)
    return found


def catalog_mark_for_bridge(conn: sqlite3.Connection, mark: str) -> str:
    """Прайсовая марка изделия. Нет прайса — марка после strip.

    Два прайсовых написания и цены разошлись — задачи не склеиваются, остаётся
    strip. Цены совпали — написание, которое уже есть ровно в одной строке
    справочника; иначе strip исходной марки (стоп без копии).
    """
    stripped = str(mark or "").strip()
    price_marks = price_marks_for_key(conn, stripped)
    if len(price_marks) == 1:
        return price_marks[0]
    if len(price_marks) == 0:
        return stripped
    if not is_same_bridge_product(conn, stripped):
        return stripped
    existing = _guid_marks_among(conn, price_marks)
    if len(existing) == 1:
        return existing[0]
    return stripped


def collapse_bridge_import_marks(
    conn: sqlite3.Connection,
    marks: Sequence[str],
) -> list[str]:
    """Свернуть марки одного изделия в одну цель записи, если D-price выполнен.

    Иначе вернуть исходные марки: ``_select_target`` увидит несколько и не запишет.
    """
    unique: list[str] = []
    seen: set[str] = set()
    for raw in marks:
        text = str(raw or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        unique.append(text)
    if len(unique) <= 1:
        return unique

    groups: dict[str, list[str]] = {}
    leftover: list[str] = []
    for text in unique:
        key = fold_key(text)
        if not key:
            leftover.append(text)
            continue
        groups.setdefault(key, []).append(text)

    collapsed: list[str] = []
    for key, group in groups.items():
        if len(group) == 1:
            collapsed.append(group[0])
            continue
        sample = group[0]
        if not is_same_bridge_product(conn, sample):
            collapsed.extend(group)
            continue
        price_marks = price_marks_for_key(conn, sample)
        if len(price_marks) == 1:
            collapsed.append(price_marks[0])
            continue
        if len(price_marks) >= 2 and _prices_agree(conn, price_marks):
            existing = _guid_marks_among(conn, price_marks)
            if len(existing) == 1:
                collapsed.append(existing[0])
                continue
        collapsed.extend(group)
    collapsed.extend(leftover)
    # Сохранить порядок и уникальность
    result: list[str] = []
    seen_out: set[str] = set()
    for text in collapsed:
        if text in seen_out:
            continue
        seen_out.add(text)
        result.append(text)
    return result


__all__ = [
    "BRIDGE_KIND",
    "INVOICE_STATUSES",
    "catalog_mark_for_bridge",
    "collapse_bridge_import_marks",
    "fold_has_ambiguous",
    "fold_key",
    "is_same_bridge_product",
    "list_bridge_guid_rows",
    "price_marks_for_key",
    "ready_guids_for_fold",
    "rows_for_fold",
    "same_bridge_product",
]

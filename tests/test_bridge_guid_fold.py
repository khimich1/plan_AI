"""GB-001: свёртка GUID мостовой — ключ цены, одно изделие, прайсовая марка."""

from __future__ import annotations

import inspect
import sqlite3
from pathlib import Path

import pytest

from core.bridge_guid_fold import (
    catalog_mark_for_bridge,
    fold_key,
    is_same_bridge_product,
    ready_guids_for_fold,
    same_bridge_product,
)
from core.nomenclature_guid import ensure_schema as ensure_guid_schema
from core.nomenclature_guid import get_by_mark, upsert

LATIN_GUID = "46850a10-a7e5-11eb-8f80-04d9f5387845"
OTHER_GUID = "22222222-2222-2222-2222-222222222222"


@pytest.fixture
def conn(tmp_path: Path) -> sqlite3.Connection:
    connection = sqlite3.connect(tmp_path / "pb.db")
    try:
        ensure_guid_schema(connection)
        yield connection
    finally:
        connection.close()


def _seed_price(
    conn: sqlite3.Connection,
    mark: str,
    *,
    b25: float | None = None,
    b30: float | None = None,
) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS bridge_pile_prices (
            mark TEXT NOT NULL,
            concrete_grade TEXT NOT NULL,
            price REAL NOT NULL,
            PRIMARY KEY (mark, concrete_grade)
        )
        """
    )
    if b25 is not None:
        conn.execute(
            "INSERT INTO bridge_pile_prices (mark, concrete_grade, price) VALUES (?, 'B25', ?)",
            (mark, b25),
        )
    if b30 is not None:
        conn.execute(
            "INSERT INTO bridge_pile_prices (mark, concrete_grade, price) VALUES (?, 'B30', ?)",
            (mark, b30),
        )


def test_fold_key_glues_cyrillic_and_latin_letters() -> None:
    assert fold_key("С8-35Т7") == fold_key("C8-35T7")
    assert fold_key("C9-35T6") != fold_key("C9-35T7")


def test_ready_guids_finds_latin_guid_for_cyrillic_mark(conn: sqlite3.Connection) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=LATIN_GUID, match_status="auto")

    found = ready_guids_for_fold(conn, "С8-35Т7")

    assert found == frozenset({LATIN_GUID})


def test_two_distinct_guids_are_both_returned_without_choice(
    conn: sqlite3.Connection,
) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=LATIN_GUID, match_status="auto")
    upsert(conn, "bridge_pile", "С8-35Т7", guid_1c=OTHER_GUID, match_status="manual")

    found = ready_guids_for_fold(conn, "С8-35Т7")

    assert found == frozenset({LATIN_GUID, OTHER_GUID})


def test_c13_different_b25_prices_are_not_one_product(conn: sqlite3.Connection) -> None:
    _seed_price(conn, "C13-40B6", b25=89284)
    _seed_price(conn, "С13-40B6", b25=107142)

    assert is_same_bridge_product(conn, "C13-40B6") is False
    assert is_same_bridge_product(conn, "С13-40B6") is False


def test_exact_same_c13_mark_is_same_product_even_when_prices_differ(
    conn: sqlite3.Connection,
) -> None:
    _seed_price(conn, "C13-40B6", b25=89284)
    _seed_price(conn, "С13-40B6", b25=107142)

    assert same_bridge_product(conn, "C13-40B6", "C13-40B6") is True
    assert same_bridge_product(conn, "  C13-40B6  ", "C13-40B6") is True


def test_c13_different_spellings_are_not_same_product_when_prices_differ(
    conn: sqlite3.Connection,
) -> None:
    _seed_price(conn, "C13-40B6", b25=89284)
    _seed_price(conn, "С13-40B6", b25=107142)

    assert same_bridge_product(conn, "C13-40B6", "С13-40B6") is False
    assert same_bridge_product(conn, "С13-40B6", "C13-40B6") is False


def test_catalog_mark_uses_single_price_spelling_c9(conn: sqlite3.Connection) -> None:
    _seed_price(conn, "С9-35T7", b25=1000)

    assert catalog_mark_for_bridge(conn, "с9-35Т7") == "С9-35T7"
    assert catalog_mark_for_bridge(conn, "С9-35T7") == "С9-35T7"


def test_catalog_mark_uses_single_price_spelling_t1(conn: sqlite3.Connection) -> None:
    _seed_price(conn, "C8-35T1", b25=1000)

    assert catalog_mark_for_bridge(conn, "С8-35Т1") == "C8-35T1"


def test_no_price_table_keeps_letter_fold_and_stripped_mark(
    conn: sqlite3.Connection,
) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=LATIN_GUID, match_status="auto")

    assert is_same_bridge_product(conn, "С8-35Т7") is True
    assert ready_guids_for_fold(conn, "С8-35Т7") == frozenset({LATIN_GUID})
    assert catalog_mark_for_bridge(conn, "  С8-35Т7  ") == "С8-35Т7"


def test_c13_fold_does_not_take_neighbor_guid_when_prices_differ(
    conn: sqlite3.Connection,
) -> None:
    _seed_price(conn, "C13-40B6", b25=89284)
    _seed_price(conn, "С13-40B6", b25=107142)
    upsert(conn, "bridge_pile", "C13-40B6", guid_1c=LATIN_GUID, match_status="auto")

    assert ready_guids_for_fold(conn, "С13-40B6") == frozenset()


def test_get_by_mark_stays_exact_and_is_not_the_fold_entry(
    conn: sqlite3.Connection,
) -> None:
    import core.bridge_guid_fold as fold_mod

    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=LATIN_GUID, match_status="auto")

    assert get_by_mark(conn, "bridge_pile", "С8-35Т7") is None
    source = inspect.getsource(fold_mod)
    assert "get_by_mark" not in source
    signature = inspect.signature(get_by_mark)
    assert list(signature.parameters) == ["conn", "product_kind", "mark"]

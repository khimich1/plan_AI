"""GPS-005: sync 1C pricelist rows into nomenclature_guid."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest

from core.nomenclature_guid import ensure_schema, get_by_mark, upsert
from core.nomenclature_sync import (
    FIELD_PLAIN,
    FIELD_U,
    infer_product_kind,
    normalize_name,
    sync_pricelist,
)
from core.pricelist_1c_parser import PricelistRow

PLAIN_GUID = "11111111-1111-1111-1111-111111111111"
OTHER_GUID = "22222222-2222-2222-2222-222222222222"
THIRD_GUID = "33333333-3333-3333-3333-333333333333"
U_GUID = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"


@pytest.fixture
def conn(tmp_path: Path) -> sqlite3.Connection:
    connection = sqlite3.connect(tmp_path / "pb.db")
    try:
        yield connection
    finally:
        connection.close()


@pytest.fixture
def db(conn: sqlite3.Connection) -> sqlite3.Connection:
    ensure_schema(conn)
    return conn


def _row(
    guid: str,
    name: str,
    *,
    source: str = "Прайс сваи.xls",
    idx: int = 3,
    price: float | None = None,
) -> PricelistRow:
    return PricelistRow(
        guid=guid,
        name=name,
        price=price,
        unit="шт",
        source_file=source,
        row_index=idx,
    )


def _count(db: sqlite3.Connection) -> int:
    return db.execute("SELECT COUNT(*) FROM nomenclature_guid").fetchone()[0]


def test_unique_match_fills_guid_1c_status_auto(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С30.30-3", match_status="missing")

    report = sync_pricelist(
        db,
        [_row(PLAIN_GUID, "Сваи С 30.30-3")],
        product_kind="pile",
    )

    assert len(report.new_guids) == 1
    assert report.new_guids[0].mark == "С30.30-3"
    assert report.new_guids[0].field == FIELD_PLAIN
    assert report.new_guids[0].guid == PLAIN_GUID
    row = get_by_mark(db, "pile", "С30.30-3")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.guid_1c_u is None
    assert row.match_status == "auto"


def test_second_run_adds_zero_guids(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С30.30-3", match_status="missing")
    rows = [_row(PLAIN_GUID, "Сваи С 30.30-3")]
    first = sync_pricelist(db, rows, product_kind="pile")
    assert len(first.new_guids) == 1

    second = sync_pricelist(db, rows, product_kind="pile")
    assert second.new_guids == ()
    assert second.updated_guids == ()
    assert second.unchanged == 1
    row = get_by_mark(db, "pile", "С30.30-3")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.match_status == "auto"


def test_reinforced_u_fills_guid_1c_u_of_plain_mark(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С40.30-6", match_status="missing")

    report = sync_pricelist(
        db,
        [_row(U_GUID, "Сваи С 40.30-6у")],
        product_kind="pile",
    )

    assert len(report.new_guids) == 1
    assert report.new_guids[0].field == FIELD_U
    row = get_by_mark(db, "pile", "С40.30-6")
    assert row is not None
    assert row.guid_1c is None
    assert row.guid_1c_u == U_GUID
    assert row.match_status == "auto"
    assert get_by_mark(db, "pile", "С40.30-6у") is None
    assert _count(db) == 1


def test_two_guids_same_name_ambiguous_no_auto_pick(db: sqlite3.Connection) -> None:
    upsert(
        db,
        "pile",
        "С50.30-8",
        guid_1c=PLAIN_GUID,
        match_status="auto",
    )

    report = sync_pricelist(
        db,
        [
            _row(OTHER_GUID, "Сваи С 50.30-8", idx=3),
            _row(THIRD_GUID, "Сваи C 50.30-8", idx=4),
        ],
        product_kind="pile",
    )

    assert report.new_guids == ()
    assert len(report.ambiguous) == 1
    assert report.ambiguous[0].mark == "С50.30-8"
    assert set(report.ambiguous[0].guids) == {OTHER_GUID, THIRD_GUID}
    row = get_by_mark(db, "pile", "С50.30-8")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.match_status == "ambiguous"
    assert OTHER_GUID in (row.match_note or "")
    assert THIRD_GUID in (row.match_note or "")


def test_plates_unknown_kind_not_inserted(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С30.30-3", match_status="missing")
    plate_rows = [
        _row(
            PLAIN_GUID,
            "Плиты ПБ 51-12-8",
            source="Прайс плиты.xls",
        )
    ]

    skipped = sync_pricelist(db, plate_rows, product_kind="plates")
    inferred = sync_pricelist(db, plate_rows)

    assert _count(db) == 1
    assert get_by_mark(db, "pile", "С30.30-3") is not None
    kinds = {
        row[0]
        for row in db.execute("SELECT DISTINCT product_kind FROM nomenclature_guid")
    }
    assert kinds == {"pile"}
    assert len(skipped.unmatched_1c) == 1
    assert len(inferred.unmatched_1c) == 1
    assert infer_product_kind("Прайс плиты.xls") is None


def test_latin_c_matches_cyrillic_mark(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С60.30-6", match_status="missing")

    report = sync_pricelist(
        db,
        [_row(PLAIN_GUID, "Сваи C 60.30-6")],
        product_kind="pile",
    )

    assert normalize_name("Сваи C 60.30-6") == normalize_name("Сваи С 60.30-6")
    assert len(report.new_guids) == 1
    row = get_by_mark(db, "pile", "С60.30-6")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.match_status == "auto"


def test_disappeared_seeded_row_not_in_file(db: sqlite3.Connection) -> None:
    upsert(
        db,
        "pile",
        "С70.30-8",
        guid_1c=PLAIN_GUID,
        match_status="auto",
    )
    upsert(db, "pile", "С30.30-3", match_status="missing")

    report = sync_pricelist(
        db,
        [_row(OTHER_GUID, "Сваи С 30.30-3")],
        product_kind="pile",
    )

    assert [item.mark for item in report.disappeared] == ["С70.30-8"]
    leftover = get_by_mark(db, "pile", "С70.30-8")
    assert leftover is not None
    assert leftover.guid_1c == PLAIN_GUID
    assert leftover.match_status == "auto"
    filled = get_by_mark(db, "pile", "С30.30-3")
    assert filled is not None
    assert filled.guid_1c == OTHER_GUID


def test_plain_and_u_together_then_idempotent(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С80.30-10", match_status="missing")
    rows = [
        _row(PLAIN_GUID, "Сваи С 80.30-10", idx=3),
        _row(U_GUID, "Сваи С 80.30-10у", idx=4),
    ]
    first = sync_pricelist(db, rows, product_kind="pile")
    assert {item.field for item in first.new_guids} == {FIELD_PLAIN, FIELD_U}

    second = sync_pricelist(db, rows, product_kind="pile")
    assert second.new_guids == ()
    assert second.unchanged == 2
    row = get_by_mark(db, "pile", "С80.30-10")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.guid_1c_u == U_GUID


def test_manual_guid_not_overwritten(db: sqlite3.Connection) -> None:
    upsert(
        db,
        "pile",
        "С90.30-12",
        guid_1c=PLAIN_GUID,
        match_status="manual",
        match_note="выбрала бухгалтерия",
    )

    report = sync_pricelist(
        db,
        [_row(OTHER_GUID, "Сваи С 90.30-12")],
        product_kind="pile",
    )

    assert report.new_guids == ()
    assert report.updated_guids == ()
    row = get_by_mark(db, "pile", "С90.30-12")
    assert row is not None
    assert row.guid_1c == PLAIN_GUID
    assert row.match_status == "manual"
    assert row.match_note == "выбрала бухгалтерия"


def test_auto_unique_guid_change_updates(db: sqlite3.Connection) -> None:
    upsert(
        db,
        "pile",
        "С100.30-12",
        guid_1c=PLAIN_GUID,
        match_status="auto",
    )

    report = sync_pricelist(
        db,
        [_row(OTHER_GUID, "Сваи С 100.30-12")],
        product_kind="pile",
    )

    assert report.new_guids == ()
    assert len(report.updated_guids) == 1
    row = get_by_mark(db, "pile", "С100.30-12")
    assert row is not None
    assert row.guid_1c == OTHER_GUID
    assert row.match_status == "auto"


def test_fbs_and_bridge_and_stairs_name_mapping(db: sqlite3.Connection) -> None:
    upsert(db, "fbs", "ФБС 9.3.6-Т", match_status="missing")
    upsert(db, "bridge_pile", "С13-40T7", match_status="missing")
    upsert(db, "stair_flight", "1ЛМ 30-11-15-4", match_status="missing")
    upsert(db, "stair_step", "ЛС11", match_status="missing")

    fbs = sync_pricelist(
        db,
        [_row(PLAIN_GUID, "Блоки ФБС 9.3.6-Т", source="Прайс блоки.xls")],
        product_kind="fbs",
    )
    bridge = sync_pricelist(
        db,
        [
            _row(
                OTHER_GUID,
                "Сваи мостовые С 13.40-Т7",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )
    march = sync_pricelist(
        db,
        [_row(THIRD_GUID, "Лестничные марши 1ЛМ 30-11-15-4", source="lm.xls")],
        product_kind="stair_flight",
    )
    step = sync_pricelist(
        db,
        [_row(U_GUID, "Лестничные ступени ЛС-11", source="lm.xls")],
        product_kind="stair_step",
    )

    assert len(fbs.new_guids) == 1
    assert len(bridge.new_guids) == 1
    assert len(march.new_guids) == 1
    assert len(step.new_guids) == 1
    assert get_by_mark(db, "fbs", "ФБС 9.3.6-Т").guid_1c == PLAIN_GUID
    assert get_by_mark(db, "bridge_pile", "С13-40T7").guid_1c == OTHER_GUID
    assert get_by_mark(db, "stair_flight", "1ЛМ 30-11-15-4").guid_1c == THIRD_GUID
    assert get_by_mark(db, "stair_step", "ЛС11").guid_1c == U_GUID


def test_unmatched_1c_not_inserted(db: sqlite3.Connection) -> None:
    upsert(db, "pile", "С30.30-3", match_status="missing")

    report = sync_pricelist(
        db,
        [_row(PLAIN_GUID, "Сваи С 30.30-3"), _row(OTHER_GUID, "Сваи С 999.30-1")],
        product_kind="pile",
    )

    assert [item.name for item in report.unmatched_1c] == ["Сваи С 999.30-1"]
    assert _count(db) == 1
    assert get_by_mark(db, "pile", "С999.30-1") is None


def test_unknown_product_kind_raises(db: sqlite3.Connection) -> None:
    with pytest.raises(ValueError, match="Unknown product_kind"):
        sync_pricelist(db, [_row(PLAIN_GUID, "X")], product_kind="widget")


# --- GB-008: допуск импорта мостовой — одна цель на прайсовую марку ----------


def _seed_bridge_price(db: sqlite3.Connection, mark: str, *, b25: float = 1000) -> None:
    db.execute(
        """
        CREATE TABLE IF NOT EXISTS bridge_pile_prices (
            mark TEXT NOT NULL,
            concrete_grade TEXT NOT NULL,
            price REAL NOT NULL,
            PRIMARY KEY (mark, concrete_grade)
        )
        """
    )
    db.execute(
        "INSERT INTO bridge_pile_prices (mark, concrete_grade, price) VALUES (?, 'B25', ?)",
        (mark, b25),
    )


def _seed_open_demand(db: sqlite3.Connection, mark: str) -> None:
    from core.guid_demand import ensure_schema as ensure_demand_schema

    ensure_demand_schema(db)
    db.execute(
        """
        INSERT INTO guid_demand (
            product_kind, mark, field, reason, hint, state,
            kp_ids_json, opened_at, resolved_at
        ) VALUES (
            'bridge_pile', ?, 'guid_1c', 'нет GUID 1С',
            'заведите карточку в 1С и загрузите отчёт', 'open',
            '[186]', '2026-12-24T00:00:00Z', NULL
        )
        """,
        (mark,),
    )


def test_bridge_price_and_other_demand_spelling_write_price_mark(
    db: sqlite3.Connection,
) -> None:
    _seed_bridge_price(db, "С9-35T7")
    _seed_open_demand(db, "C9-35T7")
    before = db.execute("SELECT COUNT(*) FROM bridge_pile_prices").fetchone()[0]

    report = sync_pricelist(
        db,
        [
            _row(
                PLAIN_GUID,
                "Сваи мостовые С 9.35-Т7",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    stored = get_by_mark(db, "bridge_pile", "С9-35T7")
    assert stored is not None
    assert stored.guid_1c == PLAIN_GUID
    assert stored.match_status == "auto"
    assert get_by_mark(db, "bridge_pile", "C9-35T7") is None
    assert get_by_mark(db, "bridge_pile", "с9-35Т7") is None
    assert db.execute("SELECT COUNT(*) FROM bridge_pile_prices").fetchone()[0] == before
    assert len(report.new_guids) == 1
    assert report.new_guids[0].mark == "С9-35T7"


def test_bridge_two_guids_same_name_still_no_auto_write(db: sqlite3.Connection) -> None:
    _seed_bridge_price(db, "С9-35T7")
    upsert(db, "bridge_pile", "С9-35T7", match_status="missing")

    report = sync_pricelist(
        db,
        [
            _row(PLAIN_GUID, "Сваи мостовые С 9.35-Т7", source="bridge.xls", idx=3),
            _row(OTHER_GUID, "Сваи мостовые С 9.35-Т7", source="bridge.xls", idx=4),
        ],
        product_kind="bridge_pile",
    )

    stored = get_by_mark(db, "bridge_pile", "С9-35T7")
    assert stored is not None
    assert stored.guid_1c is None
    assert stored.match_status == "ambiguous"
    assert report.new_guids == ()


def test_bridge_neighbor_b25_name_does_not_fill_t7(db: sqlite3.Connection) -> None:
    upsert(db, "bridge_pile", "C8-35T7", match_status="missing")

    sync_pricelist(
        db,
        [
            _row(
                PLAIN_GUID,
                "Сваи мостовые С 8.35-Т7 В25",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    stored = get_by_mark(db, "bridge_pile", "C8-35T7")
    assert stored is not None
    assert stored.guid_1c is None


def test_c13_b6_different_prices_do_not_write_guid(db: sqlite3.Connection) -> None:
    _seed_bridge_price(db, "C13-40B6", b25=89284)
    _seed_bridge_price(db, "С13-40B6", b25=107142)

    sync_pricelist(
        db,
        [
            _row(
                PLAIN_GUID,
                "Сваи мостовые С 13.40-В6",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    left = get_by_mark(db, "bridge_pile", "C13-40B6")
    right = get_by_mark(db, "bridge_pile", "С13-40B6")
    for stored in (left, right):
        if stored is None:
            continue
        assert stored.guid_1c is None
    assert not (
        left is not None
        and right is not None
        and left.guid_1c
        and left.guid_1c == right.guid_1c
    )


def test_c13_t6_different_prices_do_not_write_guid(db: sqlite3.Connection) -> None:
    _seed_bridge_price(db, "C13-40T6", b25=89284)
    _seed_bridge_price(db, "С13-40T6", b25=107142)

    sync_pricelist(
        db,
        [
            _row(
                PLAIN_GUID,
                "Сваи мостовые С 13.40-Т6",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    left = get_by_mark(db, "bridge_pile", "C13-40T6")
    right = get_by_mark(db, "bridge_pile", "С13-40T6")
    assert (left.guid_1c if left else None) in (None, "")
    assert (right.guid_1c if right else None) in (None, "")
    if left is not None and right is not None:
        assert not (left.guid_1c and left.guid_1c == right.guid_1c)


def test_two_price_spellings_same_price_write_one_mark_without_copy(
    db: sqlite3.Connection,
) -> None:
    _seed_bridge_price(db, "C13-40B6", b25=89284)
    _seed_bridge_price(db, "С13-40B6", b25=89284)
    upsert(db, "bridge_pile", "C13-40B6", match_status="missing")

    sync_pricelist(
        db,
        [
            _row(
                PLAIN_GUID,
                "Сваи мостовые С 13.40-В6",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    written = [
        row
        for row in (
            get_by_mark(db, "bridge_pile", "C13-40B6"),
            get_by_mark(db, "bridge_pile", "С13-40B6"),
        )
        if row is not None and row.guid_1c
    ]
    assert len(written) == 1
    assert written[0].guid_1c == PLAIN_GUID
    other_mark = "С13-40B6" if written[0].mark == "C13-40B6" else "C13-40B6"
    other = get_by_mark(db, "bridge_pile", other_mark)
    assert other is None or other.guid_1c in (None, "")


def test_bridge_manual_not_overwritten_without_flag(db: sqlite3.Connection) -> None:
    upsert(
        db,
        "bridge_pile",
        "С9-35T7",
        guid_1c=PLAIN_GUID,
        match_status="manual",
    )

    sync_pricelist(
        db,
        [
            _row(
                OTHER_GUID,
                "Сваи мостовые С 9.35-Т7",
                source="Прайс сваи мостовые.xls",
            )
        ],
        product_kind="bridge_pile",
    )

    stored = get_by_mark(db, "bridge_pile", "С9-35T7")
    assert stored is not None
    assert stored.guid_1c == PLAIN_GUID
    assert stored.match_status == "manual"

"""GPS-014 / GPS-028: резолвер GUID для счёта по всем 6 видам."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest

from core.guid_gate import (
    InvoiceGuidBlockError,
    OrderLine,
    assert_invoice_guids,
    check_invoice_guids,
)
from core.nomenclature_guid import ensure_schema as ensure_guid_schema
from core.nomenclature_guid import upsert
from core.plate_guid_choice import ensure_schema as ensure_choice_schema
from core.plate_guid_choice import set_choice

PLAIN_GUID = "11111111-1111-1111-1111-111111111111"
U_GUID = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"
OTHER_GUID = "22222222-2222-2222-2222-222222222222"
PLATE_GUID_A = "aaaaaaaa-1111-1111-1111-111111111111"
PLATE_GUID_B = "bbbbbbbb-1111-1111-1111-111111111111"


def _prays_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS prays_plity (
            "Уникальный идентификатор (Номенклатура)" TEXT,
            "Товар" TEXT
        )
        """
    )


@pytest.fixture
def conn(tmp_path: Path) -> sqlite3.Connection:
    connection = sqlite3.connect(tmp_path / "pb.db")
    try:
        ensure_guid_schema(connection)
        ensure_choice_schema(connection)
        _prays_schema(connection)
        yield connection
    finally:
        connection.close()


def _seed_unique_plate(conn: sqlite3.Connection, name: str, guid: str) -> None:
    conn.execute(
        'INSERT INTO prays_plity ("Уникальный идентификатор (Номенклатура)", "Товар")'
        " VALUES (?, ?)",
        (guid, name),
    )


def _seed_duplicate_plate(conn: sqlite3.Connection, name: str) -> None:
    _seed_unique_plate(conn, name, PLATE_GUID_A)
    _seed_unique_plate(conn, name, PLATE_GUID_B)


def test_six_kinds_ready_when_guid_present(conn: sqlite3.Connection) -> None:
    upsert(conn, "pile", "С30.30-3", guid_1c=PLAIN_GUID, match_status="auto")
    upsert(conn, "bridge_pile", "С13-40T7", guid_1c=PLAIN_GUID, match_status="manual")
    upsert(conn, "fbs", "ФБС 9.3.6-Т", guid_1c=PLAIN_GUID, match_status="auto")
    upsert(conn, "stair_flight", "1ЛМ 30-11-15-4", guid_1c=PLAIN_GUID, match_status="auto")
    upsert(conn, "stair_step", "ЛС11", guid_1c=PLAIN_GUID, match_status="auto")
    _seed_unique_plate(conn, "ПБ 51-12-8", OTHER_GUID)

    report = check_invoice_guids(
        [
            OrderLine("pile", "С30.30-3"),
            OrderLine("bridge_pile", "С13-40T7"),
            OrderLine("fbs", "ФБС 9.3.6-Т"),
            OrderLine("stair_flight", "1ЛМ 30-11-15-4"),
            OrderLine("stair_step", "ЛС11"),
            OrderLine("plate", "ПБ 51-12-8"),
        ],
        conn,
    )

    assert report.missing == ()
    assert len(report.ready) == 6
    by_kind = {item.line.product_kind: item.guid for item in report.ready}
    assert by_kind["pile"] == PLAIN_GUID
    assert by_kind["plate"] == OTHER_GUID


def test_u_suffix_without_guid_1c_u_is_missing(conn: sqlite3.Connection) -> None:
    upsert(conn, "pile", "С110.30-9", guid_1c=PLAIN_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("pile", "С110.30-9у")], conn)

    assert report.ready == ()
    assert len(report.missing) == 1
    item = report.missing[0]
    assert item.line.mark == "С110.30-9у"
    assert "guid_1c_u" in item.reason.lower() or "у" in item.reason.lower()
    assert item.action_hint


def test_u_suffix_with_guid_1c_u_is_ready(conn: sqlite3.Connection) -> None:
    upsert(
        conn,
        "pile",
        "С110.30-9",
        guid_1c=PLAIN_GUID,
        guid_1c_u=U_GUID,
        match_status="auto",
    )

    report = check_invoice_guids([OrderLine("pile", "С110.30-9у")], conn)

    assert report.missing == ()
    assert len(report.ready) == 1
    assert report.ready[0].guid == U_GUID


def test_plate_duplicate_without_choice_is_missing(conn: sqlite3.Connection) -> None:
    _seed_duplicate_plate(conn, "ЛВ60.12-4")

    report = check_invoice_guids([OrderLine("plate", "ЛВ 60.12-4")], conn)

    assert report.ready == ()
    assert len(report.missing) == 1
    assert "дубль" in report.missing[0].reason.lower()
    assert report.missing[0].action_hint


def test_plate_duplicate_with_choice_is_ready(conn: sqlite3.Connection) -> None:
    _seed_duplicate_plate(conn, "ЛВ60.12-4")
    set_choice(
        conn,
        "ЛВ 60.12-4",
        chosen_guid=PLATE_GUID_B,
        chosen_name="ЛВ60.12-4",
    )

    report = check_invoice_guids([OrderLine("plate", "ЛВ60.12-4")], conn)

    assert report.missing == ()
    assert len(report.ready) == 1
    assert report.ready[0].guid == PLATE_GUID_B


def test_custom_mark_without_guid_is_missing(conn: sqlite3.Connection) -> None:
    report = check_invoice_guids([OrderLine("pile", "СГС 80.35")], conn)

    assert report.ready == ()
    assert len(report.missing) == 1
    assert report.missing[0].line.mark == "СГС 80.35"
    assert report.missing[0].action_hint


def test_ambiguous_status_is_missing(conn: sqlite3.Connection) -> None:
    upsert(
        conn,
        "pile",
        "С50.30-8",
        guid_1c=PLAIN_GUID,
        match_status="ambiguous",
        match_note="в 1С несколько GUID",
    )

    report = check_invoice_guids([OrderLine("pile", "С50.30-8")], conn)

    assert report.ready == ()
    assert "дубль" in report.missing[0].reason.lower() or "неоднознач" in report.missing[0].reason.lower()


def test_assert_invoice_guids_raises_with_human_list(conn: sqlite3.Connection) -> None:
    upsert(conn, "fbs", "ФБС 9.3.6-Т", guid_1c=PLAIN_GUID, match_status="auto")

    with pytest.raises(InvoiceGuidBlockError) as caught:
        assert_invoice_guids(
            [
                OrderLine("fbs", "ФБС 9.3.6-Т"),
                OrderLine("pile", "С30.30-3"),
            ],
            conn,
        )

    error = caught.value
    assert error.report.missing
    text = str(error)
    assert "С30.30-3" in text
    assert "завести" in text.lower() or "GUID" in text


@pytest.mark.parametrize(
    ("kind", "mark"),
    [
        ("pile", "С30.30-3"),
        ("bridge_pile", "С13-40T7"),
        ("fbs", "ФБС 9.3.6-Т"),
        ("stair_flight", "1ЛМ 30-11-15-4"),
        ("stair_step", "ЛС11"),
        ("plate", "ПБ 51-12-8"),
    ],
)
def test_assert_blocks_each_of_six_kinds_without_guid(
    conn: sqlite3.Connection, kind: str, mark: str
) -> None:
    with pytest.raises(InvoiceGuidBlockError) as caught:
        assert_invoice_guids([OrderLine(kind, mark)], conn)

    text = str(caught.value)
    assert mark in text
    assert caught.value.report.missing
    assert caught.value.report.ready == ()


def test_assert_blocks_u_suffix_without_guid_1c_u(conn: sqlite3.Connection) -> None:
    upsert(conn, "pile", "С110.30-9", guid_1c=PLAIN_GUID, match_status="auto")

    with pytest.raises(InvoiceGuidBlockError) as caught:
        assert_invoice_guids([OrderLine("pile", "С110.30-9у")], conn)

    text = str(caught.value)
    assert "С110.30-9у" in text
    assert "guid_1c_u" in caught.value.report.missing[0].reason.lower()


def test_plate_load_12_alias_uses_single_12_5_card(conn: sqlite3.Connection) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12,5п", OTHER_GUID)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 71-12-12п")], conn)

    assert report.missing == ()
    assert len(report.ready) == 1
    assert report.ready[0].guid == OTHER_GUID
    assert report.ready[0].line.mark == "Плиты ПБ 71-12-12п"


@pytest.mark.parametrize("mark", ["Плиты ПБ 71-12-12.5п", "Плиты ПБ 71-12-12,50п"])
def test_plate_load_12_spellings_use_12_5_card(conn: sqlite3.Connection, mark: str) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12,5п", OTHER_GUID)

    report = check_invoice_guids([OrderLine("plate", mark)], conn)

    assert report.missing == ()
    assert report.ready[0].guid == OTHER_GUID
    assert report.ready[0].line.mark == mark


def test_plate_load_12_alias_keeps_width_variant(conn: sqlite3.Connection) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 55-7,0-12,5п", OTHER_GUID)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 55-7-12п")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == OTHER_GUID


def test_plate_load_12_alias_duplicate_without_choice_is_missing(conn: sqlite3.Connection) -> None:
    _seed_duplicate_plate(conn, "Плиты ПБ 71-12-12,5п")

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 71-12-12п")], conn)

    assert report.ready == ()
    assert len(report.missing) == 1
    assert report.missing[0].line.mark == "Плиты ПБ 71-12-12п"
    assert "дубль" in report.missing[0].reason.lower()


def test_plate_load_12_alias_duplicate_uses_choice_on_catalog_name(
    conn: sqlite3.Connection,
) -> None:
    _seed_duplicate_plate(conn, "Плиты ПБ 71-12-12,5п")
    set_choice(
        conn,
        "Плиты ПБ 71-12-12,5п",
        chosen_guid=PLATE_GUID_B,
        chosen_name="Плиты ПБ 71-12-12,5п",
    )

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 71-12-12п")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == PLATE_GUID_B
    assert report.ready[0].line.mark == "Плиты ПБ 71-12-12п"


def test_plate_load_12_exact_card_wins_over_12_5(conn: sqlite3.Connection) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12п", PLATE_GUID_A)
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12,5п", PLATE_GUID_B)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 71-12-12п")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == PLATE_GUID_A


def test_plate_load_8_does_not_alias_to_12_5(conn: sqlite3.Connection) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12,5п", OTHER_GUID)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 71-12-8п")], conn)

    assert report.ready == ()
    assert "дубль" not in report.missing[0].reason.lower()


def test_non_plate_load_12_does_not_alias(conn: sqlite3.Connection) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 71-12-12,5п", OTHER_GUID)

    report = check_invoice_guids([OrderLine("pile", "С30.30-12")], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == "С30.30-12"


def test_order_lines_from_draft_payload() -> None:
    from core.guid_gate import order_lines_from_order_data

    lines = order_lines_from_order_data(
        [
            {"product_type": "piles", "mark": "С110.30-9у", "qty": 2},
            {"product_type": "plates", "name": "ПБ 51-12-8", "qty": 4},
        ]
    )
    assert [(item.product_kind, item.mark, item.qty) for item in lines] == [
        ("pile", "С110.30-9у", 2),
        ("plate", "ПБ 51-12-8", 4),
    ]


# --- NG-101 / NG-103: «12 → 12,5п» до LIKE, особые карточки, REASON_VARIANTS ----

GUID_125 = "0de0f4a7-dc8e-11ea-8f69-04d9f5387845"
GUID_PV71 = "ad13b504-96c5-11eb-8f7e-04d9f5387845"
GUID_PV72 = "b3596b8f-96c5-11eb-8f7e-04d9f5387845"


def _seed_51_12_cards(conn: sqlite3.Connection, *, standard: bool = True) -> None:
    _seed_unique_plate(conn, "Плиты ПБ 51-12-12п Пв-7.1", GUID_PV71)
    _seed_unique_plate(conn, "Плиты ПБ 51-12-12п Пв-7.2", GUID_PV72)
    if standard:
        _seed_unique_plate(conn, "Плиты ПБ 51-12-12,5п", GUID_125)


def test_plate_51_12_12p_takes_standard_card_not_special(conn: sqlite3.Connection) -> None:
    _seed_51_12_cards(conn)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 51-12-12п")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == GUID_125


def test_plate_special_cards_only_gives_variants_reason(conn: sqlite3.Connection) -> None:
    from core.guid_gate import HINT_CREATE, REASON_VARIANTS

    _seed_51_12_cards(conn, standard=False)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 51-12-12,5п")], conn)

    assert report.ready == ()
    # набрано 12,5п — на 12п с хвостом не откатываемся, особых для 12,5п нет
    assert report.missing[0].reason != REASON_VARIANTS
    assert report.missing[0].action_hint == HINT_CREATE


def test_plate_like_with_several_cards_is_variants_with_hint(conn: sqlite3.Connection) -> None:
    from core.guid_gate import REASON_VARIANTS

    _seed_51_12_cards(conn, standard=False)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 51-12-12п")], conn)

    assert report.ready == ()
    item = report.missing[0]
    assert item.reason == REASON_VARIANTS
    assert "Пв-7.1" in item.action_hint and "Пв-7.2" in item.action_hint
    assert "заведите карточку в 1С" in item.action_hint
    assert item.candidates == (
        "Плиты ПБ 51-12-12п Пв-7.1",
        "Плиты ПБ 51-12-12п Пв-7.2",
    )


def test_variants_hint_lists_three_names_and_rest_count(conn: sqlite3.Connection) -> None:
    for index in range(5):
        _seed_unique_plate(
            conn, f"Плиты ПБ 66,1-12-12п с выбр {index}", f"{index}0000000-0000-0000-0000-000000000000"
        )

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 66,1-12-12п")], conn)

    hint = report.missing[0].action_hint
    assert hint.count("с выбр") == 3
    assert "и ещё 2" in hint
    assert len(hint) < 260


def test_plate_variants_is_not_a_duplicate_reason(conn: sqlite3.Connection) -> None:
    from core.guid_gate import REASON_DUP

    _seed_51_12_cards(conn, standard=False)

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 51-12-12п")], conn)

    assert report.missing[0].reason != REASON_DUP


def test_plate_dup_choice_is_found_by_card_name_for_variant_spelling(
    conn: sqlite3.Connection,
) -> None:
    _seed_duplicate_plate(conn, "Плиты ПБ 22,8-12-8п")
    set_choice(
        conn,
        "Плиты ПБ 22,8-12-8п",
        chosen_guid=PLATE_GUID_B,
        chosen_name="Плиты ПБ 22,8-12-8п",
    )

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 22,80-12-8п")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == PLATE_GUID_B


def test_plate_dup_variant_spelling_without_choice_is_dup(conn: sqlite3.Connection) -> None:
    from core.guid_gate import REASON_DUP

    _seed_duplicate_plate(conn, "Плиты ПБ 22,8-12-8п")

    report = check_invoice_guids([OrderLine("plate", "Плиты ПБ 22,80-12-8п")], conn)

    assert report.missing[0].reason == REASON_DUP


def test_field_for_reason_variants_goes_to_guid_field() -> None:
    from core.guid_demand import FIELD_GUID, field_for_reason
    from core.guid_gate import REASON_VARIANTS

    assert field_for_reason(REASON_VARIANTS) == FIELD_GUID


# --- GB-002: свёртка GUID мостовой после точного промаха -----------------------

BRIDGE_GUID = "46850a10-a7e5-11eb-8f80-04d9f5387845"


def _seed_bridge_price(
    conn: sqlite3.Connection,
    mark: str,
    *,
    b25: float,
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
    conn.execute(
        "INSERT INTO bridge_pile_prices (mark, concrete_grade, price) VALUES (?, 'B25', ?)",
        (mark, b25),
    )


def test_bridge_cyrillic_mark_takes_latin_guid_and_keeps_line_mark(
    conn: sqlite3.Connection,
) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С8-35Т7")], conn)

    assert report.missing == ()
    assert len(report.ready) == 1
    assert report.ready[0].guid == BRIDGE_GUID
    assert report.ready[0].line.mark == "С8-35Т7"


def test_bridge_exact_latin_mark_ready_without_fold(conn: sqlite3.Connection) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "C8-35T7")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID
    assert report.ready[0].line.mark == "C8-35T7"


def test_bridge_gost_spelling_finds_factory_guid(conn: sqlite3.Connection) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "C 8.35-T7")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID
    assert report.ready[0].line.mark == "C 8.35-T7"


def test_bridge_missing_row_on_kp_mark_does_not_block_fold(
    conn: sqlite3.Connection,
) -> None:
    upsert(conn, "bridge_pile", "С8-35Т7", match_status="missing")
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С8-35Т7")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID
    assert report.ready[0].line.mark == "С8-35Т7"


def test_bridge_empty_guid_on_kp_mark_does_not_block_fold(
    conn: sqlite3.Connection,
) -> None:
    upsert(conn, "bridge_pile", "С8-35Т7", guid_1c="", match_status="auto")
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С8-35Т7")], conn)

    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID


def test_bridge_exact_ambiguous_does_not_fold_to_other_spelling(
    conn: sqlite3.Connection,
) -> None:
    from core.guid_gate import REASON_AMBIGUOUS

    upsert(conn, "bridge_pile", "С8-35Т7", match_status="ambiguous")
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С8-35Т7")], conn)

    assert report.ready == ()
    assert report.missing[0].reason == REASON_AMBIGUOUS
    assert report.missing[0].line.mark == "С8-35Т7"


def test_bridge_two_guids_on_fold_key_are_duplicate_stop(
    conn: sqlite3.Connection,
) -> None:
    from core.guid_gate import REASON_AMBIGUOUS

    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")
    upsert(conn, "bridge_pile", "С8-35Т7", guid_1c=OTHER_GUID, match_status="manual")

    report = check_invoice_guids([OrderLine("bridge_pile", "C8-35T7")], conn)

    # точный GUID на марке КП есть — свёртка не нужна, берём точный
    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID

    report_other = check_invoice_guids([OrderLine("bridge_pile", "C 8.35-T7")], conn)
    assert report_other.ready == ()
    assert report_other.missing[0].reason == REASON_AMBIGUOUS


def test_bridge_t1_does_not_take_t7_guid(conn: sqlite3.Connection) -> None:
    upsert(conn, "bridge_pile", "C8-35T7", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С8-35Т1")], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == "С8-35Т1"


def test_bridge_neighbor_t6_guid_is_not_substituted(conn: sqlite3.Connection) -> None:
    upsert(conn, "bridge_pile", "C9-35T6", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "C9-35T7")], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == "C9-35T7"


def test_bridge_c13_different_prices_do_not_share_guid(conn: sqlite3.Connection) -> None:
    _seed_bridge_price(conn, "C13-40B6", b25=89284)
    _seed_bridge_price(conn, "С13-40B6", b25=107142)
    upsert(conn, "bridge_pile", "C13-40B6", guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", "С13-40B6")], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == "С13-40B6"


@pytest.mark.parametrize(
    ("kp_mark", "catalog_mark"),
    [
        ("С11-35Т3", "C11-35T3"),
        ("С8-35Т7", "C8-35T7"),
        ("С10-35Т7", "C10-35T7"),
        ("С11-35Т7", "C11-35T7"),
        ("С12-35Т5", "C12-35T5"),
    ],
)
def test_bridge_snapshot_spellings_find_latin_guid(
    conn: sqlite3.Connection, kp_mark: str, catalog_mark: str
) -> None:
    upsert(conn, "bridge_pile", catalog_mark, guid_1c=BRIDGE_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("bridge_pile", kp_mark)], conn)

    assert report.missing == ()
    assert report.ready[0].guid == BRIDGE_GUID
    assert report.ready[0].line.mark == kp_mark


def test_plain_pile_does_not_use_bridge_fold_key(conn: sqlite3.Connection) -> None:
    upsert(conn, "pile", "C70.35-9", guid_1c=PLAIN_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine("pile", "С70.35-9")], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == "С70.35-9"


@pytest.mark.parametrize(
    ("kind", "catalog_mark", "kp_mark"),
    [
        ("fbs", "FBS 9.3.6-T", "ФБС 9.3.6-Т"),
        ("stair_step", "LC11", "ЛС11"),
        ("stair_flight", "1LM 30-11-15-4", "1ЛМ 30-11-15-4"),
        ("composite_pile", "C13-40T7", "С13-40T7"),
    ],
)
def test_non_bridge_kinds_keep_exact_guid_lookup(
    conn: sqlite3.Connection, kind: str, catalog_mark: str, kp_mark: str
) -> None:
    upsert(conn, kind, catalog_mark, guid_1c=PLAIN_GUID, match_status="auto")

    report = check_invoice_guids([OrderLine(kind, kp_mark)], conn)

    assert report.ready == ()
    assert report.missing[0].line.mark == kp_mark


def test_bridge_t1_and_nine_t7_stay_missing_without_catalog_guid(
    conn: sqlite3.Connection,
) -> None:
    report = check_invoice_guids(
        [
            OrderLine("bridge_pile", "С8-35Т1"),
            OrderLine("bridge_pile", "C8-35T1"),
            OrderLine("bridge_pile", "С9-35T7"),
            OrderLine("bridge_pile", "с9-35Т7"),
        ],
        conn,
    )

    assert report.ready == ()
    assert [item.line.mark for item in report.missing] == [
        "С8-35Т1",
        "C8-35T1",
        "С9-35T7",
        "с9-35Т7",
    ]

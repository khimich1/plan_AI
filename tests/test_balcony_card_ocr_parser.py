"""Parser of balcony OCR grids: columns by header, flags without silent overwrite."""

from __future__ import annotations

import json
from pathlib import Path

from core.balcony_ocr_parser import (
    build_ocr_draft,
    parse_mass_kg,
    parse_specification,
    parse_steel_schedule,
)
from core.balcony_ocr_yandex import grids_from_payload, table_to_grid

FIXTURES = Path(__file__).resolve().parent / "fixtures" / "balcony_ocr"


def _grid(name: str) -> list[list[str]]:
    payload = json.loads((FIXTURES / name).read_text(encoding="utf-8"))
    return payload["grid"]


def _flag(draft, code: str):
    return next(flag for flag in draft.flags if flag.code == code)


def test_t1_bp11_diameters_land_in_template_rows() -> None:
    draft = build_ocr_draft(
        steel_grid=_grid("mkd11_steel.json"),
        spec_grid=_grid("mkd11_spec.json"),
    )
    item = draft.items[0]
    assert item.qty_by_row[15] == 2.36
    assert item.qty_by_row[26] == 11.80
    assert item.qty_by_row[27] == 93.44
    assert item.qty_by_row[30] == 18.40
    assert item.suggested_qty_by_row[25] == 6.94
    assert 25 not in item.qty_by_row


def test_t2_empty_d8_header_does_not_shift_11_80() -> None:
    steel = parse_steel_schedule(_grid("mkd11_steel.json"))
    assert steel.qty_by_row[26] == 11.80
    assert 25 not in steel.qty_by_row
    assert steel.unmapped_kg[0]["qty"] == 6.94


def test_t3_t4_mass_14_50_flags_1450_and_keeps_concrete() -> None:
    draft = build_ocr_draft(spec_grid=_grid("mkd11_spec.json"))
    item = draft.items[0]
    flag = _flag(draft, "mass_mismatch")
    assert item.concrete_m3 == 0.58
    assert item.mass_kg_ocr == 14.50
    assert flag.suggested_value == 1450
    assert item.concrete_m3 != 14.50


def test_t5_pb1_header_total_suggests_132_7() -> None:
    draft = build_ocr_draft(steel_grid=_grid("yar_pb1_steel.json"))
    flag = _flag(draft, "header_total")
    assert flag.suggested_value == 132.7
    item = draft.items[0]
    assert 132.7 not in item.qty_by_row.values()


def test_t6_pb5_source_conflict_keeps_both_numbers() -> None:
    draft = build_ocr_draft(
        steel_grid=_grid("yar_pb5_1_steel.json"),
        spec_grid=_grid("yar_pb5_1_spec.json"),
    )
    flag = _flag(draft, "source_conflict")
    assert flag.details["steel_kg"] == 26
    assert abs(flag.details["spec_kg"] - 35.56) < 0.001
    assert flag.suggested_value is None


def test_t7_empty_qty_kr1_suggests_8() -> None:
    spec = parse_specification(_grid("mkd11_spec.json"))
    kr1 = next(position for position in spec.positions if position.name == "КР-1")
    assert kr1.qty is None
    draft = build_ocr_draft(spec_grid=_grid("mkd11_spec.json"))
    flag = next(
        flag
        for flag in draft.flags
        if flag.code == "empty_qty" and flag.details.get("name") == "КР-1"
    )
    assert flag.suggested_value == 8


def test_t8_spec_without_steel_collects_kg_and_flags() -> None:
    draft = build_ocr_draft(spec_grid=_grid("pb13_spec.json"))
    _flag(draft, "no_steel_schedule")
    item = draft.items[0]
    assert item.concrete_m3 == 0.31
    assert item.qty_by_row[26] == 4.96
    assert item.qty_by_row[27] == 6.60


def test_t9_steel_sum_mismatch_is_flag_not_exception() -> None:
    grid = _grid("mkd11_steel.json")
    grid[-2][-1] = "200"
    draft = build_ocr_draft(steel_grid=grid)
    _flag(draft, "steel_sum_mismatch")


def test_t18_does_not_assume_d8_between_d6_and_d10() -> None:
    steel = parse_steel_schedule(_grid("mkd11_steel.json"))
    draft = build_ocr_draft(steel_grid=_grid("mkd11_steel.json"))
    assert 25 not in steel.qty_by_row
    empty = _flag(draft, "empty_diameter")
    assert empty.suggested_value is None


def test_empty_diameter_suggestion_requires_spec_and_sum() -> None:
    draft = build_ocr_draft(
        steel_grid=_grid("mkd11_steel.json"),
        spec_grid=_grid("mkd11_spec.json"),
    )
    empty = _flag(draft, "empty_diameter")
    assert empty.suggested_value["diameter_mm"] == 8
    assert empty.suggested_value["qty"] == 6.94


def test_yandex_cells_keep_empty_columns() -> None:
    table = {
        "rowCount": 2,
        "columnCount": 3,
        "cells": [
            {"rowIndex": 0, "columnIndex": 0, "text": "A"},
            {"rowIndex": 0, "columnIndex": 2, "text": "C"},
            {"rowIndex": 1, "columnIndex": 1, "text": "6,94"},
        ],
    }
    grid = table_to_grid(table)
    assert grid[0] == ["A", "", "C"]
    assert grid[1] == ["", "6,94", ""]
    payload = {"result": {"textAnnotation": {"tables": [table]}}}
    assert grids_from_payload(payload)[0][1][1] == "6,94"


def test_spec_parser_reads_concrete_and_mass() -> None:
    spec = parse_specification(_grid("mkd11_spec.json"))
    assert spec.concrete_m3 == 0.58
    assert spec.mass_kg_ocr == 14.50


def test_pb13_c1_empty_qty_is_not_recovered_and_not_36_24() -> None:
    spec = parse_specification(_grid("pb13_c1_empty_qty.json"))
    c1 = next(position for position in spec.positions if position.name == "Сетка C1")
    assert c1.qty is None
    draft = build_ocr_draft(spec_grid=_grid("pb13_c1_empty_qty.json"))
    item = draft.items[0]
    assert abs(item.qty_by_row[26] - 18.12) < 0.001
    assert abs(item.qty_by_row[26] - 36.24) > 1
    flag = next(
        flag
        for flag in draft.flags
        if flag.code == "empty_qty" and flag.details.get("name") == "Сетка C1"
    )
    assert flag.suggested_value == 1
    empty_names = {flag.details.get("name") for flag in draft.flags if flag.code == "empty_qty"}
    assert "Материалы:" not in empty_names
    assert "Сборочные единицы" not in empty_names


def test_mass_14_50_in_mass_column_flags_without_swapping_concrete() -> None:
    grid = [
        ["Поз.", "Наименование", "Кол.", "Масса ед., кг", "Масса", "Масса общ., кг"],
        ["", "Плита балконная БП-1-1", "", "", "14,50", ""],
        ["", "Бетон В30", "0,58", "м3", "", ""],
    ]
    draft = build_ocr_draft(spec_grid=grid)
    item = draft.items[0]
    flag = _flag(draft, "mass_mismatch")
    assert item.concrete_m3 == 0.58
    assert item.mass_kg_ocr == 14.50
    assert flag.suggested_value == 1450
    assert item.concrete_m3 != 14.50


def test_pb5_1_empty_column_does_not_suggest_wrong_d8() -> None:
    spec_grid = [
        ["Наименование", "Кол.", "Масса ед., кг", "Масса общ., кг"],
        ["Плита ПБ5-1", "", "2,90т", ""],
        ["Бетон", "1,15", "м3", ""],
        ["Ø8 А500С", "11", "1,37", "15,07"],
        ["Ø10 А500С", "8", "2,13", "17,04"],
        ["Ø12 А500С", "25", "1,69", "42,25"],
        ["Закладная ЗД1", "6", "4,76", "28,56"],
        ["МН 105-6", "7", "1,0", "7,0"],
    ]
    draft = build_ocr_draft(
        steel_grid=_grid("yar_pb5_1_steel_ocr.json"),
        spec_grid=spec_grid,
    )
    item = draft.items[0]
    empty = _flag(draft, "empty_diameter")
    assert item.qty_by_row[26] == 31.8
    assert 25 not in item.qty_by_row
    assert 17.0 not in item.qty_by_row.values()
    assert empty.suggested_value is None
    assert 25 not in item.suggested_qty_by_row
    conflict = _flag(draft, "source_conflict")
    assert conflict.details["steel_kg"] == 26
    assert abs(conflict.details["spec_kg"] - 35.56) < 0.001


def test_mark_hint_does_not_override_table_mark() -> None:
    draft = build_ocr_draft(
        steel_grid=_grid("mkd11_steel.json"),
        spec_grid=_grid("mkd11_spec.json"),
        mark_hint="ПБ1",
    )
    assert draft.items[0].mark_name == "БП-1-1"
    flag = _flag(draft, "mark_hint_mismatch")
    assert flag.details["table_mark"] == "БП-1-1"
    assert flag.details["mark_hint"] == "ПБ1"


def test_t19_tonne_letter_is_unit_only() -> None:
    assert parse_mass_kg("Плита балконная ПБ1") is None
    assert parse_mass_kg("2,73т") == 2730
    assert parse_mass_kg("m=2,73т") == 2730
    draft = build_ocr_draft(steel_grid=_grid("yar_pb1_steel.json"))
    assert draft.items[0].mass_kg_ocr is None
    spec = parse_specification(
        [
            ["Наименование", "Кол.", "Масса ед., кг", "Примечание"],
            ["ПБ1", "", "", ""],
            ["Бетон B25", "1,09", "м3", "m=2,73т"],
        ]
    )
    assert spec.mass_kg_ocr == 2730
    assert spec.mass_kg_ocr != 1000

"""Карта и заполнение шаблона карточки балкона (T2–T7, T16, T21)."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from core.balcony_card_xlsx import (
    EMBED_ROWS,
    MAX_MARKS,
    SHEET_CALC,
    SHEET_KP,
    TEMPLATE_PATH,
    BalconyCardExport,
    BalconyCardXlsxError,
    BalconyExportEmbed,
    BalconyExportItem,
    fill_balcony_template,
    input_cells_for_map,
    mark_columns,
    safe_xlsx_filename,
)

REQUIRED_SHEETS = (
    "Цены",
    "Вес 1 шт",
    "1 вид бетона",
    "КП 1 вид бетона",
    "2 вида бетона",
    "КП 2 вида бетона",
)


def _load_template():
    assert TEMPLATE_PATH.is_file(), f"нет шаблона {TEMPLATE_PATH}"
    return load_workbook(TEMPLATE_PATH)


def test_template_file_has_required_sheets() -> None:
    workbook = _load_template()
    assert tuple(workbook.sheetnames) == REQUIRED_SHEETS


def test_template_copy_has_no_foreign_kp_header() -> None:
    workbook = _load_template()
    kp = workbook[SHEET_KP]
    assert kp["A9"].value in (None, "")
    assert kp["A12"].value in (None, "")


def test_t16_input_cells_are_not_formulas() -> None:
    workbook = _load_template()
    sheet = workbook[SHEET_CALC]
    for address in input_cells_for_map():
        value = sheet[address].value
        assert not (isinstance(value, str) and value.startswith("=")), address
    for row in EMBED_ROWS:
        assert sheet[f"E{row}"].value in (None, "")
    merged = {str(rng) for rng in sheet.merged_cells.ranges}
    assert "G5:H5" in merged
    assert "I5:J5" in merged


def test_template_keeps_concrete_recipe_table() -> None:
    workbook = _load_template()
    sheet = workbook[SHEET_CALC]
    assert sheet["FM7"].value == 15
    assert sheet["FP18"].value == 300
    nonempty = 0
    fm = column_index_from_string("FM")
    fp = column_index_from_string("FP")
    for row in range(16, 85):
        for col in range(fm, fp + 1):
            if sheet.cell(row, col).value not in (None, ""):
                nonempty += 1
    assert nonempty > 0
    assert sheet["E10"].value == "=FR13"
    assert str(sheet["H124"].value).startswith("=")


def test_template_clears_foreign_marks_and_embeds() -> None:
    workbook = _load_template()
    sheet = workbook[SHEET_CALC]
    g = column_index_from_string("G")
    df = column_index_from_string("DF")
    for col in range(g, df + 1):
        assert sheet.cell(5, col).value in (None, "")
    for row in EMBED_ROWS:
        assert sheet[f"B{row}"].value in (None, "")
        assert sheet[f"E{row}"].value in (None, "")


def _mkd_item() -> BalconyExportItem:
    return BalconyExportItem(
        mark_name="БП-1-1",
        qty=6,
        concrete_m3=0.58,
        qty_by_row={15: 2.36, 25: 6.94, 26: 11.80, 27: 93.44, 30: 18.40},
    )


def _open_filled(card: BalconyCardExport, template_path: Path | None = None):
    payload = fill_balcony_template(card, template_path=template_path)
    return load_workbook(BytesIO(payload))


def test_t2_first_mark_writes_inputs_and_keeps_h124_formula() -> None:
    workbook = _open_filled(
        BalconyCardExport(title="МКД11", items=[_mkd_item()], concrete_class="30Г")
    )
    sheet = workbook[SHEET_CALC]
    assert sheet["G5"].value == "БП-1-1"
    assert sheet["H4"].value == 6
    assert sheet["G10"].value == 0.58
    assert str(sheet["H124"].value).startswith("=")


def test_t3_mkd_control_numbers_land_in_steel_rows() -> None:
    workbook = _open_filled(BalconyCardExport(title="МКД11", items=[_mkd_item()]))
    sheet = workbook[SHEET_CALC]
    assert sheet["G15"].value == 2.36
    assert sheet["G25"].value == 6.94
    assert sheet["G26"].value == 11.80
    assert sheet["G27"].value == 93.44
    assert sheet["G30"].value == 18.40
    assert sheet["G10"].value == 0.58
    assert sheet["H4"].value == 6


def test_t4_price_formulas_stay() -> None:
    workbook = _open_filled(BalconyCardExport(title="МКД11", items=[_mkd_item()]))
    sheet = workbook[SHEET_CALC]
    assert str(sheet["G51"].value).startswith("=")
    assert sheet["E10"].value == "=FR13"
    assert str(sheet["FR13"].value).startswith("=")


def test_t5_concrete_class_and_label() -> None:
    workbook = _open_filled(
        BalconyCardExport(
            title="МКД11",
            concrete_class="30Г",
            concrete_label="Бетон В30 F200 W6",
            items=[_mkd_item()],
        )
    )
    sheet = workbook[SHEET_CALC]
    assert sheet["FM7"].value == "30Г"
    assert sheet["B10"].value == "Бетон В30 F200 W6"

    empty_label = _open_filled(
        BalconyCardExport(title="МКД11", concrete_class="15", items=[_mkd_item()])
    )
    assert empty_label[SHEET_CALC]["B10"].value == "Бетон В "
    assert empty_label[SHEET_CALC]["FM7"].value == 15


def test_t6_second_mark_uses_next_pair() -> None:
    second = BalconyExportItem(mark_name="БП-1-2", qty=2, concrete_m3=0.4)
    workbook = _open_filled(
        BalconyCardExport(title="две марки", items=[_mkd_item(), second])
    )
    sheet = workbook[SHEET_CALC]
    assert sheet["G5"].value == "БП-1-1"
    assert sheet["I5"].value == "БП-1-2"
    assert sheet["J4"].value == 2
    assert sheet["I10"].value == 0.4
    assert sheet["H5"].value in (None, "")


def test_t7_fifty_marks_ok_fifty_one_rejected() -> None:
    items = [
        BalconyExportItem(mark_name=f"М{i}", qty=1, concrete_m3=0.1)
        for i in range(1, MAX_MARKS + 1)
    ]
    workbook = _open_filled(BalconyCardExport(title="50", items=items))
    value_col, qty_col = mark_columns(50)
    assert value_col == "DA"
    assert qty_col == "DB"
    assert workbook[SHEET_CALC]["DA5"].value == "М50"
    with pytest.raises(BalconyCardXlsxError):
        fill_balcony_template(
            BalconyCardExport(
                title="51",
                items=items + [BalconyExportItem(mark_name="М51", qty=1, concrete_m3=0.1)],
            )
        )


def test_customer_name_written_only_when_present() -> None:
    filled = _open_filled(
        BalconyCardExport(title="к", customer_name="ООО Тест", items=[_mkd_item()])
    )
    assert filled[SHEET_KP]["A12"].value == "ООО Тест"
    blank = _open_filled(BalconyCardExport(title="к", items=[_mkd_item()]))
    assert blank[SHEET_KP]["A12"].value in (None, "")
    assert blank[SHEET_KP]["A9"].value in (None, "")


def test_empty_embed_price_does_not_touch_e_cell() -> None:
    workbook = _open_filled(
        BalconyCardExport(
            title="к",
            items=[_mkd_item()],
            embeds=[BalconyExportEmbed(template_row=85, name="МН-1", unit_price=None)],
        )
    )
    sheet = workbook[SHEET_CALC]
    assert sheet["B85"].value == "МН-1"
    assert sheet["E85"].value in (None, "")


def test_t21_formula_in_e85_is_preserved(tmp_path: Path) -> None:
    source = load_workbook(TEMPLATE_PATH)
    source[SHEET_CALC]["E85"] = "=Цены!A1"
    patched = tmp_path / "formula.xlsx"
    source.save(patched)
    workbook = _open_filled(
        BalconyCardExport(
            title="к",
            items=[_mkd_item()],
            embeds=[BalconyExportEmbed(template_row=85, name="МН-1", unit_price=12.5)],
        ),
        template_path=patched,
    )
    assert workbook[SHEET_CALC]["E85"].value == "=Цены!A1"


def test_safe_xlsx_filename_strips_paths() -> None:
    assert safe_xlsx_filename("../секрет") == "секрет.xlsx"
    assert ".." not in safe_xlsx_filename("a/b")
    assert safe_xlsx_filename("МКД11") == "МКД11.xlsx"


def test_module_does_not_import_app() -> None:
    import core.balcony_card_xlsx as module

    source = Path(module.__file__).read_text(encoding="utf-8")
    assert "app." not in source
    assert "import app" not in source

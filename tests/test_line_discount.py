"""Процент строки КП: резолвер, границы записи и ветвь денег файла.

Красные кейсы написаны до функций. Пустая колонка равна проценту шапки.
Плюс — скидка, минус — наценка. Доставка в сумму изделий не входит.
"""

from __future__ import annotations

import sqlite3
from decimal import Decimal

import pytest

from core import kp_db_schema
from core.commercial_pricing import calculate_total_cost
from core.kp_order_data import (
    discount_percent_in_range,
    line_discount_percent,
    line_invoice_discount_amount,
    uses_legacy_invoice_discount,
)
from tests.helpers import kp_db_fixtures as fx

_PLATES = (
    {"name": "ПБ 78-12-8п", "unit_price": 31517, "qty": 2, "discount_percent": 10},
    {"name": "ПБ 71-12-8п", "unit_price": 25851, "qty": 3, "discount_percent": 0},
    {"name": "ПБ 66-12-8п", "unit_price": 23734, "qty": 4, "discount_percent": -5},
)
_PRODUCT_TOTAL = "233966.40"
_LIST_TOTAL = "235523.00"


def _three_plates() -> list[dict]:
    return [dict(item) for item in _PLATES]


def _money(totals: dict) -> str:
    return f"{totals['total_with_vat']:.2f}"


def test_missing_null_and_blank_follow_header() -> None:
    assert line_discount_percent({}, 23) == 23.0
    assert line_discount_percent({"discount_percent": None}, 23) == 23.0
    assert line_discount_percent({"discount_percent": ""}, 7.5) == 7.5
    assert line_discount_percent({"discount_percent": 0}, 23) == 0.0
    assert line_discount_percent({"discount_percent": -5}, 23) == -5.0
    assert line_discount_percent({"discount_percent": 150}, 0) == 150.0
    assert line_discount_percent({"discount_percent": -150}, 0) == -150.0


def test_write_bounds_are_inclusive_minus_100_to_100() -> None:
    assert discount_percent_in_range(-100) is True
    assert discount_percent_in_range(100) is True
    assert discount_percent_in_range(0) is True
    assert discount_percent_in_range(-6.14674575) is True
    assert discount_percent_in_range(-100.01) is False
    assert discount_percent_in_range(100.01) is False


def test_three_plates_product_total_excludes_delivery(tmp_path) -> None:
    db_path = fx.make_iso_db(tmp_path)
    bare = calculate_total_cost(
        _three_plates(),
        0,
        logistics_cost=0,
        db_path=db_path,
        require_all_priced=False,
    )
    assert _money(bare) == _PRODUCT_TOTAL

    delivered = calculate_total_cost(
        _three_plates(),
        0,
        logistics_cost=0,
        db_path=db_path,
        require_all_priced=False,
        delivery_sum_enabled=True,
        delivery_sum_rub=12_000,
    )
    assert delivered["delivery_sum_rub"] == 12_000.0
    assert _money(delivered) == "245966.40"


def test_header_only_keeps_list_total(tmp_path) -> None:
    db_path = fx.make_iso_db(tmp_path)
    order = [
        {"name": item["name"], "unit_price": item["unit_price"], "qty": item["qty"]}
        for item in _PLATES
    ]
    totals = calculate_total_cost(
        order,
        0,
        logistics_cost=0,
        db_path=db_path,
        require_all_priced=False,
    )
    assert _money(totals) == _LIST_TOTAL


def test_equal_non_negative_percents_stay_on_legacy_file_branch() -> None:
    header = 13.0
    resolved = [
        line_discount_percent({"discount_percent": None}, header),
        line_discount_percent({"discount_percent": ""}, header),
    ]
    assert resolved == [header, header]
    assert uses_legacy_invoice_discount(resolved) is True
    assert uses_legacy_invoice_discount([0, 0, 0]) is True
    assert uses_legacy_invoice_discount([10.0, 10]) is True
    assert uses_legacy_invoice_discount([]) is True


def test_mixed_or_negative_percents_use_new_file_branch() -> None:
    assert uses_legacy_invoice_discount([10, 0]) is False
    assert uses_legacy_invoice_discount([-5, -5]) is False
    assert uses_legacy_invoice_discount([10, 10, -0.01]) is False
    assert uses_legacy_invoice_discount([-5]) is False


def test_new_branch_discount_without_delivery_keeps_sign() -> None:
    assert line_invoice_discount_amount(31517, 2, 10) == Decimal("6303.40")
    assert line_invoice_discount_amount(25851, 3, 0) == Decimal("0.00")
    assert line_invoice_discount_amount(23734, 4, -5) == Decimal("-4746.80")
    assert line_invoice_discount_amount(Decimal("33.333"), 1, -10) == Decimal("-3.33")


def test_zero_delivery_share_uses_percent_formula() -> None:
    price = Decimal("100.004")
    assert line_invoice_discount_amount(price, 2, 10, delivery_share=0) == Decimal("20.00")


def test_delivery_share_discount_is_rounded_list_minus_target() -> None:
    price = Decimal("100.004")
    # Округлённый прайс 100.00 × 2 − (quantize(100.004 × 0.9 × 2) + 1.00) = 18.99
    assert line_invoice_discount_amount(price, 2, 10, delivery_share=1) == Decimal("18.99")
    assert line_invoice_discount_amount(23734, 4, -5, delivery_share=Decimal("500.55")) == Decimal(
        "-5247.35"
    )


_LINE_TABLES = (
    "kp_plates",
    "kp_piles",
    "kp_steps",
    "kp_marches",
    "kp_bridge_piles",
    "kp_composite_piles",
    "kp_fbs",
)


def _discount_column(conn: sqlite3.Connection, table: str) -> tuple:
    rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
    column = next((row for row in rows if row[1] == "discount_percent"), None)
    assert column is not None, table
    return column


def test_fresh_schema_discount_percent_is_nullable_real(tmp_path) -> None:
    db_path = fx.make_iso_db(tmp_path)
    with sqlite3.connect(db_path) as conn:
        for table in _LINE_TABLES:
            column = _discount_column(conn, table)
            assert str(column[2]).upper() == "REAL"
            assert column[3] == 0
            assert column[4] is None


def test_repeat_schema_does_not_backfill_line_discount(tmp_path) -> None:
    db_path = fx.make_iso_db(tmp_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "INSERT INTO KP_offers (creation_date, customer_name, discount_percent) "
            "VALUES ('2026-01-01', 'Клиент', 12)"
        )
        kp_id = conn.execute("SELECT kp_id FROM KP_offers").fetchone()[0]
        conn.execute(
            "INSERT INTO kp_plates (kp_id, plate_name, qty, discounted_price) "
            "VALUES (?, 'ПБ', 2, 100)",
            (kp_id,),
        )
        conn.execute(
            """
            INSERT INTO kp_piles (
                kp_id, position_number, mark, concrete_grade, qty,
                unit_price, discounted_price, discount_percent
            ) VALUES (?, 1, 'С100', 'B25', 1, 100, 88, 4)
            """,
            (kp_id,),
        )
        conn.commit()
    kp_db_schema._init_schema_impl(db_path)
    kp_db_schema._init_schema_impl(db_path)
    with sqlite3.connect(db_path) as conn:
        plate = conn.execute("SELECT discount_percent FROM kp_plates").fetchone()[0]
        pile = conn.execute("SELECT discount_percent FROM kp_piles").fetchone()[0]
    assert plate is None
    assert pile == 4


def test_legacy_line_tables_keep_null_discount_after_migration(tmp_path) -> None:
    db_path = str(tmp_path / "legacy.db")
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE kp_plates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                plate_name TEXT NOT NULL,
                qty INTEGER NOT NULL,
                discounted_price REAL
            )
            """
        )
        conn.execute(
            "INSERT INTO kp_plates (kp_id, plate_name, qty, discounted_price) VALUES (1, 'ПБ', 2, 50)"
        )
        for table in _LINE_TABLES[1:]:
            concrete = "" if table == "kp_steps" else "concrete_grade TEXT NOT NULL,"
            conn.execute(
                f"""
                CREATE TABLE {table} (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kp_id INTEGER NOT NULL,
                    position_number INTEGER NOT NULL,
                    mark TEXT NOT NULL,
                    {concrete}
                    qty INTEGER NOT NULL,
                    unit_price REAL NOT NULL,
                    discounted_price REAL NOT NULL,
                    line_id TEXT
                )
                """
            )
            if table == "kp_steps":
                conn.execute(
                    f"""
                    INSERT INTO {table} (
                        kp_id, position_number, mark, qty, unit_price, discounted_price
                    ) VALUES (1, 1, 'ЛС', 1, 10, 10)
                    """
                )
            else:
                conn.execute(
                    f"""
                    INSERT INTO {table} (
                        kp_id, position_number, mark, concrete_grade, qty,
                        unit_price, discounted_price
                    ) VALUES (1, 1, 'М', 'B25', 1, 10, 10)
                    """
                )
        conn.commit()
    kp_db_schema._init_schema_impl(db_path)
    kp_db_schema._init_schema_impl(db_path)
    with sqlite3.connect(db_path) as conn:
        for table in _LINE_TABLES:
            column = _discount_column(conn, table)
            assert str(column[2]).upper() == "REAL"
            assert column[3] == 0
            assert column[4] is None
            assert conn.execute(f"SELECT discount_percent FROM {table}").fetchone()[0] is None


def test_three_plate_discount_amounts_sum_to_list_minus_products() -> None:
    amounts = [
        line_invoice_discount_amount(item["unit_price"], item["qty"], item["discount_percent"])
        for item in _PLATES
    ]
    assert sum(amounts, start=Decimal("0.00")) == Decimal(_LIST_TOTAL) - Decimal(_PRODUCT_TOTAL)


def _plate_order(**overrides: object) -> dict:
    item = {
        "name": "ПБ 78-12-8п",
        "length_m": 7.8,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 31517.0,
        "weight": 1.0,
        "concrete_grade": "М500",
        "length_dm_raw": "78",
    }
    item.update(overrides)
    return item


def test_save_three_plates_keeps_list_price_and_line_percents(tmp_path) -> None:
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    order = [
        _plate_order(name="ПБ 78-12-8п", qty=2, unit_price=31517, discount_percent=10),
        _plate_order(name="ПБ 71-12-8п", qty=3, unit_price=25851, discount_percent=0, length_m=7.1),
        _plate_order(name="ПБ 66-12-8п", qty=4, unit_price=23734, discount_percent=-5, length_m=6.6),
    ]
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        order,
        customer_name="Три плиты",
        discount_percent=3,
        db_path=db_path,
    )
    with sqlite3.connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT plate_name, unit_price, discount_percent, discounted_price
            FROM kp_plates WHERE kp_id = ? ORDER BY position_number
            """,
            (kp_id,),
        ).fetchall()
    assert [row[0] for row in rows] == ["ПБ 78-12-8п", "ПБ 71-12-8п", "ПБ 66-12-8п"]
    assert [row[1] for row in rows] == [31517, 25851, 23734]
    assert [row[2] for row in rows] == pytest.approx([10, 0, -5])
    assert rows[0][3] == pytest.approx(31517 * 0.9)
    assert rows[1][3] == pytest.approx(25851)
    assert rows[2][3] == pytest.approx(23734 * 1.05)


def test_line_without_discount_key_stores_null_and_reads_header(tmp_path) -> None:
    from core.kp.offers_read import get_kp_by_id
    from core.kp_order_data import order_data_from_kp_info
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    order = [
        _plate_order(name="Без ключа", line_id="plain"),
        _plate_order(name="Ноль", line_id="zero", discount_percent=0, unit_price=1000),
    ]
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        order,
        customer_name="Пустая колонка",
        discount_percent=12,
        product_type="plates",
        db_path=db_path,
    )
    with sqlite3.connect(db_path) as conn:
        stored = conn.execute(
            "SELECT plate_name, discount_percent FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
            (kp_id,),
        ).fetchall()
    assert stored[0][1] is None
    assert stored[1][1] == 0

    kp = get_kp_by_id(kp_id, db_path)
    assert kp is not None
    lines = order_data_from_kp_info(kp)
    by_name = {line["name"]: line for line in lines}
    assert by_name["Без ключа"].get("discount_percent") is None
    assert line_discount_percent(by_name["Без ключа"], kp["discount_percent"]) == 12
    assert line_discount_percent(by_name["Ноль"], kp["discount_percent"]) == 0


def test_list_percents_resolve_null_to_header(tmp_path) -> None:
    from core.kp_order_data import resolved_line_discounts_by_kp
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        [
            _plate_order(name="Пустая", line_id="plain"),
            _plate_order(name="Ноль", line_id="zero", discount_percent=0, unit_price=1000),
            _plate_order(name="Минус", line_id="mark", discount_percent=-5, unit_price=1000),
        ],
        customer_name="Список",
        discount_percent=12,
        product_type="plates",
        db_path=db_path,
    )
    percents = resolved_line_discounts_by_kp(db_path, {kp_id: 12})
    assert percents[kp_id] == pytest.approx([12, 0, -5])


def test_restore_list_price_uses_line_percent_not_header() -> None:
    from core.kp_order_data import order_data_from_kp_info

    kp_info = {
        "product_type": "plates",
        "discount_percent": 10,
        "plates": [
            {
                "plate_name": "ПБ 66-12-8п",
                "qty": 4,
                "unit_price": None,
                "discounted_price": 23734 * 1.05,
                "discount_percent": -5,
                "length_m": 6.6,
                "width_m": 1.2,
                "load_class": 800,
            }
        ],
    }
    line = order_data_from_kp_info(kp_info)[0]
    assert line["unit_price"] == pytest.approx(23734)
    assert line["discount_percent"] == -5


def test_update_kp_discount_writes_one_negative_percent_and_target_sum(tmp_path) -> None:
    from core.kp.offers_write import update_kp_discount
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    order = [
        _plate_order(name="ПБ 78-12-8п", qty=2, unit_price=31517),
        _plate_order(name="ПБ 71-12-8п", qty=3, unit_price=25851, length_m=7.1),
        _plate_order(name="ПБ 66-12-8п", qty=4, unit_price=23734, length_m=6.6),
    ]
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        order,
        customer_name="Цель",
        discount_percent=0,
        db_path=db_path,
    )
    assert update_kp_discount(kp_id, -6.14674575, db_path) is True
    with sqlite3.connect(db_path) as conn:
        header, total = conn.execute(
            "SELECT discount_percent, total_amount FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
        line_percents = [
            row[0]
            for row in conn.execute(
                "SELECT discount_percent FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
                (kp_id,),
            )
        ]
        list_prices = [
            row[0]
            for row in conn.execute(
                "SELECT unit_price FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
                (kp_id,),
            )
        ]
    assert header == pytest.approx(-6.14674575)
    assert line_percents == pytest.approx([-6.14674575, -6.14674575, -6.14674575])
    assert list_prices == [31517, 25851, 23734]
    assert f"{total:.2f}" == "250000.00"


def test_discount_outside_range_does_not_change_header_or_lines(tmp_path) -> None:
    from core.kp.offers_write import update_kp_discount
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        [
            _plate_order(name="Явная", discount_percent=10, line_id="a"),
            _plate_order(name="Пустая", line_id="b", unit_price=1000),
        ],
        customer_name="Граница",
        discount_percent=5,
        db_path=db_path,
    )
    assert update_kp_discount(kp_id, -100.01, db_path) is False
    assert update_kp_discount(kp_id, 100.01, db_path) is False
    with sqlite3.connect(db_path) as conn:
        header = conn.execute(
            "SELECT discount_percent FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()[0]
        lines = conn.execute(
            "SELECT discount_percent FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
            (kp_id,),
        ).fetchall()
    assert header == 5
    assert lines[0][0] == 10
    assert lines[1][0] is None


def test_update_order_writes_line_percent_and_leaves_missing_key_null(tmp_path) -> None:
    from core.kp.offers_read import get_kp_by_id
    from core.kp_order_data import order_data_from_kp_info
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        [
            _plate_order(name="Первая", line_id="ln-1", discount_percent=10, unit_price=1000, qty=2),
            _plate_order(name="Вторая", line_id="ln-2", unit_price=500, qty=1),
        ],
        customer_name="Правка",
        discount_percent=4,
        status="в архиве",
        db_path=db_path,
    )
    kp = get_kp_by_id(kp_id, db_path)
    assert kp is not None
    order = order_data_from_kp_info(kp)
    by_id = {line["line_id"]: line for line in order}
    by_id["ln-1"]["discount_percent"] = -5
    by_id["ln-2"].pop("discount_percent", None)
    KpPersistenceService.update_kp_from_order_data(
        kp_id,
        [by_id["ln-1"], by_id["ln-2"]],
        db_path=db_path,
    )
    with sqlite3.connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT line_id, discount_percent, unit_price, discounted_price
            FROM kp_plates WHERE kp_id = ? ORDER BY position_number
            """,
            (kp_id,),
        ).fetchall()
    assert rows[0][0] == "ln-1"
    assert rows[0][1] == pytest.approx(-5)
    assert rows[0][2] == 1000
    assert rows[0][3] == pytest.approx(1000 * 1.05)
    assert rows[1][1] is None
    assert rows[1][3] == pytest.approx(500 * 0.96)


def test_one_line_discount_changes_only_that_line_and_total(tmp_path) -> None:
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from app.services.archive_service import (
        ArchiveNotFoundError,
        ArchiveService,
        ArchiveValidationError,
    )
    from core.kp.offers_write import update_kp_discount, update_kp_line_discount
    from core.kp_persistence_service import KpPersistenceService

    db_path = fx.make_iso_db(tmp_path)
    export_dir = tmp_path / "exchange"
    export_dir.mkdir()
    kp_id = KpPersistenceService.save_kp_to_db(
        "27.11.2026",
        [
            _plate_order(name="А", line_id="a", qty=2, unit_price=1000, discount_percent=0),
            _plate_order(
                name="Б",
                line_id="b",
                qty=1,
                unit_price=500,
                discount_percent=0,
                length_m=5.0,
            ),
            _plate_order(
                name="В",
                line_id="c",
                qty=4,
                unit_price=200,
                discount_percent=5,
                length_m=4.0,
            ),
        ],
        customer_name="Одна строка",
        discount_percent=0,
        status="в архиве",
        db_path=db_path,
    )
    service = ArchiveService(
        repository=KpArchiveRepository(db_path),
        outputs_dir=tmp_path / "out",
        export_dir=export_dir,
    )
    user = {"id": 1, "role": "admin", "username": "tester"}
    details = service.update_line_discount(kp_id, "a", 10, user=user)
    assert [plate.discount_percent for plate in details.plates] == pytest.approx([10, 0, 5])
    assert [plate.line_id for plate in details.plates] == ["a", "b", "c"]
    assert details.plates[0].discounted_price == pytest.approx(900)
    assert details.plates[1].discounted_price == pytest.approx(500)
    assert details.plates[2].discounted_price == pytest.approx(190)
    assert details.finance.discount_percent == 0
    assert f"{details.finance.total_amount:.2f}" == "3060.00"
    assert list(export_dir.glob("delta_*")) == []

    with pytest.raises(ArchiveNotFoundError):
        service.update_line_discount(kp_id, "чужая", 3, user=user)
    with pytest.raises(ArchiveValidationError):
        service.update_line_discount(kp_id, "a", -100.01, user=user)
    assert update_kp_line_discount(kp_id, "нет-такой", 4, db_path) is False
    assert update_kp_line_discount(kp_id, "b", 100.01, db_path) is False
    with sqlite3.connect(db_path) as conn:
        percents = [
            row[0]
            for row in conn.execute(
                "SELECT discount_percent FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
                (kp_id,),
            )
        ]
        header = conn.execute(
            "SELECT discount_percent FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()[0]
    assert percents == pytest.approx([10, 0, 5])
    assert header == 0
    assert list(export_dir.glob("delta_*")) == []

    assert update_kp_discount(kp_id, 7, db_path) is True
    with sqlite3.connect(db_path) as conn:
        applied = [
            row[0]
            for row in conn.execute(
                "SELECT discount_percent FROM kp_plates WHERE kp_id = ? ORDER BY position_number",
                (kp_id,),
            )
        ]
    assert applied == pytest.approx([7, 7, 7])


def _pdf_text(data: bytes) -> str:
    import subprocess
    import tempfile

    with tempfile.NamedTemporaryFile(suffix=".pdf") as handle:
        handle.write(data)
        handle.flush()
        result = subprocess.run(
            ["pdftotext", "-layout", handle.name, "-"],
            check=True,
            capture_output=True,
        )
    return result.stdout.decode("utf-8", errors="replace")


def _compact_money(text: str) -> str:
    return (
        text.replace(" ", "")
        .replace("\xa0", "")
        .replace("\u202f", "")
    )


def _xlsx_table(buf) -> list[dict]:
    from openpyxl import load_workbook

    buf.seek(0)
    sheet = load_workbook(buf)["КП"]
    rows = list(sheet.iter_rows(values_only=True))
    header_index = next(
        index
        for index, row in enumerate(rows)
        if row and "Наименование" in row and "Цена" in row and "Сумма" in row
    )
    headers = list(rows[header_index])
    body: list[dict] = []
    for row in rows[header_index + 1 :]:
        if not row or not isinstance(row[0], (int, float)):
            break
        body.append({headers[index]: row[index] for index in range(len(headers))})
    return body


def _xlsx_line_sum(row: dict) -> float:
    formula = str(row["Сумма"])
    assert formula.startswith("=") and "*" in formula
    return float(row["Цена"]) * float(row["Кол-во"])


def test_pdf_and_xlsx_print_line_sums_and_full_delivery(tmp_path) -> None:
    from core.commercial_offer import generate_commercial_offer_pdf
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    common = dict(
        order_data=_three_plates(),
        offer_number="L1",
        offer_date="27.11.2026",
        customer_name="ООО Строки",
        discount_percent=3,
        logistics_cost=0,
        delivery_sum_enabled=True,
        delivery_sum_rub=12_000,
    )
    pdf = _compact_money(_pdf_text(generate_commercial_offer_pdf(**common).getvalue()))
    assert "56730,60" in pdf
    assert "77553,00" in pdf
    assert "99682,80" in pdf
    assert "12000,00" in pdf
    assert "245966,40" in pdf

    rows = {row["Наименование"]: row for row in _xlsx_table(generate_commercial_offer_xlsx(**common))}
    assert round(_xlsx_line_sum(rows["ПБ 78-12-8п"]), 2) == 56730.60
    assert round(_xlsx_line_sum(rows["ПБ 71-12-8п"]), 2) == 77553.00
    assert round(_xlsx_line_sum(rows["ПБ 66-12-8п"]), 2) == 99682.80
    delivery = rows["Услуга по доставке грузов"]
    assert float(delivery["Цена"]) == pytest.approx(12_000)
    assert round(_xlsx_line_sum(delivery), 2) == 12000.00


def test_empty_discount_column_prints_header_price() -> None:
    from core.commercial_offer import generate_commercial_offer_pdf
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    order = [{"name": "ПБ 78-12-8п", "unit_price": 31517, "qty": 2}]
    common = dict(
        order_data=order,
        offer_number="L2",
        offer_date="27.11.2026",
        customer_name="ООО Шапка",
        discount_percent=10,
        logistics_cost=0,
    )
    pdf = _compact_money(_pdf_text(generate_commercial_offer_pdf(**common).getvalue()))
    assert "28365,30" in pdf
    assert "56730,60" in pdf

    row = _xlsx_table(generate_commercial_offer_xlsx(**common))[0]
    assert float(row["Цена"]) == pytest.approx(31517 * 0.9)
    assert round(_xlsx_line_sum(row), 2) == 56730.60


def test_pickup_874_keeps_list_price_and_weighted_header() -> None:
    from core.invoice_export import build_invoice_document

    document, _digest = build_invoice_document(
        {
            "kp_id": 874,
            "date": "2026-11-27",
            "manager": "Тест",
            "discount_percent": 0,
            "counterparty": {"name": "ООО 874", "code": None, "guid": None, "inn": None, "kpp": None},
            "lines": [
                {"name": "С40.30-8", "qty": 2, "price": 8949.28, "discount_percent": 10, "guid": "a"},
                {"name": "С60.30-8", "qty": 1, "price": 13312.01, "discount_percent": 25, "guid": "b"},
            ],
        },
        action="create",
    )
    goods = document["Товары"]
    assert goods[0]["Цена"] == 8949.28
    assert goods[0]["ПроцентСкидки"] == 10
    assert goods[0]["СуммаСкидки"] == 1789.86
    assert goods[0]["СуммаСНДС"] == 16108.70
    assert goods[1]["Цена"] == 13312.01
    assert goods[1]["ПроцентСкидки"] == 25
    assert goods[1]["СуммаСкидки"] == 3328.00
    assert goods[1]["СуммаСНДС"] == 9984.01
    assert document["ПроцентСкидки"] == 16.40
    assert document["СуммаСкидки"] == 5117.86
    assert document["СуммаДокумента"] == 26092.71
    assert document["СуммаНДС"] == 4705.25
    assert document["Самовывоз"] is True


def test_mixed_delivery_discount_stays_on_each_line(monkeypatch: pytest.MonkeyPatch) -> None:
    from core.invoice_export import build_invoice_document

    def boom(**_kwargs: object) -> None:
        raise AssertionError("delivery_invoice_lines")

    monkeypatch.setattr("core.invoice_export.delivery_invoice_lines", boom)
    document, _digest = build_invoice_document(
        {
            "kp_id": 3,
            "date": "2026-11-27",
            "manager": "Тест",
            "discount_percent": 3,
            "counterparty": {"name": "ООО Смесь", "code": None, "guid": None, "inn": None, "kpp": None},
            "lines": [
                {"name": "ПБ 78-12-8п", "qty": 2, "price": 31517, "discount_percent": 10, "guid": "a"},
                {"name": "ПБ 71-12-8п", "qty": 3, "price": 25851, "discount_percent": 0, "guid": "b"},
                {"name": "ПБ 66-12-8п", "qty": 4, "price": 23734, "discount_percent": -5, "guid": "c"},
            ],
        },
        action="create",
        line_delivery_kopecks=[400_000, 400_000, 400_000],
    )
    goods = document["Товары"]
    assert [row["Цена"] for row in goods] == [31517, 25851, 23734]
    assert [row["СуммаСкидки"] for row in goods] == [2303.40, -4000.00, -8746.80]
    assert [row["СуммаСНДС"] for row in goods] == [60730.60, 81553.00, 103682.80]
    assert [row["СуммаДоставки"] for row in goods] == [4000.0, 4000.0, 4000.0]
    assert document["СуммаДокумента"] == 245966.40
    assert document["СуммаСкидки"] == -10443.40
    assert document["ПроцентСкидки"] == -4.43


def test_equal_negative_delivery_does_not_share_one_percent(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.invoice_export import build_invoice_document

    def boom(**_kwargs: object) -> None:
        raise AssertionError("delivery_invoice_lines")

    monkeypatch.setattr("core.invoice_export.delivery_invoice_lines", boom)
    document, _digest = build_invoice_document(
        {
            "kp_id": 4,
            "date": "2026-11-27",
            "discount_percent": -5,
            "lines": [
                {"name": "А", "qty": 1, "price": 1000, "discount_percent": -5},
                {"name": "Б", "qty": 1, "price": 1000, "discount_percent": -5},
            ],
        },
        action="create",
        line_delivery_kopecks=[10_000, 0],
    )
    assert document["Товары"][0]["ПроцентСкидки"] == -5
    assert document["Товары"][0]["СуммаДоставки"] == 100.0
    assert document["Самовывоз"] is False


def test_snapshot_hash_follows_resolved_line_percent() -> None:
    from core.invoice_export import card_offer_from_kp, invoice_snapshot_hash

    inherited = {
        "kp_id": 9,
        "discount_percent": 10,
        "total_amount": 180,
        "logistics_cost": 0,
        "plates": [
            {"plate_name": "А", "qty": 1, "unit_price": 100, "discount_percent": None},
            {"plate_name": "Б", "qty": 1, "unit_price": 100, "discount_percent": 0},
        ],
    }
    explicit = {
        **inherited,
        "plates": [
            {"plate_name": "А", "qty": 1, "unit_price": 100, "discount_percent": 10},
            {"plate_name": "Б", "qty": 1, "unit_price": 100, "discount_percent": 0},
        ],
    }
    changed = {
        **inherited,
        "plates": [
            {"plate_name": "А", "qty": 1, "unit_price": 100, "discount_percent": None},
            {"plate_name": "Б", "qty": 1, "unit_price": 100, "discount_percent": 4},
        ],
    }
    assert invoice_snapshot_hash(card_offer_from_kp(inherited)) == invoice_snapshot_hash(
        card_offer_from_kp(explicit)
    )
    assert invoice_snapshot_hash(card_offer_from_kp(inherited)) != invoice_snapshot_hash(
        card_offer_from_kp(changed)
    )
    offer = card_offer_from_kp(changed)
    assert [line["discount_percent"] for line in offer["lines"]] == [10, 4]


def test_embed_unit_prices_use_each_line_percent() -> None:
    from core.embed_delivery_in_unit_price import embed_delivery_in_unit_prices

    result = embed_delivery_in_unit_prices(
        qty_by_index=[1, 1],
        product_type_by_index=["plates", "plates"],
        unit_price_by_index=[100.0, 100.0],
        discount_percent=0,
        discount_percent_by_index=[10, -5],
        plate_delivery_total=10.0,
        pile_delivery_total=0.0,
    )
    assert result.lines[0].discounted_unit == 90.0
    assert result.lines[1].discounted_unit == 105.0
    assert result.lines[0].line_sum == 95.0
    assert result.lines[1].line_sum == 110.0


def test_embed_xlsx_mixed_percents_do_not_share_one_discount(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    def boom(**_kwargs: object) -> None:
        raise AssertionError("delivery_invoice_lines")

    monkeypatch.setattr("core.delivery_invoice_parity.delivery_invoice_lines", boom)
    order = [
        {
            "name": "ПБ 10",
            "qty": 1,
            "unit_price": 100.0,
            "length_m": 1.0,
            "width_m": 1.0,
            "product_type": "plates",
            "discount_percent": 10,
        },
        {
            "name": "ПБ -10",
            "qty": 1,
            "unit_price": 100.0,
            "length_m": 1.0,
            "width_m": 1.0,
            "product_type": "plates",
            "discount_percent": -10,
        },
    ]
    rows = {
        row["Наименование"]: row
        for row in _xlsx_table(
            generate_commercial_offer_xlsx(
                order,
                "E1",
                "27.11.2026",
                discount_percent=0,
                logistics_cost=0,
                delivery_sum_enabled=True,
                delivery_sum_rub=30,
                embed_delivery_in_unit_price=True,
            )
        )
    }
    assert "Услуга по доставке грузов" not in rows
    assert round(float(rows["ПБ 10"]["Сумма"]), 2) == 105.00
    assert round(float(rows["ПБ -10"]["Сумма"]), 2) == 125.00

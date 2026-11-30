"""Сумма доставки вместо цены рейса: итог, строка документа, доли копеек."""

from __future__ import annotations

import inspect
import sqlite3

import pytest

from core.commercial_pricing import (
    VAT_PER_LINE_FROM_KP_ID,
    calculate_total_cost,
    kp_delivery_export_lines,
    vat_included_from_line_sums,
)
from core.embed_delivery_in_unit_price import allocate_line_delivery_kopecks
from core.pile_catalog import PileCatalogEntry, upsert_pile_catalog
from decimal import Decimal

from tests.helpers import kp_db_fixtures as fx

MANUAL_SUM = 500_000.0
PLATE_PRICE = 20_000.0
PILE_PRICE = 10_000.0
PLATE_TRIP = 5_000.0
PILE_TRIP = 4_000.0


def _seed_catalog(tmp_path) -> str:
    db_path = fx.make_iso_db(tmp_path)
    upsert_pile_catalog(
        db_path,
        [PileCatalogEntry("С100.35", 10.0, 350, 1.24, 3100.0, 6)],
    )
    return db_path


def _order() -> list[dict]:
    return [
        {
            "name": "ПБ 59-12-8п",
            "mark": "ПБ 59-12-8п",
            "product_type": "plates",
            "qty": 1,
            "unit_price": PLATE_PRICE,
            "length_m": 6.0,
            "width_m": 1.2,
            "load_class": 800,
        },
        {
            "name": "С100.35",
            "mark": "С100.35",
            "product_type": "piles",
            "qty": 1,
            "unit_price": PILE_PRICE,
        },
    ]


def _totals(db_path: str, **overrides):
    kwargs = dict(
        discount_percent=0.0,
        logistics_cost=PLATE_TRIP,
        db_path=db_path,
        require_all_priced=False,
        pile_logistics_cost=PILE_TRIP,
        pile_catalog_db_path=db_path,
    )
    kwargs.update(overrides)
    return calculate_total_cost(_order(), **kwargs)


def _products_after_discount(discount_percent: float) -> float:
    factor = 1.0 - float(discount_percent) / 100.0
    return PLATE_PRICE * factor + PILE_PRICE * factor


def test_signature_defaults_keep_trip_mode() -> None:
    params = inspect.signature(calculate_total_cost).parameters
    assert params["delivery_sum_enabled"].default is False
    assert params["delivery_sum_rub"].default == 0


def test_call_without_new_args_still_prices_trips(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    totals = calculate_total_cost(
        _order(),
        discount_percent=0,
        logistics_cost=PLATE_TRIP,
        db_path=db_path,
        require_all_priced=False,
        pile_logistics_cost=PILE_TRIP,
        pile_catalog_db_path=db_path,
    )
    assert totals["plate_delivery_total"] == PLATE_TRIP
    assert totals["pile_delivery_total"] == PILE_TRIP
    assert totals["total_with_vat"] == PLATE_PRICE + PILE_PRICE + PLATE_TRIP + PILE_TRIP


def test_flag_off_ignores_saved_sum_and_keeps_zero_new_keys(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    baseline = _totals(db_path)
    flagged_off = _totals(
        db_path,
        delivery_sum_enabled=False,
        delivery_sum_rub=MANUAL_SUM,
    )
    assert flagged_off["plate_delivery_total"] == baseline["plate_delivery_total"] == PLATE_TRIP
    assert flagged_off["pile_delivery_total"] == baseline["pile_delivery_total"] == PILE_TRIP
    assert flagged_off["fbs_lm_delivery_total"] == baseline["fbs_lm_delivery_total"] == 0.0
    assert flagged_off["long_pile_delivery_total"] == baseline["long_pile_delivery_total"] == 0.0
    assert flagged_off["total_with_vat"] == baseline["total_with_vat"]
    assert flagged_off["delivery_sum_enabled"] is False
    assert flagged_off["delivery_sum_rub"] == 0.0
    assert baseline["delivery_sum_enabled"] is False
    assert baseline["delivery_sum_rub"] == 0.0


def test_flag_on_replaces_four_boilers_with_manual_sum(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    totals = _totals(db_path, delivery_sum_enabled=True, delivery_sum_rub=MANUAL_SUM)
    assert totals["plate_delivery_total"] == 0.0
    assert totals["pile_delivery_total"] == 0.0
    assert totals["fbs_lm_delivery_total"] == 0.0
    assert totals["long_pile_delivery_total"] == 0.0
    assert totals["delivery_sum_enabled"] is True
    assert totals["delivery_sum_rub"] == MANUAL_SUM
    assert totals["total_with_vat"] == PLATE_PRICE + PILE_PRICE + MANUAL_SUM


def test_discount_23_percent_leaves_manual_sum_intact(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    totals = _totals(
        db_path,
        discount_percent=23,
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    products = _products_after_discount(23)
    assert totals["total_with_vat"] == round(products + MANUAL_SUM, 2)
    assert totals["total_with_vat"] - MANUAL_SUM == round(products, 2)
    assert totals["total_with_vat"] != round((PLATE_PRICE + PILE_PRICE + MANUAL_SUM) * 0.77, 2)


def test_explicit_zero_has_no_delivery_and_no_export_lines(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    totals = _totals(db_path, delivery_sum_enabled=True, delivery_sum_rub=0)
    assert totals["total_with_vat"] == PLATE_PRICE + PILE_PRICE
    assert totals["delivery_sum_rub"] == 0.0
    lines = kp_delivery_export_lines(totals, plate_trip_cost=PLATE_TRIP, pile_trip_cost=PILE_TRIP)
    assert lines == []


def test_negative_sum_is_clamped_to_zero(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    totals = _totals(db_path, delivery_sum_enabled=True, delivery_sum_rub=-1500)
    assert totals["delivery_sum_rub"] == 0.0
    assert totals["total_with_vat"] == PLATE_PRICE + PILE_PRICE
    lines = kp_delivery_export_lines(totals, plate_trip_cost=PLATE_TRIP, pile_trip_cost=PILE_TRIP)
    assert lines == []


def test_mixed_order_flag_on_exports_one_blank_unit_line(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    off = _totals(db_path)
    off_lines = kp_delivery_export_lines(off, plate_trip_cost=PLATE_TRIP, pile_trip_cost=PILE_TRIP)
    off_labels = [line["label"] for line in off_lines]
    assert "Доставка плит" in off_labels
    assert "Доставка свай" in off_labels

    totals = _totals(db_path, delivery_sum_enabled=True, delivery_sum_rub=MANUAL_SUM)
    lines = kp_delivery_export_lines(totals, plate_trip_cost=PLATE_TRIP, pile_trip_cost=PILE_TRIP)
    assert len(lines) == 1
    line = lines[0]
    assert line["label"] == "Услуга по доставке грузов"
    assert line["trips"] == 1
    assert line["unit"] == ""
    assert line["unit_price"] == MANUAL_SUM
    assert line["amount"] == MANUAL_SUM
    assert "Доставка плит" not in line["label"]
    assert "Доставка свай" not in line["label"]


def test_export_ignores_trip_rows_when_totals_carry_the_flag() -> None:
    totals = {
        "delivery_sum_enabled": True,
        "delivery_sum_rub": MANUAL_SUM,
        "plate_delivery_total": 5_000.0,
        "pile_delivery_total": 4_000.0,
        "fbs_lm_delivery_total": 1_000.0,
        "pile_delivery_ready": True,
        "fbs_lm_delivery_ready": True,
        "plate_trips": 2,
        "pile_trips": 3,
        "fbs_lm_trips": 1,
        "long_pile_lengths": [
            {"length_key": 150, "trips": 2, "trip_cost": 5000, "amount": 10_000, "ready": True}
        ],
        "long_pile_delivery_enabled": True,
    }
    lines = kp_delivery_export_lines(totals, plate_trip_cost=PLATE_TRIP, pile_trip_cost=PILE_TRIP)
    assert lines == [
        {
            "label": "Услуга по доставке грузов",
            "trips": 1,
            "unit_price": MANUAL_SUM,
            "amount": MANUAL_SUM,
            "unit": "",
        }
    ]


def test_new_kp_vat_includes_manual_line_old_kp_does_not(tmp_path) -> None:
    db_path = _seed_catalog(tmp_path)
    common = dict(delivery_sum_enabled=True, delivery_sum_rub=MANUAL_SUM)
    old = _totals(db_path, kp_id=26, **common)
    new = _totals(db_path, kp_id=VAT_PER_LINE_FROM_KP_ID, **common)
    preview = _totals(db_path, kp_id=None, **common)
    products = _products_after_discount(0)
    expected_new = float(
        vat_included_from_line_sums(
            [Decimal(str(PLATE_PRICE)), Decimal(str(PILE_PRICE)), Decimal(str(MANUAL_SUM))]
        )
    )
    assert old["vat_amount"] == round(products * 0.22, 2)
    assert old["total_with_vat"] == products + MANUAL_SUM
    assert new["vat_amount"] == expected_new
    assert new["total_with_vat"] == products + MANUAL_SUM
    assert preview["vat_amount"] == new["vat_amount"]
    assert new["vat_amount"] != old["vat_amount"]


def test_order_delivery_splits_1001_kopecks_across_qty_2_and_1() -> None:
    kopecks = allocate_line_delivery_kopecks(
        qty_by_index=[2, 1],
        product_type_by_index=["plates", "piles"],
        plate_delivery_total=0.0,
        pile_delivery_total=0.0,
        order_delivery_total=10.01,
    )
    assert kopecks == [668, 333]
    assert sum(kopecks) == 1001


def test_zero_order_delivery_keeps_boiler_shares() -> None:
    common = dict(
        qty_by_index=[2, 1],
        product_type_by_index=["plates", "plates"],
        plate_delivery_total=100.01,
    )
    assert allocate_line_delivery_kopecks(**common) == [6668, 3333]
    assert allocate_line_delivery_kopecks(**common, order_delivery_total=0) == [6668, 3333]


def test_order_delivery_on_zero_boilers_sums_to_the_entered_amount() -> None:
    kopecks = allocate_line_delivery_kopecks(
        qty_by_index=[1, 0, 3, 2],
        product_type_by_index=["plates", "piles", "fbs", "composite_piles"],
        plate_delivery_total=0.0,
        pile_delivery_total=0.0,
        fbs_delivery_total=0.0,
        order_delivery_total=MANUAL_SUM,
    )
    assert kopecks[1] == 0
    assert kopecks[3] > 0
    assert sum(kopecks) == round(MANUAL_SUM * 100)


def test_schema_adds_delivery_sum_columns_and_second_ensure_is_safe(tmp_path) -> None:
    import os
    import sqlite3

    from core import kp_db_schema

    db_path = str(tmp_path / "legacy.db")
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE KP_offers (
                kp_id INTEGER PRIMARY KEY AUTOINCREMENT,
                creation_date TEXT NOT NULL,
                customer_name TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE kp_meta (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL UNIQUE,
                status TEXT,
                long_pile_delivery_json TEXT
            )
            """
        )
        conn.execute(
            "INSERT INTO KP_offers (creation_date, customer_name) VALUES ('2026-01-01', 'old')"
        )
        conn.execute("INSERT INTO kp_meta (kp_id, status) VALUES (1, 'в работе')")
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    kp_db_schema._schema_ready.discard(os.path.abspath(db_path))
    kp_db_schema.ensure_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        meta_cols = {row[1] for row in conn.execute("PRAGMA table_info(kp_meta)")}
        offer_cols = {row[1] for row in conn.execute("PRAGMA table_info(KP_offers)")}
        flag, rub = conn.execute(
            "SELECT delivery_sum_enabled, delivery_sum_rub FROM kp_meta WHERE kp_id = 1"
        ).fetchone()
    assert "delivery_sum_enabled" in meta_cols
    assert "delivery_sum_rub" in meta_cols
    assert "delivery_sum_enabled" not in offer_cols
    assert "delivery_sum_rub" not in offer_cols
    assert flag == 0
    assert rub == 0


def test_read_kp_without_delivery_sum_columns_returns_zeros(tmp_path) -> None:
    import sqlite3

    from core.kp.offers_read import get_kp_by_id

    db_path = fx.make_iso_db(tmp_path)
    fx.seed_kp_offer(db_path, 1)
    with sqlite3.connect(db_path) as conn:
        conn.execute("ALTER TABLE kp_meta DROP COLUMN delivery_sum_enabled")
        conn.execute("ALTER TABLE kp_meta DROP COLUMN delivery_sum_rub")
        conn.commit()

    raw = get_kp_by_id(1, db_path)
    assert raw is not None
    assert int(raw["delivery_sum_enabled"]) == 0
    assert float(raw["delivery_sum_rub"]) == 0.0


def _saved_order() -> list[dict]:
    rows = _order()
    rows[0]["line_id"] = "plate-1"
    rows[1]["line_id"] = "pile-1"
    return rows


def _offer_money(db_path: str, kp_id: int) -> sqlite3.Row:
    with sqlite3.connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute(
            """
            SELECT o.total_amount, o.logistics_cost, o.pile_logistics_cost,
                   m.delivery_sum_enabled, m.delivery_sum_rub
            FROM KP_offers o
            JOIN kp_meta m ON m.kp_id = o.kp_id
            WHERE o.kp_id = ?
            """,
            (kp_id,),
        ).fetchone()


def test_save_flag_on_keeps_trip_tariffs_and_adds_sum_to_total(tmp_path) -> None:
    from app.repositories.kp_repository import KpRepository

    db_path = _seed_catalog(tmp_path)
    order = _saved_order()
    kp_id = KpRepository(db_path).save_offer(
        customer_name="Сумма",
        manager_name="Менеджер",
        discount_percent=23,
        logistics_cost=PLATE_TRIP,
        pile_logistics_cost=PILE_TRIP,
        order_data=order,
        product_type="mixed",
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    row = _offer_money(db_path, kp_id)
    products = round(_products_after_discount(23), 2)
    assert int(row["delivery_sum_enabled"]) == 1
    assert float(row["delivery_sum_rub"]) == MANUAL_SUM
    assert float(row["logistics_cost"]) == PLATE_TRIP
    assert float(row["pile_logistics_cost"]) == PILE_TRIP
    assert float(row["total_amount"]) == pytest.approx(products + MANUAL_SUM)
    from core.kp.offers_read import get_kp_by_id

    raw = get_kp_by_id(kp_id, db_path)
    assert int(raw["delivery_sum_enabled"]) == 1
    assert float(raw["delivery_sum_rub"]) == MANUAL_SUM


def test_turning_flag_off_keeps_sum_and_returns_trip_total(tmp_path) -> None:
    from app.repositories.kp_repository import KpRepository

    db_path = _seed_catalog(tmp_path)
    order = _saved_order()
    repo = KpRepository(db_path)
    kp_id = repo.save_offer(
        customer_name="Сумма",
        manager_name="Менеджер",
        discount_percent=0,
        logistics_cost=PLATE_TRIP,
        pile_logistics_cost=PILE_TRIP,
        order_data=order,
        product_type="mixed",
        status="в архиве",
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    repo.update_offer_from_order_data(
        kp_id,
        order,
        delivery_sum_enabled=False,
        delivery_sum_rub=0,
    )
    row = _offer_money(db_path, kp_id)
    trips = calculate_total_cost(
        order,
        discount_percent=0,
        logistics_cost=PLATE_TRIP,
        db_path=db_path,
        require_all_priced=False,
        pile_logistics_cost=PILE_TRIP,
        pile_catalog_db_path=db_path,
        kp_id=kp_id,
    )
    assert int(row["delivery_sum_enabled"]) == 0
    assert float(row["delivery_sum_rub"]) == MANUAL_SUM
    assert float(row["logistics_cost"]) == PLATE_TRIP
    assert float(row["pile_logistics_cost"]) == PILE_TRIP
    assert float(row["total_amount"]) == pytest.approx(trips["total_with_vat"])
    assert float(row["total_amount"]) != pytest.approx(PLATE_PRICE + PILE_PRICE + MANUAL_SUM)


def test_new_empty_draft_leaves_delivery_sum_off() -> None:
    from app.services.product_draft_config import get_spec
    from app.services.product_draft_handler import ProductDraftHandler
    from core.commercial_pricing import coerce_delivery_sum_enabled

    captured: dict = {}

    class _Store:
        def save_preview(self, **kwargs):
            captured["metadata"] = kwargs["metadata"]
            return "draft-1"

    class _Workflow:
        draft_store = _Store()
        order_identity = None

        def get_draft_details(self, draft_id: str) -> dict:
            return {"draft_id": draft_id, "metadata": captured["metadata"]}

    details = ProductDraftHandler(_Workflow())._create_empty(get_spec("piles"), 1)
    metadata = details["metadata"]
    assert metadata.get("delivery_sum_enabled") is not True
    assert coerce_delivery_sum_enabled(metadata.get("delivery_sum_enabled")) is False


def test_compute_totals_from_metadata_reads_delivery_sum() -> None:
    from app.services.commercial_calculation_service import CommercialCalculationService

    service = CommercialCalculationService()
    order = [
        {
            "name": "ПБ",
            "product_type": "plates",
            "qty": 1,
            "unit_price": PLATE_PRICE,
            "length_m": 6.0,
            "width_m": 1.2,
        }
    ]
    enabled = service.compute_totals_from_metadata(
        order,
        {
            "discount_percent": 0,
            "logistics_cost": PLATE_TRIP,
            "delivery_sum_enabled": True,
            "delivery_sum_rub": MANUAL_SUM,
        },
    )
    disabled = service.compute_totals_from_metadata(
        order,
        {
            "discount_percent": 0,
            "logistics_cost": PLATE_TRIP,
            "delivery_sum_enabled": False,
            "delivery_sum_rub": MANUAL_SUM,
        },
    )
    assert enabled["total_with_vat"] == pytest.approx(PLATE_PRICE + MANUAL_SUM)
    assert enabled["plate_delivery_total"] == 0
    assert disabled["plate_delivery_total"] == PLATE_TRIP
    assert disabled["total_with_vat"] == pytest.approx(PLATE_PRICE + PLATE_TRIP)


def test_archive_patch_toggles_sum_without_erasing_it(tmp_path) -> None:
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from app.repositories.kp_repository import KpRepository
    from app.services.archive_service import ArchiveService

    db_path = _seed_catalog(tmp_path)
    order = _saved_order()
    kp_id = KpRepository(db_path).save_offer(
        customer_name="Карточка",
        manager_name="Менеджер",
        logistics_cost=PLATE_TRIP,
        pile_logistics_cost=PILE_TRIP,
        order_data=order,
        product_type="mixed",
        status="в архиве",
    )
    service = ArchiveService(repository=KpArchiveRepository(db_path), outputs_dir=tmp_path)
    user = {"id": 1, "role": "admin"}
    enabled = service.update_logistics_cost(
        kp_id,
        PLATE_TRIP,
        user=user,
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    assert enabled.delivery_sum_enabled is True
    assert enabled.delivery_sum_rub == pytest.approx(MANUAL_SUM)
    assert enabled.finance.total_amount == pytest.approx(PLATE_PRICE + PILE_PRICE + MANUAL_SUM)
    assert enabled.logistics_cost == pytest.approx(PLATE_TRIP)
    assert enabled.pile_logistics_cost == pytest.approx(PILE_TRIP)

    disabled = service.update_logistics_cost(
        kp_id,
        PLATE_TRIP,
        user=user,
        delivery_sum_enabled=False,
        delivery_sum_rub=0,
    )
    row = _offer_money(db_path, kp_id)
    assert disabled.delivery_sum_enabled is False
    assert float(row["delivery_sum_rub"]) == MANUAL_SUM
    assert disabled.finance.total_amount == pytest.approx(
        calculate_total_cost(
            order,
            logistics_cost=PLATE_TRIP,
            db_path=db_path,
            require_all_priced=False,
            pile_logistics_cost=PILE_TRIP,
            pile_catalog_db_path=db_path,
            kp_id=kp_id,
        )["total_with_vat"]
    )
    assert disabled.finance.total_amount != pytest.approx(enabled.finance.total_amount)


def test_guid_replace_window_matches_saved_total_when_sum_enabled(tmp_path) -> None:
    from app.services.guid_replace_service import _delivery_fields
    from core.guid_replace import ReplaceTarget, build_replacement, preview_replacement
    from core.kp.offers_read import get_kp_by_id
    from core.kp_persistence_service import KpPersistenceService
    from tests.test_guid_replace import _pb, _plate, _seed_plate_price

    pb = _pb(tmp_path)
    _seed_plate_price(pb, 51, 12, 4000.0)
    db_path = _seed_catalog(tmp_path)
    order = [_plate(qty=1, unit_price=PLATE_PRICE, discounted_price=PLATE_PRICE)]
    kp_id = KpPersistenceService.save_kp_to_db(
        "24.11.2026",
        order,
        customer_name="Окно",
        product_type="plates",
        status="в архиве",
        logistics_cost=PLATE_TRIP,
        db_path=db_path,
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    stored = get_kp_by_id(kp_id, db_path)
    fields = _delivery_fields(stored)
    view = preview_replacement(
        order,
        source_mark="Плиты ПБ 51-12-12п",
        target=ReplaceTarget("Плиты ПБ 51-12-12,5п", "guid-sum"),
        discount_percent=0,
        kind="plate",
        actor="economist",
        pb_db_path=pb,
        totals_db_path=db_path,
        kp_id=kp_id,
        logistics_cost=PLATE_TRIP,
        delivery_sum_enabled=fields.delivery_sum_enabled,
        delivery_sum_rub=fields.delivery_sum_rub,
    )
    assert abs(view.was.total - float(stored["total_amount"])) < 0.01
    replaced = build_replacement(
        order[0],
        ReplaceTarget("Плиты ПБ 51-12-12,5п", "guid-sum"),
        0,
        "plate",
        actor="economist",
        pb_db_path=pb,
    )
    KpPersistenceService.update_kp_from_order_data(kp_id, [replaced], db_path=db_path)
    after = get_kp_by_id(kp_id, db_path)
    assert abs(view.will.total - float(after["total_amount"])) < 0.01
    assert int(after["delivery_sum_enabled"]) == 1
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM


def _plate_only(qty: int = 1, unit_price: float = PLATE_PRICE) -> dict:
    return {
        "name": "Плиты ПБ 60-12-8",
        "product_type": "plates",
        "qty": qty,
        "unit_price": unit_price,
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
    }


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


def _xlsx_frame(buf):
    import pandas as pd

    return pd.read_excel(buf, sheet_name="КП", header=None)


def test_documents_with_sum_have_one_blank_unit_line() -> None:
    from core.commercial_offer import generate_commercial_offer_pdf
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    order = [_plate_only()]
    common = dict(
        order_data=order,
        offer_number="D1",
        offer_date="24.11.2026",
        customer_name="ООО Тест",
        logistics_cost=PLATE_TRIP,
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    pdf = _pdf_text(generate_commercial_offer_pdf(**common).getvalue())
    assert pdf.count("Услуга по доставке грузов") == 1
    assert "рейс" not in pdf
    compact = pdf.replace(" ", "").replace("\xa0", "")
    assert "500000" in compact

    xlsx = generate_commercial_offer_xlsx(**common)
    frame = _xlsx_frame(xlsx)
    header_row = next(
        index
        for index, row in frame.iterrows()
        if list(row).count("Ед.") == 1 and "Наименование" in list(row)
    )
    table = frame.iloc[header_row + 1 :].copy()
    table.columns = list(frame.iloc[header_row])
    delivery = table[table["Наименование"] == "Услуга по доставке грузов"]
    assert len(delivery) == 1
    assert float(delivery.iloc[0]["Кол-во"]) == 1
    assert float(delivery.iloc[0]["Цена"]) == pytest.approx(MANUAL_SUM)
    from openpyxl import load_workbook

    xlsx.seek(0)
    sheet = load_workbook(xlsx)["КП"]
    formula = next(
        row[-1]
        for row in sheet.iter_rows(values_only=True)
        if any(value == "Услуга по доставке грузов" for value in row)
    )
    assert isinstance(formula, str) and formula.startswith("=") and "*" in formula
    unit = delivery.iloc[0]["Ед."]
    assert unit is None or (isinstance(unit, float) and unit != unit) or str(unit).strip() == ""
    assert float(delivery.iloc[0]["Вес(кг)"]) == 0


def test_documents_omit_delivery_line_when_sum_is_zero() -> None:
    from core.commercial_offer import generate_commercial_offer_pdf
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    common = dict(
        order_data=[_plate_only()],
        offer_number="D0",
        offer_date="24.11.2026",
        logistics_cost=PLATE_TRIP,
        delivery_sum_enabled=True,
        delivery_sum_rub=0,
    )
    pdf = _pdf_text(generate_commercial_offer_pdf(**common).getvalue())
    frame = _xlsx_frame(generate_commercial_offer_xlsx(**common))
    text = " ".join(str(value) for value in frame.values.ravel())
    assert "Услуга по доставке грузов" not in pdf
    assert "Услуга по доставке грузов" not in text


def test_documents_without_flag_still_write_trip_unit() -> None:
    from core.commercial_offer import generate_commercial_offer_pdf
    from core.commercial_offer_xlsx import generate_commercial_offer_xlsx

    common = dict(
        order_data=[_plate_only()],
        offer_number="D2",
        offer_date="24.11.2026",
        logistics_cost=PLATE_TRIP,
    )
    pdf = _pdf_text(generate_commercial_offer_pdf(**common).getvalue())
    frame = _xlsx_frame(generate_commercial_offer_xlsx(**common))
    assert "рейс" in pdf
    assert "рейс" in " ".join(str(value) for value in frame.values.ravel())


def test_embedded_xlsx_folds_sum_into_lines_without_delivery_row() -> None:
    import pandas as pd

    from core.commercial_offer_xlsx import calculate_total_cost, generate_commercial_offer_xlsx

    order = [_plate_only(qty=2, unit_price=20_000), _plate_only(qty=1, unit_price=10_000)]
    previous = calculate_total_cost(
        order,
        logistics_cost=PLATE_TRIP,
        delivery_sum_enabled=True,
        delivery_sum_rub=10.01,
    )
    frame = _xlsx_frame(
        generate_commercial_offer_xlsx(
            order_data=order,
            offer_number="E1",
            offer_date="24.11.2026",
            logistics_cost=PLATE_TRIP,
            embed_delivery_in_unit_price=True,
            delivery_sum_enabled=True,
            delivery_sum_rub=10.01,
        )
    )
    header_row = next(
        index
        for index, row in frame.iterrows()
        if "Наименование" in list(row) and "Сумма" in list(row)
    )
    table = frame.iloc[header_row + 1 :].copy()
    table.columns = list(frame.iloc[header_row])
    product_rows = table[pd.to_numeric(table["№"], errors="coerce").notna()]
    names = [str(value) for value in product_rows["Наименование"].tolist()]
    assert "Услуга по доставке грузов" not in names
    assert "Доставка плит" not in names
    amounts = [float(value) for value in product_rows["Сумма"].tolist()]
    assert sum(amounts) == pytest.approx(previous["total_with_vat"])
    products = 20_000 * 2 + 10_000
    assert sum(amounts) - products == pytest.approx(10.01)


def test_invoice_with_sum_skips_unready_boiler_and_composite_piles(
    tmp_path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import json

    from tests.test_archive_invoice_export import (
        _WAREHOUSE,
        _patch_gates,
        _seed_kp,
        _service,
    )

    db_path = _seed_kp(tmp_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            UPDATE kp_meta
            SET product_type = 'mixed',
                delivery_sum_enabled = 1,
                delivery_sum_rub = 500000
            WHERE kp_id = 22
            """
        )
        conn.execute(
            """
            INSERT INTO kp_piles (
                kp_id, position_number, mark, concrete_grade, qty, unit_price, discounted_price
            ) VALUES (22, 1, 'С99.99-9', 'B25', 2, 100, 87)
            """
        )
        conn.execute(
            """
            INSERT INTO kp_composite_piles (
                kp_id, position_number, mark, concrete_grade, qty, unit_price, discounted_price
            ) VALUES (22, 1, 'СС10.30', 'B25', 3, 100, 87)
            """
        )
        conn.commit()
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    payload = json.loads(next(export_dir.glob("new_22_*.json")).read_text(encoding="utf-8"))
    goods = payload["Товары"]
    names = [str(row["Номенклатура"]) for row in goods]
    assert "СС10.30" not in names
    assert len(goods) == 2
    assert sum(float(row["СуммаДоставки"]) for row in goods) == pytest.approx(MANUAL_SUM)
    from core.invoice_export import card_offer_from_kp

    raw = service.repository.get_by_id(22)
    shares = service._invoice_delivery_kopecks(raw, card_offer_from_kp(raw))
    assert sum(shares) == 50_000_000


def test_invoice_without_sum_still_blocks_unready_boiler(
    tmp_path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError
    from tests.test_archive_invoice_export import (
        _WAREHOUSE,
        _patch_gates,
        _seed_kp,
        _service,
    )

    db_path = _seed_kp(tmp_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute("UPDATE kp_meta SET product_type = 'piles' WHERE kp_id = 22")
        conn.execute(
            """
            INSERT INTO kp_piles (
                kp_id, position_number, mark, concrete_grade, qty, unit_price, discounted_price
            ) VALUES (22, 1, 'С99.99-9', 'B25', 2, 100, 87)
            """
        )
        conn.commit()
    _patch_gates(monkeypatch)
    service = _service(db_path, tmp_path / "exchange")

    with pytest.raises(ArchiveValidationError, match="С99.99-9"):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)


def test_order_delivery_does_not_add_boilers_on_top() -> None:
    kopecks = allocate_line_delivery_kopecks(
        qty_by_index=[2, 1],
        product_type_by_index=["composite_piles", "steps"],
        plate_delivery_total=50.0,
        pile_delivery_total=70.0,
        fbs_delivery_total=30.0,
        order_delivery_total=10.01,
    )
    assert kopecks == [668, 333]
    assert sum(kopecks) == 1001


def _save_sum_offer(
    tmp_path,
    order: list[dict],
    *,
    product_type: str,
    discount_percent: float = 0.0,
) -> tuple[str, int]:
    from app.repositories.kp_repository import KpRepository

    db_path = _seed_catalog(tmp_path)
    kp_id = KpRepository(db_path).save_offer(
        customer_name="Скидка",
        manager_name="Менеджер",
        discount_percent=discount_percent,
        order_data=order,
        product_type=product_type,
        status="в архиве",
        delivery_sum_enabled=True,
        delivery_sum_rub=MANUAL_SUM,
    )
    return db_path, kp_id


def _stored_price(db_path: str, table: str, kp_id: int) -> tuple[float | None, float]:
    allowed = {
        "kp_plates",
        "kp_piles",
        "kp_steps",
        "kp_marches",
        "kp_bridge_piles",
        "kp_composite_piles",
        "kp_fbs",
    }
    if table not in allowed:
        raise AssertionError(table)
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            f"SELECT unit_price, discounted_price FROM {table} WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    assert row is not None
    unit = None if row[0] is None else float(row[0])
    return unit, float(row[1])


def _plate_line(unit_price: float = PLATE_PRICE) -> dict:
    return {
        "name": "ПБ 59-12-8п",
        "mark": "ПБ 59-12-8п",
        "product_type": "plates",
        "qty": 1,
        "unit_price": unit_price,
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
    }


def _pile_line(unit_price: float = PILE_PRICE) -> dict:
    return {
        "name": "С100.35",
        "mark": "С100.35",
        "product_type": "piles",
        "qty": 1,
        "unit_price": unit_price,
    }


def test_update_kp_discount_keeps_piles_under_manual_delivery_sum(tmp_path) -> None:
    """Плиты 20 000 и сваи 10 000 при сумме 500 000: после 10 % итог 527 000."""
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(
        tmp_path,
        [_plate_line(), _pile_line()],
        product_type="mixed",
    )
    before = _offer_money(db_path, kp_id)
    assert float(before["total_amount"]) == pytest.approx(PLATE_PRICE + PILE_PRICE + MANUAL_SUM)

    assert update_kp_discount(kp_id, 10, db_path) is True

    after = _offer_money(db_path, kp_id)
    assert float(after["total_amount"]) == pytest.approx(18_000 + 9_000 + MANUAL_SUM)
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM
    assert int(after["delivery_sum_enabled"]) == 1
    assert float(after["logistics_cost"]) == 0
    plate_unit, plate_discounted = _stored_price(db_path, "kp_plates", kp_id)
    pile_unit, pile_discounted = _stored_price(db_path, "kp_piles", kp_id)
    assert plate_unit == pytest.approx(PLATE_PRICE)
    assert plate_discounted == pytest.approx(18_000)
    assert pile_unit == pytest.approx(PILE_PRICE)
    assert pile_discounted == pytest.approx(9_000)


def test_update_kp_discount_applies_to_piles_only_order(tmp_path) -> None:
    """Заказ только из свай не отвергается: итог = сваи после скидки + введённая сумма."""
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(tmp_path, [_pile_line()], product_type="piles")
    before = _offer_money(db_path, kp_id)
    assert float(before["total_amount"]) == pytest.approx(PILE_PRICE + MANUAL_SUM)

    assert update_kp_discount(kp_id, 10, db_path) is True

    after = _offer_money(db_path, kp_id)
    assert float(after["total_amount"]) == pytest.approx(9_000 + MANUAL_SUM)
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM
    assert int(after["delivery_sum_enabled"]) == 1
    unit, discounted = _stored_price(db_path, "kp_piles", kp_id)
    assert unit == pytest.approx(PILE_PRICE)
    assert discounted == pytest.approx(9_000)


def test_update_kp_discount_writes_price_for_every_line_table(tmp_path) -> None:
    """Скидка попадает в сваи, ФБС, ступени, марши, мостовые и составные."""
    from core.kp.offers_write import update_kp_discount

    lines = [
        _plate_line(1_000),
        _pile_line(2_000),
        {
            "name": "ЛС11",
            "mark": "ЛС11",
            "product_type": "steps",
            "qty": 1,
            "unit_price": 3_000,
        },
        {
            "name": "1ЛМ 27-11-14-4",
            "mark": "1ЛМ 27-11-14-4",
            "product_type": "marches",
            "qty": 1,
            "unit_price": 4_000,
        },
        {
            "name": "C8-35",
            "mark": "C8-35",
            "product_type": "bridge_piles",
            "qty": 1,
            "unit_price": 5_000,
        },
        {
            "name": "СС10.30",
            "mark": "СС10.30",
            "product_type": "composite_piles",
            "qty": 1,
            "unit_price": 6_000,
        },
        {
            "name": "ФБС 9.3.6-Т",
            "mark": "ФБС 9.3.6-Т",
            "product_type": "fbs",
            "qty": 1,
            "unit_price": 7_000,
        },
    ]
    db_path, kp_id = _save_sum_offer(tmp_path, lines, product_type="mixed")
    products = 28_000
    assert float(_offer_money(db_path, kp_id)["total_amount"]) == pytest.approx(
        products + MANUAL_SUM
    )

    assert update_kp_discount(kp_id, 10, db_path) is True

    assert float(_offer_money(db_path, kp_id)["total_amount"]) == pytest.approx(
        products * 0.9 + MANUAL_SUM
    )
    expected = {
        "kp_plates": 1_000,
        "kp_piles": 2_000,
        "kp_steps": 3_000,
        "kp_marches": 4_000,
        "kp_bridge_piles": 5_000,
        "kp_composite_piles": 6_000,
        "kp_fbs": 7_000,
    }
    for table, unit_price in expected.items():
        stored_unit, discounted = _stored_price(db_path, table, kp_id)
        assert stored_unit == pytest.approx(unit_price)
        assert discounted == pytest.approx(unit_price * 0.9)


def test_update_kp_discount_restores_missing_pile_unit_price(tmp_path) -> None:
    """Нулевой unit_price сваи восстанавливается из discounted_price и старой скидки."""
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(
        tmp_path,
        [_pile_line()],
        product_type="piles",
        discount_percent=10,
    )
    with sqlite3.connect(db_path) as conn:
        conn.execute("UPDATE kp_piles SET unit_price = 0 WHERE kp_id = ?", (kp_id,))
        conn.commit()

    assert update_kp_discount(kp_id, 0, db_path) is True

    unit, discounted = _stored_price(db_path, "kp_piles", kp_id)
    assert unit == pytest.approx(PILE_PRICE)
    assert discounted == pytest.approx(PILE_PRICE)
    after = _offer_money(db_path, kp_id)
    assert float(after["total_amount"]) == pytest.approx(PILE_PRICE + MANUAL_SUM)
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM


def test_update_kp_discount_plate_only_keeps_manual_sum(tmp_path) -> None:
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(tmp_path, [_plate_line()], product_type="plates")
    assert float(_offer_money(db_path, kp_id)["total_amount"]) == pytest.approx(
        PLATE_PRICE + MANUAL_SUM
    )

    assert update_kp_discount(kp_id, 10, db_path) is True

    after = _offer_money(db_path, kp_id)
    assert float(after["total_amount"]) == pytest.approx(18_000 + MANUAL_SUM)
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM
    unit, discounted = _stored_price(db_path, "kp_plates", kp_id)
    assert unit == pytest.approx(PLATE_PRICE)
    assert discounted == pytest.approx(18_000)


def test_update_kp_discount_rejects_empty_order(tmp_path) -> None:
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(tmp_path, [], product_type="plates")
    assert update_kp_discount(kp_id, 10, db_path) is False
    row = _offer_money(db_path, kp_id)
    assert float(row["total_amount"]) == pytest.approx(MANUAL_SUM)
    assert float(row["delivery_sum_rub"]) == MANUAL_SUM


def test_update_kp_discount_rejects_percent_outside_minus_100_100(tmp_path) -> None:
    from core.kp.offers_write import update_kp_discount

    db_path, kp_id = _save_sum_offer(tmp_path, [_plate_line()], product_type="plates")
    before = float(_offer_money(db_path, kp_id)["total_amount"])

    assert update_kp_discount(kp_id, -100.01, db_path) is False
    assert update_kp_discount(kp_id, 100.01, db_path) is False

    after = _offer_money(db_path, kp_id)
    assert float(after["total_amount"]) == pytest.approx(before)
    assert float(after["delivery_sum_rub"]) == MANUAL_SUM
    _, discounted = _stored_price(db_path, "kp_plates", kp_id)
    assert discounted == pytest.approx(PLATE_PRICE)

    assert update_kp_discount(kp_id, -1, db_path) is True
    marked_up = _offer_money(db_path, kp_id)
    assert float(marked_up["total_amount"]) == pytest.approx(PLATE_PRICE * 1.01 + MANUAL_SUM)
    assert float(marked_up["delivery_sum_rub"]) == MANUAL_SUM

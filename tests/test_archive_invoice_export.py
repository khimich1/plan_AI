"""Сборщик «КоммерческоеПредложение» и выгрузка new_/delta_ в папку обмена."""

from __future__ import annotations

import json
import sqlite3
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pytest

from core.guid_gate import (
    GateReport,
    InvoiceGuidBlockError,
    MissingItem,
    OrderLine,
    ReadyItem,
)
from core.supply_contract import attach_contract_number


def _offer(**overrides: object) -> dict:
    base: dict = {
        "kp_id": 22,
        "date": "2026-09-11",
        "manager": "Пургина Ольга Владимировна",
        "discount_percent": 13.0,
        "discount_amount": 111.11,
        "vat_amount": 1.23,
        "total_amount": 999.99,
        "delivery": 18600.0,
        "counterparty": {
            "name": "АКТИВСТРОЙ ООО",
            "code": "00-00000884",
            "guid": None,
            "inn": "7604368921",
            "kpp": "760401001",
        },
        "lines": [
            {
                "name": "Плиты ПБ 45,4-12-8п",
                "qty": 11,
                "price": 15421.0,
                "discount_percent": 13.0,
                "discount_amount": 50.5,
                "sum": 40.0,
                "vat_amount": 7.77,
                "sum_with_vat": 47.77,
                "guid": "791546a2-0a50-11ec-8f8f-04d9f5387845",
            }
        ],
    }
    base.update(overrides)
    return base


_WAREHOUSE = "Склад Готовой Продукции"
_UID_ORDER = "9cfb5882-bd7e-11f1-9e1d-d8bbc1d1be1f"
_UID_KP = "9cfb5881-bd7e-11f1-9e1d-d8bbc1d1be1f"
_CREATE_KEYS = [
    "Документ",
    "НомерВПриложении",
    "Дата",
    "Организация",
    "Клиент",
    "Контрагент",
    "КонтактноеЛицо",
    "Валюта",
    "ХозяйственнаяОперация",
    "Налогообложение",
    "ЦенаВключаетНДС",
    "Статус",
    "Комментарий",
    "Менеджер",
    "Автор",
    "Самовывоз",
    "ПроцентСкидки",
    "СуммаСкидки",
    "СуммаНДС",
    "СуммаДокумента",
    "Товары",
]
_LINE_KEYS = [
    "Номенклатура",
    "GUID",
    "Характеристика",
    "Количество",
    "ЕдиницаИзмерения",
    "ВидЦены",
    "Цена",
    "ПроцентСкидки",
    "СуммаСкидки",
    "Сумма",
    "СтавкаНДС",
    "СуммаНДС",
    "СуммаСНДС",
    "СуммаДоставки",
]


def _active_contract() -> dict:
    return {
        "counterparty_id": 7,
        "status": "нет",
        "number": "0001/09/26",
    }


def test_invoice_document_name_and_contract_stamp() -> None:
    from core.invoice_export import build_invoice_document

    document, _digest = build_invoice_document(_offer(), action="create")
    stamped = attach_contract_number(document, 7, _active_contract())

    assert document["Документ"] == "КоммерческоеПредложение"
    assert list(document) == _CREATE_KEYS
    assert document["Статус"] == "в архиве"
    assert "event" not in document
    assert "action" not in document
    assert "НомерЗаказа" not in document
    assert "УИД_ЗК" not in document
    assert "Номер_ЗК" not in document
    assert "УИД_КП" not in document
    keys = list(stamped)
    assert keys.index("НомерДоговора") == keys.index("Контрагент") + 1
    assert stamped["НомерДоговора"] == "0001/09/26"
    assert stamped["Документ"] == "КоммерческоеПредложение"
    assert "НомерДоговора" not in document


def test_invoice_create_omits_ids_and_update_requires_them() -> None:
    from core.invoice_export import InvoiceBuildError, build_invoice_document

    created, _digest = build_invoice_document(
        _offer(),
        action="create",
        order_number="469",
        uid_order=_UID_ORDER,
        uid_kp=_UID_KP,
    )
    assert "УИД_ЗК" not in created
    assert "Номер_ЗК" not in created
    assert "УИД_КП" not in created
    assert "НомерЗаказа" not in created
    assert "event" not in created
    assert "action" not in created

    with pytest.raises(InvoiceBuildError):
        build_invoice_document(_offer(), action="update", order_number=None, uid_order=_UID_ORDER, uid_kp=_UID_KP)
    with pytest.raises(InvoiceBuildError):
        build_invoice_document(_offer(), action="update", order_number="  ", uid_order=_UID_ORDER, uid_kp=_UID_KP)
    with pytest.raises(InvoiceBuildError):
        build_invoice_document(_offer(), action="update", order_number="469", uid_order=None, uid_kp=_UID_KP)
    with pytest.raises(InvoiceBuildError):
        build_invoice_document(_offer(), action="update", order_number="469", uid_order=_UID_ORDER, uid_kp=" ")

    updated, _updated_digest = build_invoice_document(
        _offer(),
        action="update",
        order_number="469",
        uid_order=_UID_ORDER,
        uid_kp=_UID_KP,
    )
    assert list(updated)[:3] == ["УИД_ЗК", "Номер_ЗК", "УИД_КП"]
    assert updated["УИД_ЗК"] == _UID_ORDER
    assert updated["Номер_ЗК"] == "469"
    assert updated["УИД_КП"] == _UID_KP
    assert list(updated)[3:] == _CREATE_KEYS
    assert "event" not in updated
    assert "action" not in updated
    assert "НомерЗаказа" not in updated


def _payable(price: str, discount_percent: str, qty: int, delivery_rub: str = "0") -> Decimal:
    product = Decimal(price) * (Decimal(1) - Decimal(discount_percent) / Decimal(100)) * qty
    return (product + Decimal(delivery_rub)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _included_vat(payable: Decimal) -> Decimal:
    rate = Decimal(22) / Decimal(122)
    return (payable * rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _discount_rub(price: str, discount_percent: str, qty: int) -> Decimal:
    amount = Decimal(price) * Decimal(qty) * Decimal(discount_percent) / Decimal(100)
    return amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def test_invoice_header_totals_follow_lines_not_card_vat() -> None:
    from core.invoice_export import build_invoice_document

    document, _digest = build_invoice_document(_offer(date="29.09.2026"), action="create")
    payable = _payable("15421", "13", 11)
    vat = _included_vat(payable)
    discount = _discount_rub("15421", "13", 11)

    assert document["Дата"] == "2026-09-29"
    assert document["Статус"] == "в архиве"
    assert document["ПроцентСкидки"] == 13.0
    assert document["СуммаСкидки"] == float(discount)
    assert document["Самовывоз"] is True
    assert document["СуммаДокумента"] == float(payable)
    assert document["СуммаНДС"] == float(vat)
    assert document["СуммаНДС"] != 1.23
    assert document["СуммаДокумента"] != 999.99
    line = document["Товары"][0]
    assert list(line) == _LINE_KEYS
    assert line["Количество"] == 11
    assert line["Цена"] == 15421.0
    assert line["ПроцентСкидки"] == 13.0
    assert line["Характеристика"] is None
    assert line["ЕдиницаИзмерения"] == "шт"
    assert line["ВидЦены"] == "Продажная"
    assert line["СтавкаНДС"] == "22%"
    assert line["СуммаДоставки"] == 0.0
    assert line["СуммаСкидки"] == float(discount)
    assert line["СуммаСНДС"] == float(payable)
    assert line["СуммаНДС"] == float(vat)
    assert line["Сумма"] == float(payable - vat)
    assert "Склад" not in line
    assert line["Номенклатура"] == "Плиты ПБ 45,4-12-8п"
    iso, _iso_digest = build_invoice_document(_offer(date="2026-09-11"), action="create")
    assert iso["Дата"] == "2026-09-11"
    assert document["НомерВПриложении"] == 22
    assert document["Контрагент"]["ИНН"] == "7604368921"
    assert document["Контрагент"]["Код"] == "00-00000884"
    assert document["Менеджер"] == "Пургина Ольга Владимировна"


def test_invoice_pickup_keeps_pre_discount_price() -> None:
    from core.invoice_export import build_invoice_document

    document, _digest = build_invoice_document(
        _offer(
            discount_percent=10.0,
            lines=[
                {
                    "name": "Плиты ПБ 65-12-8п",
                    "qty": 2,
                    "price": 23643.0,
                    "discount_percent": 10.0,
                    "guid": "plate-guid",
                }
            ],
        ),
        action="create",
        warehouse="Склад Готовой Продукции",
        line_delivery_kopecks=[0],
    )

    line = document["Товары"][0]
    assert document["Самовывоз"] is True
    assert document["Склад"] == "Склад Готовой Продукции"
    assert line["Цена"] == 23643.0
    assert line["ПроцентСкидки"] == 10.0
    assert line["СуммаДоставки"] == 0.0
    assert "Склад" not in line
    assert document["СуммаДокумента"] == float(_payable("23643", "10", 2))


def test_invoice_delivery_share_is_not_discounted() -> None:
    from core.invoice_export import build_invoice_document

    line = {
        "name": "Плиты ПБ 65-12-8п",
        "qty": 2,
        "price": 23643.0,
        "discount_percent": 10.0,
        "guid": "plate-guid",
    }
    offer = _offer(discount_percent=10.0, vat_amount=1.23, total_amount=1.0, lines=[line])
    document, digest = build_invoice_document(
        offer,
        action="create",
        warehouse="Склад Готовой Продукции",
        line_delivery_kopecks=[150000],
    )
    _other, other_digest = build_invoice_document(
        offer,
        action="create",
        warehouse="БСУ склад",
        line_delivery_kopecks=[150000],
    )
    undiscounted, _unused = build_invoice_document(
        _offer(
            discount_percent=0.0,
            lines=[{**line, "discount_percent": 0.0}],
        ),
        action="create",
        line_delivery_kopecks=[150000],
    )

    goods = document["Товары"]
    assert len(goods) == 1
    assert "доставк" not in goods[0]["Номенклатура"].lower()
    assert goods[0]["Цена"] == 23643.0
    assert goods[0]["ПроцентСкидки"] == 6.83
    assert document["ПроцентСкидки"] == 6.83
    assert goods[0]["СуммаСкидки"] == 3228.60
    assert goods[0]["СуммаДоставки"] == 1500.0
    zero = undiscounted["Товары"][0]
    assert zero["СуммаДоставки"] == 1500.0
    assert zero["ПроцентСкидки"] == -3.17
    assert zero["СуммаСкидки"] == -1500.0
    assert undiscounted["ПроцентСкидки"] == -3.17
    assert undiscounted["СуммаСкидки"] == -1500.0
    assert document["Самовывоз"] is False
    assert document["Склад"] == "Склад Готовой Продукции"
    payable = _payable("23643", "10", 2, "1500")
    vat = _included_vat(payable)
    assert payable == Decimal("44057.40")
    assert goods[0]["СуммаСНДС"] == float(payable)
    assert goods[0]["СуммаНДС"] == float(vat)
    assert goods[0]["Сумма"] == float(payable - vat)
    assert document["СуммаДокумента"] == float(payable)
    assert document["СуммаНДС"] == float(vat)
    assert document["СуммаНДС"] != 1.23
    assert digest == other_digest


def test_invoice_markup_5_matches_loaded_exchange_file() -> None:
    """Эталон 2: цена, процент, суммы, НДС и доставка как в заказе 481."""
    from core.invoice_export import build_invoice_document

    fixture = json.loads(
        (Path(__file__).resolve().parents[1] / "data/exchange_export/new_211_markup_5.json").read_text(
            encoding="utf-8"
        )
    )
    goods_fixture = fixture["Товары"]
    document, _digest = build_invoice_document(
        _offer(
            kp_id=211,
            date="2026-11-09",
            manager="Александр",
            discount_percent=5.0,
            counterparty=fixture["Контрагент"] | {"name": fixture["Клиент"]},
            lines=[
                {
                    "name": goods_fixture[0]["Номенклатура"],
                    "qty": 200,
                    "price": "8949.283209360001",
                    "discount_percent": 5.0,
                    "guid": goods_fixture[0]["GUID"],
                },
                {
                    "name": goods_fixture[1]["Номенклатура"],
                    "qty": 30,
                    "price": "13312.012003200003",
                    "discount_percent": 5.0,
                    "guid": goods_fixture[1]["GUID"],
                },
            ],
        ),
        action="create",
        warehouse="Склад Готовой Продукции",
        line_delivery_kopecks=[14_608_710, 2_191_290],
    )

    assert document["ПроцентСкидки"] == fixture["ПроцентСкидки"]
    assert document["СуммаСкидки"] == fixture["СуммаСкидки"]
    assert document["СуммаНДС"] == fixture["СуммаНДС"]
    assert document["СуммаДокумента"] == fixture["СуммаДокумента"]
    assert document["Самовывоз"] is False
    for built, expected in zip(document["Товары"], goods_fixture):
        for key in ("Цена", "ПроцентСкидки", "СуммаСкидки", "Сумма", "СуммаНДС", "СуммаСНДС", "СуммаДоставки"):
            assert built[key] == expected[key]


def test_invoice_snapshot_hash_changes_when_qty_changes() -> None:
    from core.invoice_export import build_invoice_document

    _same, first = build_invoice_document(_offer(), action="create")
    _again, second = build_invoice_document(_offer(), action="create")
    changed = _offer()
    changed["lines"] = [{**changed["lines"][0], "qty": 12}]
    _other, third = build_invoice_document(changed, action="create")

    assert first == second
    assert first != third
    assert len(first) == 64


def _seed_kp(
    tmp_path: Path,
    *,
    status: str = "в архиве",
    with_counterparty: bool = True,
    qty: int = 2,
    order_number: str | None = None,
    uid_order: str | None = None,
    uid_kp: str | None = None,
    paid_at: str | None = None,
    snapshot: str | None = None,
) -> str:
    from core.kp_db_schema import init_schema

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        counterparty_id = None
        if with_counterparty:
            conn.execute(
                """
                INSERT INTO counterparties (
                    code_1c, guid_1c, name, name_normalized, inn, kpp,
                    is_client, is_active, source
                ) VALUES (
                    '00-00000884', 'cp-guid', 'РОМАШКА ООО', 'ромашка ооо',
                    '7604368921', '760401001', 1, 1, 'import'
                )
                """
            )
            counterparty_id = int(conn.execute("SELECT last_insert_rowid()").fetchone()[0])
        conn.execute(
            """
            INSERT INTO KP_offers (
                kp_id, creation_date, customer_name, manager_name,
                discount_percent, subtotal, vat_amount, total_amount,
                logistics_cost, counterparty_id, customer_inn, customer_kpp,
                order_number_1c, uid_order_1c, uid_kp_1c, invoice_snapshot_hash
            ) VALUES (
                22, '11.09.2026', 'РОМАШКА ООО', 'Иван Иванов',
                13, 10, 1.23, 999.99,
                18600, ?, '7604368921', '760401001', ?, ?, ?, ?
            )
            """,
            (counterparty_id, order_number, uid_order, uid_kp, snapshot),
        )
        conn.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty, unit_price, discounted_price
            ) VALUES (22, 1, 'Плиты ПБ 45,4-12-8п', ?, 15421, 100)
            """,
            (qty,),
        )
        conn.execute(
            "INSERT INTO kp_meta (kp_id, status, owner_user_id, paid_at) VALUES (22, ?, 1, ?)",
            (status, paid_at),
        )
        conn.commit()
    return db_path


def _service(db_path: str, export_dir: Path):
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from app.services.archive_service import ArchiveService

    return ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=export_dir.parent / "out",
        export_dir=export_dir,
    )


def _allow_guid(lines, _conn):
    return GateReport(
        ready=tuple(ReadyItem(line=line, guid="guid-line") for line in lines),
        missing=(),
    )


def _block_guid(_lines, _conn):
    raise InvoiceGuidBlockError(
        GateReport(
            ready=(),
            missing=(
                MissingItem(
                    line=OrderLine("plate", "Плиты ПБ 45,4-12-8п", 2),
                    reason="нет GUID 1С",
                    action_hint="заведите карточку в 1С и загрузите отчёт",
                ),
            ),
        )
    )


def _active_contract_row(self, counterparty_id):  # noqa: ANN001
    return {
        "counterparty_id": int(counterparty_id),
        "status": "нет",
        "number": "0001/09/26",
    }


def _no_contract(self, _counterparty_id):  # noqa: ANN001
    return None


def _status(db_path: str) -> str:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute("SELECT status FROM kp_meta WHERE kp_id = 22").fetchone()
    return str(row[0])


def _warehouse(db_path: str) -> str | None:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT invoice_warehouse FROM KP_offers WHERE kp_id = 22"
        ).fetchone()
    if row is None or row[0] is None:
        return None
    text = str(row[0]).strip()
    return text or None


def _snapshot(db_path: str) -> str | None:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT invoice_snapshot_hash FROM KP_offers WHERE kp_id = 22"
        ).fetchone()
    return row[0]


def _card_counterparty(db_path: str, kp_id: int = 22) -> int | None:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT counterparty_id FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    if row is None or row[0] is None:
        return None
    return int(row[0])


def _sent_counterparty(db_path: str, kp_id: int = 22) -> int | None:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT invoice_sent_counterparty_id FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    if row is None or row[0] is None:
        return None
    return int(row[0])


def test_invoice_export_without_counterparty_keeps_archive_and_writes_no_file(
    tmp_path: Path,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path, with_counterparty=False)
    export_dir = tmp_path / "exchange"
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="контрагент"):
        service.export_invoice(22, user={"id": 1, "role": "admin"})

    assert _status(db_path) == "в архиве"
    assert not export_dir.exists() or list(export_dir.glob("*.json")) == []


def test_invoice_export_without_contract_keeps_archive(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _no_contract,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="договор"):
        service.export_invoice(22, user={"id": 1, "role": "admin"})

    assert _status(db_path) == "в архиве"
    assert list(export_dir.glob("*.json")) == []


def test_invoice_export_without_guid_keeps_archive(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _block_guid)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="нет GUID 1С"):
        service.export_invoice(22, user={"id": 1, "role": "admin"})

    assert _status(db_path) == "в архиве"
    assert list(export_dir.glob("*.json")) == []


def test_invoice_export_writes_file_then_moves_status(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)
    service = _service(db_path, export_dir)

    details = service.export_invoice(
        22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE
    )

    files = list(export_dir.glob("new_22_*.json"))
    assert len(files) == 1
    assert list(export_dir.glob("invoice_create_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Документ"] == "КоммерческоеПредложение"
    assert payload["Дата"] == "2026-09-11"
    assert payload["Статус"] == "в архиве"
    assert "event" not in payload
    assert "action" not in payload
    assert "НомерЗаказа" not in payload
    assert "УИД_ЗК" not in payload
    assert "Номер_ЗК" not in payload
    assert "УИД_КП" not in payload
    assert "uid_order_1c" not in details.model_dump()
    assert "uid_kp_1c" not in details.model_dump()
    payable = _payable("15421", "13", 2)
    assert payload["Склад"] == _WAREHOUSE
    assert payload["Самовывоз"] is True
    assert payload["Товары"][0]["СуммаДоставки"] == 0.0
    assert "Склад" not in payload["Товары"][0]
    assert _warehouse(db_path) == _WAREHOUSE
    assert payload["Товары"][0]["Цена"] == 15421.0
    assert payload["СуммаНДС"] == float(_included_vat(payable))
    assert payload["СуммаДокумента"] == float(payable)
    assert payload["СуммаНДС"] != 1.23
    keys = list(payload)
    assert keys.index("НомерДоговора") == keys.index("Контрагент") + 1
    assert payload["НомерДоговора"] == "0001/09/26"
    assert payload["Товары"][0]["GUID"] == "guid-line"
    assert details.status == "на согласовании"
    assert _status(db_path) == "на согласовании"
    assert _snapshot(db_path)


def test_invoice_export_from_on_approval_does_not_write_another_create(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)
    service = _service(db_path, export_dir)
    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    with pytest.raises(ArchiveValidationError, match="в архиве"):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    assert len(list(export_dir.glob("new_22_*.json"))) == 1
    assert list(export_dir.glob("invoice_create_*.json")) == []
    assert _status(db_path) == "на согласовании"


def test_invoice_export_file_error_does_not_change_status(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveError

    db_path = _seed_kp(tmp_path)
    blocked = tmp_path / "not-a-directory"
    blocked.write_text("file", encoding="utf-8")
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)
    service = _service(db_path, blocked)

    with pytest.raises(ArchiveError):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    assert _status(db_path) == "в архиве"
    assert _warehouse(db_path) is None
    assert _sent_counterparty(db_path) is None


def _patch_gates(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)


def _set_order_ids(
    db_path: str,
    number: str,
    *,
    uid_order: str | None = _UID_ORDER,
    uid_kp: str | None = _UID_KP,
) -> None:
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            UPDATE KP_offers
            SET order_number_1c = ?, uid_order_1c = ?, uid_kp_1c = ?
            WHERE kp_id = 22
            """,
            (number, uid_order, uid_kp),
        )
        conn.commit()


def _set_qty(db_path: str, qty: int) -> None:
    with sqlite3.connect(db_path) as conn:
        conn.execute("UPDATE kp_plates SET qty = ? WHERE kp_id = 22", (qty,))
        conn.commit()


def test_invoice_correction_without_number_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path, status="на согласовании", snapshot="stored-hash")
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="номер заказа из 1С ещё не записан"):
        service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    assert not export_dir.exists() or list(export_dir.glob("*.json")) == []
    assert _status(db_path) == "на согласовании"
    assert _snapshot(db_path) == "stored-hash"


def test_invoice_correction_same_snapshot_refuses(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)
    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)
    _set_order_ids(db_path, "ЯР-1")
    stored = _snapshot(db_path)

    with pytest.raises(ArchiveValidationError, match="не изменил"):
        service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    assert list(export_dir.glob("delta_22_*.json")) == []
    assert list(export_dir.glob("invoice_update_*.json")) == []
    assert _status(db_path) == "на согласовании"
    assert _snapshot(db_path) == stored


def test_invoice_correction_changed_qty_writes_update_and_keeps_status(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)
    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)
    _set_order_ids(db_path, "ЯР-77")
    _set_qty(db_path, 5)
    before = service.get_details(22, user={"id": 1, "role": "admin"})
    assert before.correction_pending is True
    stored = _snapshot(db_path)

    details = service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    files = list(export_dir.glob("delta_22_*.json"))
    assert len(files) == 1
    assert list(export_dir.glob("invoice_update_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert list(payload)[:3] == ["УИД_ЗК", "Номер_ЗК", "УИД_КП"]
    assert payload["УИД_ЗК"] == _UID_ORDER
    assert payload["Номер_ЗК"] == "ЯР-77"
    assert payload["УИД_КП"] == _UID_KP
    assert "event" not in payload
    assert "action" not in payload
    assert "НомерЗаказа" not in payload
    assert payload["Склад"] == _WAREHOUSE
    assert "Самовывоз" in payload
    assert _warehouse(db_path) == _WAREHOUSE
    assert payload["Документ"] == "КоммерческоеПредложение"
    assert payload["Статус"] == "в архиве"
    assert len(payload["Товары"]) == 1
    assert payload["Товары"][0]["Количество"] == 5
    assert details.status == "на согласовании"
    assert details.correction_pending is False
    assert _status(db_path) == "на согласовании"
    assert _snapshot(db_path) not in (None, stored)


def test_invoice_export_unknown_warehouse_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="Неизвестный склад"):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse="Чужой склад")

    assert _status(db_path) == "в архиве"
    assert _warehouse(db_path) is None
    assert list(export_dir.glob("*.json")) == []


def test_invoice_export_empty_warehouse_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="Укажите склад"):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse="  ")

    assert _status(db_path) == "в архиве"
    assert not export_dir.exists() or list(export_dir.glob("*.json")) == []


def test_invoice_export_unready_pile_boiler_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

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
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="С99.99-9"):
        service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    assert _status(db_path) == "в архиве"
    assert _warehouse(db_path) is None
    assert list(export_dir.glob("*.json")) == []


def test_invoice_export_delivery_share_is_after_discount(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(tmp_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            UPDATE KP_offers
            SET logistics_cost = 1000.01, discount_percent = 10
            WHERE kp_id = 22
            """
        )
        conn.execute(
            "UPDATE kp_plates SET length_m = 6, width_m = 1.2, qty = 2 WHERE kp_id = 22"
        )
        conn.commit()
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)

    payload = json.loads(
        next(export_dir.glob("new_22_*.json")).read_text(encoding="utf-8")
    )
    goods = payload["Товары"]
    assert len(goods) == 1
    assert "доставк" not in goods[0]["Номенклатура"].lower()
    assert goods[0]["Цена"] == 15421.0
    assert goods[0]["ПроцентСкидки"] == 6.76
    assert payload["ПроцентСкидки"] == 6.76
    assert goods[0]["СуммаДоставки"] == 1000.01
    assert payload["Самовывоз"] is False
    payable = _payable("15421", "10", 2, "1000.01")
    assert payload["СуммаДокумента"] == float(payable)
    assert payload["СуммаНДС"] == float(_included_vat(payable))
    assert payload["СуммаНДС"] != 1.23


def test_invoice_correction_empty_warehouse_without_body_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(
        tmp_path,
        status="на согласовании",
        order_number="ЯР-3",
        uid_order=_UID_ORDER,
        uid_kp=_UID_KP,
        snapshot="stored-hash",
    )
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="Укажите склад"):
        service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    assert _status(db_path) == "на согласовании"
    assert _warehouse(db_path) is None
    assert _snapshot(db_path) == "stored-hash"
    assert list(export_dir.glob("*.json")) == []


def test_invoice_correction_empty_warehouse_saves_name_on_update(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(
        tmp_path,
        status="на согласовании",
        order_number="ЯР-3",
        uid_order=_UID_ORDER,
        uid_kp=_UID_KP,
        snapshot="stored-hash",
    )
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    service.export_invoice_correction(
        22, user={"id": 1, "role": "admin"}, warehouse="БСУ склад"
    )

    files = list(export_dir.glob("delta_22_*.json"))
    assert len(files) == 1
    assert list(export_dir.glob("invoice_update_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert list(payload)[:3] == ["УИД_ЗК", "Номер_ЗК", "УИД_КП"]
    assert "action" not in payload
    assert payload["Склад"] == "БСУ склад"
    assert "Самовывоз" in payload
    assert _warehouse(db_path) == "БСУ склад"
    assert _status(db_path) == "на согласовании"


def test_invoice_correction_without_uid_writes_no_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError

    db_path = _seed_kp(
        tmp_path,
        status="на согласовании",
        order_number="469",
        snapshot="stored-hash",
    )
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)

    with pytest.raises(ArchiveValidationError, match="номер заказа из 1С ещё не записан"):
        service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    assert not export_dir.exists() or list(export_dir.glob("*.json")) == []
    assert list(export_dir.glob("delta_*.json")) == []
    assert _status(db_path) == "на согласовании"
    assert _snapshot(db_path) == "stored-hash"


def _offer_columns(db_path: str) -> set[str]:
    with sqlite3.connect(db_path) as conn:
        return {row[1] for row in conn.execute("PRAGMA table_info(KP_offers)")}


def _order_ids(db_path: str, kp_id: int) -> tuple | None:
    with sqlite3.connect(db_path) as conn:
        return conn.execute(
            """
            SELECT order_number_1c, uid_order_1c, uid_kp_1c
            FROM KP_offers WHERE kp_id = ?
            """,
            (kp_id,),
        ).fetchone()


def test_schema_adds_order_uid_columns_on_repeat(tmp_path: Path) -> None:
    from core.kp_db_schema import _init_schema_impl

    db_path = str(tmp_path / "plita.db")
    _init_schema_impl(db_path)
    _init_schema_impl(db_path)

    columns = _offer_columns(db_path)
    assert "uid_order_1c" in columns
    assert "uid_kp_1c" in columns
    assert "order_number_1c" in columns


def test_schema_fills_empty_kp31_order_ids_and_repeat_is_noop(tmp_path: Path) -> None:
    from core.kp_db_schema import _init_schema_impl, record_kp_order_ids

    db_path = str(tmp_path / "plita.db")
    _init_schema_impl(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (31, '29.09.2026')"
        )
    assert _order_ids(db_path, 31) == (None, None, None)

    _init_schema_impl(db_path)
    assert _order_ids(db_path, 31) == ("469", _UID_ORDER, _UID_KP)

    with sqlite3.connect(db_path) as conn:
        record_kp_order_ids(
            conn,
            31,
            order_number="469",
            uid_order=_UID_ORDER,
            uid_kp=_UID_KP,
        )
    _init_schema_impl(db_path)
    assert _order_ids(db_path, 31) == ("469", _UID_ORDER, _UID_KP)


def test_schema_order_ids_conflict_does_not_change_row(tmp_path: Path) -> None:
    import os

    from core import kp_db_schema

    db_path = str(tmp_path / "plita.db")
    kp_db_schema._init_schema_impl(db_path)
    stored = ("111", "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa", "bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb")
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO KP_offers (
                kp_id, creation_date, customer_name,
                order_number_1c, uid_order_1c, uid_kp_1c
            ) VALUES (31, '29.09.2026', 'ПТК', ?, ?, ?)
            """,
            stored,
        )

    with sqlite3.connect(db_path) as conn:
        with pytest.raises(kp_db_schema.KpOrderIdConflictError):
            kp_db_schema.record_kp_order_ids(
                conn,
                31,
                order_number="469",
                uid_order=_UID_ORDER,
                uid_kp=_UID_KP,
            )
    assert _order_ids(db_path, 31) == stored

    kp_db_schema._schema_ready.discard(os.path.abspath(db_path))
    kp_db_schema.ensure_schema(db_path)
    assert _order_ids(db_path, 31) == stored
    with sqlite3.connect(db_path) as conn:
        name = conn.execute(
            "SELECT customer_name FROM KP_offers WHERE kp_id = 31"
        ).fetchone()
    assert name[0] == "ПТК"


def test_schema_without_kp31_does_not_insert_order_ids(tmp_path: Path) -> None:
    from core.kp_db_schema import _init_schema_impl, record_kp_order_ids

    db_path = str(tmp_path / "plita.db")
    _init_schema_impl(db_path)
    with sqlite3.connect(db_path) as conn:
        record_kp_order_ids(
            conn,
            31,
            order_number="469",
            uid_order=_UID_ORDER,
            uid_kp=_UID_KP,
        )
        count = conn.execute("SELECT COUNT(*) FROM KP_offers WHERE kp_id = 31").fetchone()
    _init_schema_impl(db_path)

    assert count[0] == 0
    assert _order_ids(db_path, 31) is None


def test_sent_counterparty_column_stays_null_for_existing_rows(tmp_path: Path) -> None:
    from core.kp_db_schema import _init_schema_impl, ensure_schema

    db_path = str(tmp_path / "plita.db")
    _init_schema_impl(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO KP_offers (creation_date, invoice_snapshot_hash)
            VALUES ('01.01.2026', 'kept')
            """
        )
        kp_id = int(conn.execute("SELECT last_insert_rowid()").fetchone()[0])
        conn.execute("ALTER TABLE KP_offers DROP COLUMN invoice_sent_counterparty_id")
        conn.commit()

    _init_schema_impl(db_path)
    _init_schema_impl(db_path)
    ensure_schema(db_path)
    ensure_schema(db_path)

    with sqlite3.connect(db_path) as conn:
        columns = {row[1] for row in conn.execute("PRAGMA table_info(KP_offers)")}
        stored = conn.execute(
            """
            SELECT invoice_snapshot_hash, invoice_sent_counterparty_id
            FROM KP_offers WHERE kp_id = ?
            """,
            (kp_id,),
        ).fetchone()
    assert "invoice_sent_counterparty_id" in columns
    assert stored == ("kept", None)


def test_commit_invoice_snapshot_without_counterparty_still_writes_hash(
    tmp_path: Path,
) -> None:
    from core.kp.offers_write import commit_invoice_snapshot

    db_path = _seed_kp(tmp_path, status="на согласовании", snapshot="old")
    party = _card_counterparty(db_path)

    commit_invoice_snapshot(22, "hash-1", db_path)

    assert _snapshot(db_path) == "hash-1"
    assert _sent_counterparty(db_path) is None

    commit_invoice_snapshot(22, "hash-2", db_path, counterparty_id=party)

    assert _snapshot(db_path) == "hash-2"
    assert _sent_counterparty(db_path) == party

    commit_invoice_snapshot(22, "hash-3", db_path)

    assert _snapshot(db_path) == "hash-3"
    assert _sent_counterparty(db_path) == party


def test_invoice_export_remembers_card_counterparty_after_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)
    party = _card_counterparty(db_path)

    details = service.export_invoice(
        22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE
    )

    assert list(export_dir.glob("new_22_*.json"))
    assert _sent_counterparty(db_path) == party == details.counterparty_id
    assert details.correction_pending is False
    assert "invoice_sent_counterparty_id" not in details.model_dump()


def test_invoice_correction_remembers_card_counterparty_after_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db_path = _seed_kp(tmp_path)
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)
    service.export_invoice(22, user={"id": 1, "role": "admin"}, warehouse=_WAREHOUSE)
    party = _card_counterparty(db_path)
    _set_order_ids(db_path, "ЯР-77")
    _set_qty(db_path, 5)

    details = service.export_invoice_correction(22, user={"id": 1, "role": "admin"})

    assert list(export_dir.glob("delta_22_*.json"))
    assert _sent_counterparty(db_path) == party == details.counterparty_id
    assert details.correction_pending is False
    assert "invoice_sent_counterparty_id" not in details.model_dump()


def test_null_sent_counterparty_same_composition_is_not_pending(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveValidationError
    from core.invoice_export import card_offer_from_kp, invoice_snapshot_hash

    db_path = _seed_kp(
        tmp_path,
        status="на согласовании",
        order_number="ЯР-1",
        uid_order=_UID_ORDER,
        uid_kp=_UID_KP,
        snapshot="placeholder",
    )
    export_dir = tmp_path / "exchange"
    _patch_gates(monkeypatch)
    service = _service(db_path, export_dir)
    raw = service.repository.get_by_id(22)
    assert raw is not None
    current = invoice_snapshot_hash(card_offer_from_kp(raw))
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "UPDATE KP_offers SET invoice_snapshot_hash = ? WHERE kp_id = 22",
            (current,),
        )
        conn.commit()

    details = service.get_details(22, user={"id": 1, "role": "admin"})

    assert _sent_counterparty(db_path) is None
    assert details.correction_pending is False
    with pytest.raises(ArchiveValidationError, match="не изменил"):
        service.export_invoice_correction(22, user={"id": 1, "role": "admin"})
    assert _sent_counterparty(db_path) is None
    assert list(export_dir.glob("*.json")) == []


# --- GB-004: JSON счёта держит марку КП, GUID со свёртки ----------------------

BRIDGE_LATIN_GUID = "46850a10-a7e5-11eb-8f80-04d9f5387845"


def _seed_bridge_guid_db(pb_path: Path, *, t7: bool = True, t1: bool = False) -> None:
    from core.nomenclature_guid import ensure_schema, upsert
    from core.plate_guid_choice import ensure_schema as ensure_choice_schema

    conn = sqlite3.connect(pb_path)
    try:
        ensure_schema(conn)
        ensure_choice_schema(conn)
        if t7:
            upsert(
                conn,
                "bridge_pile",
                "C8-35T7",
                guid_1c=BRIDGE_LATIN_GUID,
                match_status="auto",
            )
        if t1:
            upsert(conn, "bridge_pile", "C8-35T1", match_status="missing")
        conn.commit()
    finally:
        conn.close()


def _bridge_offer(mark: str) -> dict:
    return {
        "kp_id": 363,
        "lines": [
            {
                "name": mark,
                "qty": 20,
                "price": 1000.0,
                "product_kind": "bridge_pile",
            }
        ],
    }


def test_goods_line_keeps_kp_bridge_mark_and_folded_guid() -> None:
    from core.invoice_export import _goods_line

    offer = _bridge_offer("С8-35Т7")
    line = dict(offer["lines"][0])
    line["guid"] = BRIDGE_LATIN_GUID
    money = {
        "discount": Decimal("0"),
        "net": Decimal("20000"),
        "vat": Decimal("0"),
        "payable": Decimal("20000"),
        "delivery": Decimal("0"),
    }

    payload = _goods_line(offer, line, money, price=Decimal("1000"))

    assert payload["Номенклатура"] == "С8-35Т7"
    assert payload["GUID"] == BRIDGE_LATIN_GUID


def test_attach_invoice_guids_keeps_cyrillic_mark_and_latin_guid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.core.settings import get_settings

    db_path = _seed_kp(tmp_path)
    pb_path = tmp_path / "pb.db"
    _seed_bridge_guid_db(pb_path)
    monkeypatch.setenv("PB_DB_PATH", str(pb_path))
    get_settings.cache_clear()
    service = _service(db_path, tmp_path / "exchange")
    offer = _bridge_offer("С8-35Т7")

    service._attach_invoice_guids(offer)

    assert offer["lines"][0]["name"] == "С8-35Т7"
    assert offer["lines"][0]["guid"] == BRIDGE_LATIN_GUID
    get_settings.cache_clear()


def test_invoice_export_block_releases_folded_bridge_letter(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.core.settings import get_settings

    db_path = _seed_kp(tmp_path)
    pb_path = tmp_path / "pb.db"
    _seed_bridge_guid_db(pb_path)
    monkeypatch.setenv("PB_DB_PATH", str(pb_path))
    get_settings.cache_clear()
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    service = _service(db_path, tmp_path / "exchange")
    raw = {
        "status": "в архиве",
        "counterparty_id": 1,
        "kp_id": 363,
        "bridge_piles": [{"mark": "С8-35Т7", "qty": 20, "unit_price": 1000}],
    }

    assert service._invoice_export_block(raw) is None
    get_settings.cache_clear()


def test_invoice_export_block_still_holds_t1_without_guid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.core.settings import get_settings

    db_path = _seed_kp(tmp_path)
    pb_path = tmp_path / "pb.db"
    _seed_bridge_guid_db(pb_path, t7=True, t1=False)
    monkeypatch.setenv("PB_DB_PATH", str(pb_path))
    get_settings.cache_clear()
    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract_row,
    )
    service = _service(db_path, tmp_path / "exchange")
    raw = {
        "status": "в архиве",
        "counterparty_id": 1,
        "kp_id": 363,
        "bridge_piles": [{"mark": "С8-35Т1", "qty": 34, "unit_price": 1000}],
    }

    block = service._invoice_export_block(raw)

    assert block is not None
    assert "С8-35Т1" in block
    get_settings.cache_clear()

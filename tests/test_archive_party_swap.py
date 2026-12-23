"""Смена уже привязанного юрлица: карточка в архиве и дельта на согласовании."""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pytest

from app.core.settings import get_settings
from app.main import create_app
from app.repositories.counterparties_repository import CounterpartiesRepository
from app.repositories.kp_archive_repository import KpArchiveRepository
from app.security.session import create_session_token
from app.services.archive_service import (
    ArchiveNotFoundError,
    ArchiveService,
    ArchiveValidationError,
    MSG_BIND_ONLY_ARCHIVE,
)
from core.kp.offers_write import unbind_kp_counterparty
from core.kp_persistence_service import KpPersistenceService
from core.supply_contract import CANCELLED_STATUS
from tests.helpers import kp_db_fixtures as fx
from tests.helpers.auth_fixtures import patch_auth_users
from tests.helpers.csrf import CsrfAwareTestClient

ADMIN = {"id": 1, "role": "admin"}
MSG_NO_CONTRACT = "Нет действующего договора поставки"
MSG_NEED_COUNTERPARTY = "Сначала занесите контрагента"

_ORDER = [
    {
        "name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 1000.0,
        "weight": 500.0,
        "length_dm_raw": "60",
        "concrete_grade": "М500",
    }
]


def _seed_clients(db: str) -> dict[str, dict]:
    repo = CounterpartiesRepository(db_path=db)
    client = repo.insert(
        code_1c="00-client",
        name="РОМАШКА ООО",
        inn="7701000001",
        kpp="770101001",
        is_client=True,
        source="import",
    )
    other = repo.insert(
        code_1c="00-other",
        name="ЛЮТИК ООО",
        inn="7702000002",
        kpp="770202002",
        is_client=True,
        source="import",
    )
    return {"client": client, "other": other}


def _service(db: str, tmp_path: Path) -> ArchiveService:
    return ArchiveService(
        repository=KpArchiveRepository(db_path=db),
        outputs_dir=tmp_path / "out",
        export_dir=tmp_path / "exchange",
    )


def _save_swap_kp(
    db: str,
    *,
    counterparty_id: int,
    customer_name: str = "СТАРОЕ ИМЯ",
    customer_inn: str = "7701000001",
    customer_kpp: str = "770101001",
    status: str = "в архиве",
) -> int:
    return KpPersistenceService.save_kp_to_db(
        "01.01.2026",
        _ORDER,
        customer_name=customer_name,
        status=status,
        owner_user_id=1,
        db_path=db,
        counterparty_id=counterparty_id,
        customer_inn=customer_inn,
        customer_kpp=customer_kpp,
    )


def _insert_contract(
    db: str,
    *,
    counterparty_id: int,
    number: str,
    status: str = "нет",
) -> None:
    with sqlite3.connect(db) as conn:
        conn.execute(
            """
            INSERT INTO supply_contract (
                counterparty_id, number, contract_date, manager_name, status,
                legal_form, full_name, short_name, signatory_name, signatory_verb,
                authority_basis, inn, ogrn, legal_address, email,
                bank_name, account, corr_account, bik,
                created_at, created_by_user_id
            ) VALUES (
                ?, ?, '2026-09-25', 'Иван', ?,
                'ooo', 'Клиент', 'Клиент', 'Иванов', 'действующего',
                'устав', '7702000002', '1027700000001', 'Москва', 'a@b.ru',
                'Банк', '40702810000000000001', '30101810000000000001', '044525225',
                '2026-09-25T12:00:00', 1
            )
            """,
            (counterparty_id, number, status),
        )
        conn.commit()


def _snapshot(db: str, kp_id: int) -> tuple:
    with sqlite3.connect(db) as conn:
        return conn.execute(
            """
            SELECT customer_name, counterparty_id, customer_inn, customer_kpp
            FROM KP_offers WHERE kp_id = ?
            """,
            (kp_id,),
        ).fetchone()


def _sent_party(db: str, kp_id: int) -> int | None:
    with sqlite3.connect(db) as conn:
        row = conn.execute(
            "SELECT invoice_sent_counterparty_id FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    if row is None or row[0] is None:
        return None
    return int(row[0])


def _exchange_files(tmp_path: Path) -> list[Path]:
    directory = tmp_path / "exchange"
    if not directory.exists():
        return []
    return list(directory.glob("*.json"))


def _count_counterparties(db: str) -> int:
    with sqlite3.connect(db) as conn:
        return int(conn.execute("SELECT COUNT(*) FROM counterparties").fetchone()[0])


def test_swap_in_archive_with_contract_updates_card_and_writes_no_file(
    tmp_path: Path,
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    _insert_contract(db, counterparty_id=int(seeded["other"]["id"]), number="1034/11/26")
    service = _service(db, tmp_path)

    details = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert details.counterparty_id == seeded["other"]["id"]
    assert details.customer_name == "ЛЮТИК ООО"
    assert details.customer_inn == "7702000002"
    assert details.customer_kpp == "770202002"
    assert details.status == "в архиве"
    assert _snapshot(db, kp_id) == (
        "ЛЮТИК ООО",
        seeded["other"]["id"],
        "7702000002",
        "770202002",
    )
    assert _exchange_files(tmp_path) == []


def test_swap_in_archive_without_contract_writes_the_card(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)

    details = service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert details.counterparty_id == other_id
    assert details.customer_name == "ЛЮТИК ООО"
    assert details.customer_inn == "7702000002"
    assert details.customer_kpp == "770202002"
    assert details.status == "в архиве"
    assert details.invoice_export_block == MSG_NO_CONTRACT
    assert _snapshot(db, kp_id) == (
        "ЛЮТИК ООО",
        other_id,
        "7702000002",
        "770202002",
    )
    assert _sent_party(db, kp_id) == client_id
    assert _exchange_files(tmp_path) == []


def test_swap_in_archive_blank_or_cancelled_contract_writes_the_card(
    tmp_path: Path,
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    _insert_contract(db, counterparty_id=other_id, number="")
    service = _service(db, tmp_path)

    blank = service.bind_counterparty(kp_id, other_id, user=ADMIN)
    assert blank.customer_name == "ЛЮТИК ООО"
    assert blank.counterparty_id == other_id
    assert _snapshot(db, kp_id)[0] == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []

    back = service.bind_counterparty(kp_id, client_id, user=ADMIN)
    assert back.counterparty_id == client_id
    assert _snapshot(db, kp_id)[1] == client_id

    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE supply_contract SET number = ?, status = ? WHERE counterparty_id = ?",
            ("0001/01/26", CANCELLED_STATUS, other_id),
        )
        conn.commit()

    cancelled = service.bind_counterparty(kp_id, other_id, user=ADMIN)
    assert cancelled.customer_name == "ЛЮТИК ООО"
    assert cancelled.counterparty_id == other_id
    assert cancelled.invoice_export_block == MSG_NO_CONTRACT
    assert _snapshot(db, kp_id)[0] == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []


def test_swap_same_counterparty_keeps_name_and_writes_no_file(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    _insert_contract(db, counterparty_id=client_id, number="0962/05/26")
    service = _service(db, tmp_path)
    before = _snapshot(db, kp_id)

    details = service.bind_counterparty(kp_id, client_id, user=ADMIN)

    assert details.customer_name == "СТАРОЕ ИМЯ"
    assert details.counterparty_id == client_id
    assert _snapshot(db, kp_id) == before
    assert _exchange_files(tmp_path) == []


def test_new_code_without_contract_writes_directory_and_card(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)
    before = _count_counterparties(db)

    details = service.create_and_bind_counterparty(
        kp_id,
        name="МЭКОС ООО",
        code_1c="00-00003495",
        inn="3528264720",
        kpp="201501001",
        user=ADMIN,
    )

    assert _count_counterparties(db) == before + 1
    row = CounterpartiesRepository(db_path=db).get_by_code_1c("00-00003495")
    assert row is not None
    assert row["source"] == "manual"
    assert row["name"] == "МЭКОС ООО"
    assert details.counterparty_id == row["id"]
    assert details.customer_name == "МЭКОС ООО"
    assert details.customer_inn == "3528264720"
    assert details.customer_kpp == "201501001"
    assert details.invoice_export_block == MSG_NO_CONTRACT
    assert _snapshot(db, kp_id) == (
        "МЭКОС ООО",
        row["id"],
        "3528264720",
        "201501001",
    )
    assert _sent_party(db, kp_id) == client_id
    assert _exchange_files(tmp_path) == []

    again = service.create_and_bind_counterparty(
        kp_id,
        name="МЭКОС ООО",
        code_1c="00-00003495",
        inn="3528264720",
        kpp="201501001",
        user=ADMIN,
    )
    assert _count_counterparties(db) == before + 1
    assert again.counterparty_id == row["id"]
    assert again.customer_name == "МЭКОС ООО"


def test_empty_code_on_swap_does_not_insert_directory_row(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    service = _service(db, tmp_path)
    before = _count_counterparties(db)

    with pytest.raises(ArchiveValidationError, match="обязательны"):
        service.create_and_bind_counterparty(
            kp_id, name="  ", code_1c="00-EMPTY", user=ADMIN
        )

    assert _count_counterparties(db) == before
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _exchange_files(tmp_path) == []


_WAREHOUSE = "Склад Готовой Продукции"
_UID_ORDER = "b5b2d0ff-eca3-11f1-900c-04d9f5387845"
_UID_KP = "b5b2d0ef-eca3-11f1-900c-04d9f5387845"
_ORDER_NUMBER = "884"
_SPEC_JSON = '{"payment":"prepay_100","kept":true}'
_PAID_AT = "2026-09-28T10:00:00"
MSG_WAIT_NUMBER = "Дождитесь номера счёта"


def _allow_guid(lines, _conn):
    from core.guid_gate import GateReport, ReadyItem

    return GateReport(
        ready=tuple(ReadyItem(line=line, guid="guid-line") for line in lines),
        missing=(),
    )


def _patch_swap_gates(monkeypatch: pytest.MonkeyPatch, numbers: dict[int, str]) -> None:
    def active(_self, counterparty_id: int):
        number = numbers.get(int(counterparty_id))
        if not number:
            return None
        return {
            "counterparty_id": int(counterparty_id),
            "status": "нет",
            "number": number,
        }

    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        active,
    )
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)


def _stamp_approval(
    db: str,
    kp_id: int,
    *,
    number: str | None = _ORDER_NUMBER,
    uid_order: str | None = _UID_ORDER,
    uid_kp: str | None = _UID_KP,
    warehouse: str | None = _WAREHOUSE,
    snapshot: str | None = "stored-hash",
    status: str = "на согласовании",
) -> None:
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE kp_meta SET status = ?, paid_at = ? WHERE kp_id = ?",
            (status, _PAID_AT, kp_id),
        )
        conn.execute(
            """
            UPDATE KP_offers
            SET order_number_1c = ?, uid_order_1c = ?, uid_kp_1c = ?,
                invoice_warehouse = ?, invoice_snapshot_hash = ?, specification_json = ?
            WHERE kp_id = ?
            """,
            (number, uid_order, uid_kp, warehouse, snapshot, _SPEC_JSON, kp_id),
        )
        conn.commit()


def _approval_case(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *,
    numbers: dict[int, str] | None = None,
    **stamp: object,
):
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    _stamp_approval(db, kp_id, **stamp)
    if numbers is None:
        numbers = {client_id: "0962/05/26", other_id: "1034/11/26"}
    _patch_swap_gates(monkeypatch, numbers)
    return db, _service(db, tmp_path), kp_id, seeded


def _delta_files(tmp_path: Path, kp_id: int) -> list[Path]:
    directory = tmp_path / "exchange"
    if not directory.exists():
        return []
    return sorted(directory.glob(f"delta_{kp_id}_*.json"))


def _frozen_invoice(db: str, kp_id: int) -> tuple:
    with sqlite3.connect(db) as conn:
        offer = conn.execute(
            """
            SELECT order_number_1c, uid_order_1c, uid_kp_1c,
                   invoice_warehouse, specification_json, invoice_snapshot_hash
            FROM KP_offers WHERE kp_id = ?
            """,
            (kp_id,),
        ).fetchone()
        meta = conn.execute(
            "SELECT status, paid_at FROM kp_meta WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    return offer, meta


def _composition_hash(service: ArchiveService, kp_id: int) -> str:
    from core.invoice_export import card_offer_from_kp, invoice_snapshot_hash

    raw = service.repository.get_by_id(kp_id)
    assert raw is not None
    return invoice_snapshot_hash(card_offer_from_kp(raw))


def test_swap_on_approval_writes_delta_then_card(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    current = _composition_hash(service, kp_id)
    _stamp_approval(db, kp_id, snapshot=current)
    before = _frozen_invoice(db, kp_id)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])

    details = service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert _delta_files(tmp_path, kp_id) == []
    assert _exchange_files(tmp_path) == []
    assert details.customer_name == "ЛЮТИК ООО"
    assert details.customer_inn == "7702000002"
    assert details.customer_kpp == "770202002"
    assert details.status == "на согласовании"
    assert details.correction_pending is True
    assert "invoice_sent_counterparty_id" not in details.model_dump()
    assert _composition_hash(service, kp_id) == current
    assert _sent_party(db, kp_id) == client_id
    frozen, meta = _frozen_invoice(db, kp_id)
    assert frozen[:5] == before[0][:5]
    assert frozen[5] == current
    assert meta == ("на согласовании", _PAID_AT)

    back = service.bind_counterparty(kp_id, client_id, user=ADMIN)

    assert _exchange_files(tmp_path) == []
    assert back.customer_name == "РОМАШКА ООО"
    assert back.correction_pending is False
    assert _sent_party(db, kp_id) == client_id
    with pytest.raises(ArchiveValidationError, match="Состав не изменился"):
        service.export_invoice_correction(kp_id, user=ADMIN)
    assert _exchange_files(tmp_path) == []

    again = service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert _exchange_files(tmp_path) == []
    assert again.customer_name == "ЛЮТИК ООО"
    assert again.correction_pending is True
    assert _sent_party(db, kp_id) == client_id
    sent = service.export_invoice_correction(kp_id, user=ADMIN)

    files = _delta_files(tmp_path, kp_id)
    assert len(files) == 1
    assert list((tmp_path / "exchange").glob(f"new_{kp_id}_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert list(payload)[:3] == ["УИД_ЗК", "Номер_ЗК", "УИД_КП"]
    assert payload["УИД_ЗК"] == _UID_ORDER
    assert payload["Номер_ЗК"] == _ORDER_NUMBER
    assert payload["УИД_КП"] == _UID_KP
    assert payload["Клиент"] == "ЛЮТИК ООО"
    assert payload["Контрагент"]["Наименование"] == "ЛЮТИК ООО"
    assert payload["Контрагент"]["Код"] == "00-other"
    assert payload["Контрагент"]["ИНН"] == "7702000002"
    assert payload["Контрагент"]["GUID"] in (None, "")
    assert payload["НомерДоговора"] == "1034/11/26"
    assert payload["Статус"] == "в архиве"
    assert payload["Склад"] == _WAREHOUSE
    assert payload["Товары"][0]["Количество"] == 1
    assert sent.correction_pending is False
    assert sent.status == "на согласовании"
    assert _sent_party(db, kp_id) == other_id
    assert _frozen_invoice(db, kp_id)[0][5] == current
    assert _frozen_invoice(db, kp_id)[1] == ("на согласовании", _PAID_AT)

    returned = service.bind_counterparty(kp_id, client_id, user=ADMIN)

    assert len(_delta_files(tmp_path, kp_id)) == 1
    assert returned.customer_name == "РОМАШКА ООО"
    assert returned.correction_pending is True
    second_send = service.export_invoice_correction(kp_id, user=ADMIN)
    files = _delta_files(tmp_path, kp_id)
    assert len(files) == 2
    second = json.loads(files[-1].read_text(encoding="utf-8"))
    assert list(second)[:3] == ["УИД_ЗК", "Номер_ЗК", "УИД_КП"]
    assert second["УИД_ЗК"] == _UID_ORDER
    assert second["Номер_ЗК"] == _ORDER_NUMBER
    assert second["УИД_КП"] == _UID_KP
    assert second["Клиент"] == "РОМАШКА ООО"
    assert second["Контрагент"]["Код"] == "00-client"
    assert second["НомерДоговора"] == "0962/05/26"
    assert second["СуммаДокумента"] == payload["СуммаДокумента"]
    assert second["Статус"] == "в архиве"
    assert second_send.correction_pending is False
    assert _sent_party(db, kp_id) == client_id


def test_swap_on_approval_keeps_blank_inn_and_kpp(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Пустые ИНН и КПП нового юрлица не подменяются карточкой прежнего клиента."""
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    other_id = int(seeded["other"]["id"])
    current = _composition_hash(service, kp_id)
    _stamp_approval(db, kp_id, snapshot=current)
    before = _snapshot(db, kp_id)
    assert before[2] == "7701000001"
    assert before[3] == "770101001"
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE counterparties SET inn = NULL, kpp = NULL WHERE id = ?",
            (other_id,),
        )
        conn.commit()

    details = service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert _delta_files(tmp_path, kp_id) == []
    stored = _snapshot(db, kp_id)
    assert stored[2] is None
    assert stored[3] is None
    assert details.status == "на согласовании"
    assert details.customer_inn is None
    assert details.customer_kpp is None
    assert details.correction_pending is True

    service.export_invoice_correction(kp_id, user=ADMIN)

    files = _delta_files(tmp_path, kp_id)
    assert len(files) == 1
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Номер_ЗК"] == _ORDER_NUMBER
    assert payload["УИД_ЗК"] == _UID_ORDER
    assert payload["УИД_КП"] == _UID_KP
    assert payload["Контрагент"]["Код"] == "00-other"
    assert payload["НомерДоговора"] == "1034/11/26"
    assert payload["Контрагент"]["ИНН"] != before[2]
    assert payload["Контрагент"]["КПП"] != before[3]
    assert payload["Контрагент"]["ИНН"] is None
    assert payload["Контрагент"]["КПП"] is None
    assert stored[2] == payload["Контрагент"]["ИНН"]
    assert stored[3] == payload["Контрагент"]["КПП"]


def test_swap_on_approval_commits_hash_only_when_composition_already_differed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    with sqlite3.connect(db) as conn:
        conn.execute("UPDATE kp_plates SET qty = 2 WHERE kp_id = ?", (kp_id,))
        conn.commit()
    current = _composition_hash(service, kp_id)
    assert service.get_details(kp_id, user=ADMIN).correction_pending is True
    client_id = int(seeded["client"]["id"])

    details = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert _delta_files(tmp_path, kp_id) == []
    assert _frozen_invoice(db, kp_id)[0][5] == "stored-hash"
    assert details.status == "на согласовании"
    assert details.correction_pending is True
    assert _sent_party(db, kp_id) == client_id
    assert _frozen_invoice(db, kp_id)[1] == ("на согласовании", _PAID_AT)

    sent = service.export_invoice_correction(kp_id, user=ADMIN)

    files = _delta_files(tmp_path, kp_id)
    assert len(files) == 1
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Клиент"] == "ЛЮТИК ООО"
    assert payload["НомерДоговора"] == "1034/11/26"
    assert payload["Номер_ЗК"] == _ORDER_NUMBER
    assert payload["Товары"][0]["Количество"] == 2
    assert payload["Статус"] == "в архиве"
    assert sent.correction_pending is False
    assert sent.status == "на согласовании"
    assert _frozen_invoice(db, kp_id)[0][5] == current
    assert _sent_party(db, kp_id) == int(seeded["other"]["id"])
    assert _frozen_invoice(db, kp_id)[1] == ("на согласовании", _PAID_AT)


@pytest.mark.parametrize(
    ("number", "uid_order", "uid_kp"),
    [
        ("", _UID_ORDER, _UID_KP),
        ("884", "", _UID_KP),
        ("884", _UID_ORDER, ""),
        ("884", None, _UID_KP),
    ],
)
def test_swap_on_approval_without_invoice_ids_writes_nothing(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    number: str | None,
    uid_order: str | None,
    uid_kp: str | None,
) -> None:
    db, service, kp_id, seeded = _approval_case(
        tmp_path,
        monkeypatch,
        number=number,
        uid_order=uid_order,
        uid_kp=uid_kp,
    )

    with pytest.raises(ArchiveValidationError) as caught:
        service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert str(caught.value) == MSG_WAIT_NUMBER
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _sent_party(db, kp_id) is None
    assert _delta_files(tmp_path, kp_id) == []
    assert _exchange_files(tmp_path) == []


@pytest.mark.parametrize(
    ("warehouse", "message"),
    [
        (None, "Укажите склад"),
        ("", "Укажите склад"),
        ("Чужой склад", "Неизвестный склад"),
    ],
)
def test_swap_on_approval_bad_warehouse_writes_nothing(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    warehouse: str | None,
    message: str,
) -> None:
    db, service, kp_id, seeded = _approval_case(
        tmp_path, monkeypatch, warehouse=warehouse
    )

    details = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert details.customer_name == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []
    with pytest.raises(ArchiveValidationError) as caught:
        service.export_invoice_correction(kp_id, user=ADMIN)
    assert str(caught.value) == message
    assert _snapshot(db, kp_id)[0] == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []


def test_swap_file_error_keeps_the_card(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    current = _composition_hash(service, kp_id)
    _stamp_approval(db, kp_id, snapshot=current)
    calls: list[str] = []

    def boom(*_args, **_kwargs):
        calls.append("write")
        raise OSError("disk")

    monkeypatch.setattr(service, "_write_invoice_file", boom)

    details = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert calls == []
    assert details.customer_name == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []

    with pytest.raises(OSError, match="disk"):
        service.export_invoice_correction(kp_id, user=ADMIN)

    assert calls == ["write"]
    assert _snapshot(db, kp_id)[0] == "ЛЮТИК ООО"
    assert _exchange_files(tmp_path) == []
    assert service.get_details(kp_id, user=ADMIN).correction_pending is True


def test_swap_card_error_keeps_file_and_old_name(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    original = service.repository.update_counterparty

    def boom(*_args, **_kwargs):
        raise RuntimeError("card")

    monkeypatch.setattr(service.repository, "update_counterparty", boom)

    with pytest.raises(RuntimeError, match="card"):
        service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert _delta_files(tmp_path, kp_id) == []
    assert _exchange_files(tmp_path) == []
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _frozen_invoice(db, kp_id)[0][5] == "stored-hash"

    monkeypatch.setattr(service.repository, "update_counterparty", original)
    details = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert _delta_files(tmp_path, kp_id) == []
    assert details.customer_name == "ЛЮТИК ООО"
    assert _snapshot(db, kp_id)[0] == "ЛЮТИК ООО"


def test_swap_on_approval_without_contract_keeps_the_card(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    _stamp_approval(db, kp_id)
    _patch_swap_gates(monkeypatch, {client_id: "0962/05/26"})
    service = _service(db, tmp_path)

    with pytest.raises(ArchiveValidationError) as caught:
        service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert str(caught.value) == MSG_NO_CONTRACT
    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []


def test_new_code_on_approval_without_contract_inserts_before_refusal(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, _seeded = _approval_case(tmp_path, monkeypatch, numbers={})
    before = _count_counterparties(db)

    with pytest.raises(ArchiveValidationError) as caught:
        service.create_and_bind_counterparty(
            kp_id,
            name="МЭКОС ООО",
            code_1c="00-00003495",
            inn="3528264720",
            kpp="201501001",
            user=ADMIN,
        )

    assert str(caught.value) == MSG_NO_CONTRACT
    assert _count_counterparties(db) == before + 1
    row = CounterpartiesRepository(db_path=db).get_by_code_1c("00-00003495")
    assert row is not None
    assert row["source"] == "manual"
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []


@pytest.mark.parametrize(
    "status",
    ["в производстве", "выполнено", "в работе", "ждёт цену"],
)
def test_swap_rejects_statuses_after_approval(
    tmp_path: Path, status: str
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(
        db, counterparty_id=int(seeded["client"]["id"]), status=status
    )
    service = _service(db, tmp_path)

    with pytest.raises(ArchiveValidationError, match="в архиве"):
        service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _snapshot(db, kp_id)[1] == seeded["client"]["id"]
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []


def test_same_party_on_approval_does_not_light_correction(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    current = _composition_hash(service, kp_id)
    _stamp_approval(db, kp_id, snapshot=current)
    client_id = int(seeded["client"]["id"])

    details = service.bind_counterparty(kp_id, client_id, user=ADMIN)

    assert details.customer_name == "СТАРОЕ ИМЯ"
    assert details.correction_pending is False
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"


def test_payment_and_custom_specification_do_not_light_correction(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from datetime import date

    from core.specification_text import SpecificationChoice, specification_document

    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    current = _composition_hash(service, kp_id)
    document = specification_document(
        SpecificationChoice(
            payment="custom",
            term="by_date",
            delivery="pickup",
            custom_text="Оплата по счёту покупателя",
            term_date=date(2026, 10, 1),
        ),
        spec_date="2026-09-18",
        composition_hash=current,
        has_piles=False,
    )
    stored_spec = json.dumps(document, ensure_ascii=False)
    _stamp_approval(db, kp_id, snapshot=current)
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE kp_meta SET paid_at = ? WHERE kp_id = ?",
            ("2026-11-01T00:00:00", kp_id),
        )
        conn.execute(
            "UPDATE KP_offers SET specification_json = ? WHERE kp_id = ?",
            (stored_spec, kp_id),
        )
        conn.commit()

    quiet = service.get_details(kp_id, user=ADMIN)

    assert quiet.correction_pending is False
    assert quiet.specification_stale_custom is False
    assert quiet.paid_at == "2026-11-01T00:00:00"

    swapped = service.bind_counterparty(kp_id, int(seeded["other"]["id"]), user=ADMIN)

    assert _exchange_files(tmp_path) == []
    assert swapped.correction_pending is True
    assert swapped.specification_stale_custom is False
    assert swapped.paid_at == "2026-11-01T00:00:00"
    assert _frozen_invoice(db, kp_id)[0][4] == stored_spec
    assert _composition_hash(service, kp_id) == current


def test_archive_swap_without_contract_blocks_invoice_until_contract(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)

    swapped = service.bind_counterparty(kp_id, other_id, user=ADMIN)
    assert swapped.customer_name == "ЛЮТИК ООО"
    assert swapped.invoice_export_block == MSG_NO_CONTRACT
    assert swapped.status == "в архиве"

    with pytest.raises(ArchiveValidationError) as caught:
        service.export_invoice(kp_id, user=ADMIN, warehouse=_WAREHOUSE)

    assert str(caught.value) == MSG_NO_CONTRACT
    assert service.get_details(kp_id, user=ADMIN).status == "в архиве"
    assert _exchange_files(tmp_path) == []

    _insert_contract(db, counterparty_id=other_id, number="1034/11/26")
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)

    ready = service.get_details(kp_id, user=ADMIN)
    assert ready.invoice_export_block is None

    sent = service.export_invoice(kp_id, user=ADMIN, warehouse=_WAREHOUSE)
    files = list((tmp_path / "exchange").glob(f"new_{kp_id}_*.json"))
    assert len(files) == 1
    assert list((tmp_path / "exchange").glob(f"delta_{kp_id}_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Клиент"] == "ЛЮТИК ООО"
    assert payload["НомерДоговора"] == "1034/11/26"
    assert sent.status == "на согласовании"
    assert sent.counterparty_id == other_id


def test_archive_swap_then_invoice_remembers_the_new_client(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    other_id = int(seeded["other"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    _insert_contract(db, counterparty_id=client_id, number="0962/05/26")
    _insert_contract(db, counterparty_id=other_id, number="1034/11/26")
    monkeypatch.setattr("app.services.archive_service.assert_invoice_guids", _allow_guid)
    service = _service(db, tmp_path)

    swapped = service.bind_counterparty(kp_id, other_id, user=ADMIN)

    assert swapped.status == "в архиве"
    assert swapped.customer_name == "ЛЮТИК ООО"
    assert swapped.correction_pending is False
    assert _exchange_files(tmp_path) == []
    assert _sent_party(db, kp_id) == client_id

    sent = service.export_invoice(kp_id, user=ADMIN, warehouse=_WAREHOUSE)

    files = list((tmp_path / "exchange").glob(f"new_{kp_id}_*.json"))
    assert len(files) == 1
    assert list((tmp_path / "exchange").glob(f"delta_{kp_id}_*.json")) == []
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Клиент"] == "ЛЮТИК ООО"
    assert payload["НомерДоговора"] == "1034/11/26"
    assert sent.status == "на согласовании"
    assert sent.counterparty_id == other_id
    assert sent.correction_pending is False
    assert _sent_party(db, kp_id) == other_id


def test_new_code_on_approval_with_contract_writes_card_without_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    current = _composition_hash(service, kp_id)
    _stamp_approval(db, kp_id, snapshot=current)
    client_id = int(seeded["client"]["id"])

    def active(_self, counterparty_id: int):
        return {
            "counterparty_id": int(counterparty_id),
            "status": "нет",
            "number": "1034/11/26",
        }

    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        active,
    )

    details = service.create_and_bind_counterparty(
        kp_id,
        name="МЭКОС ООО",
        code_1c="00-00003495",
        inn="3528264720",
        kpp="201501001",
        user=ADMIN,
    )

    assert details.customer_name == "МЭКОС ООО"
    assert details.customer_inn == "3528264720"
    assert details.customer_kpp == "201501001"
    assert details.correction_pending is True
    assert _exchange_files(tmp_path) == []
    assert _sent_party(db, kp_id) == client_id
    row = CounterpartiesRepository(db_path=db).get_by_code_1c("00-00003495")
    assert row is not None
    assert row["source"] == "manual"

    sent = service.export_invoice_correction(kp_id, user=ADMIN)

    files = _delta_files(tmp_path, kp_id)
    assert len(files) == 1
    payload = json.loads(files[0].read_text(encoding="utf-8"))
    assert payload["Клиент"] == "МЭКОС ООО"
    assert payload["Контрагент"]["ИНН"] == "3528264720"
    assert payload["Контрагент"]["КПП"] == "201501001"
    assert payload["НомерДоговора"] == "1034/11/26"
    assert payload["Номер_ЗК"] == _ORDER_NUMBER
    assert sent.correction_pending is False
    assert _sent_party(db, kp_id) == details.counterparty_id


def test_archive_name_without_code_unbinds_and_writes_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)
    before = _count_counterparties(db)

    details = service.create_and_bind_counterparty(
        kp_id,
        name="НОВОЕ ЮРЛИЦО ООО",
        code_1c="",
        inn="7709999999",
        kpp="770901001",
        user=ADMIN,
    )

    assert details.customer_name == "НОВОЕ ЮРЛИЦО ООО"
    assert details.counterparty_id is None
    assert details.customer_inn is None
    assert details.customer_kpp is None
    assert details.status == "в архиве"
    assert details.invoice_export_block == MSG_NEED_COUNTERPARTY
    assert _snapshot(db, kp_id) == ("НОВОЕ ЮРЛИЦО ООО", None, None, None)
    with sqlite3.connect(db) as conn:
        raw_id = conn.execute(
            "SELECT counterparty_id FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    assert raw_id == (None,)
    assert _count_counterparties(db) == before
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []

    with pytest.raises(ArchiveValidationError) as caught:
        service.export_invoice(kp_id, user=ADMIN, warehouse=_WAREHOUSE)
    assert str(caught.value) == MSG_NEED_COUNTERPARTY
    assert _exchange_files(tmp_path) == []


def test_archive_name_without_code_then_first_bind_with_code(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    service = _service(db, tmp_path)

    service.create_and_bind_counterparty(
        kp_id, name="НОВОЕ ЮРЛИЦО ООО", code_1c="", user=ADMIN
    )
    details = service.create_and_bind_counterparty(
        kp_id,
        name="МЭКОС ООО",
        code_1c="00-00003495",
        inn="3528264720",
        kpp="201501001",
        user=ADMIN,
    )

    row = CounterpartiesRepository(db_path=db).get_by_code_1c("00-00003495")
    assert row is not None
    assert details.counterparty_id == row["id"]
    assert details.customer_name == "МЭКОС ООО"
    assert details.customer_inn == "3528264720"
    assert details.customer_kpp == "201501001"
    assert details.invoice_export_block == MSG_NO_CONTRACT
    assert _snapshot(db, kp_id) == (
        "МЭКОС ООО",
        row["id"],
        "3528264720",
        "201501001",
    )


def test_archive_empty_name_without_code_keeps_the_card(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)
    before = _count_counterparties(db)

    with pytest.raises(ArchiveValidationError, match="обязательны"):
        service.create_and_bind_counterparty(
            kp_id, name="  ", code_1c="", user=ADMIN
        )

    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )
    assert _count_counterparties(db) == before
    assert _exchange_files(tmp_path) == []


def test_approval_name_without_code_keeps_the_card(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db, service, kp_id, seeded = _approval_case(tmp_path, monkeypatch)
    client_id = int(seeded["client"]["id"])
    before = _count_counterparties(db)

    with pytest.raises(ArchiveValidationError, match="обязательны"):
        service.create_and_bind_counterparty(
            kp_id, name="НОВОЕ ЮРЛИЦО ООО", code_1c="", user=ADMIN
        )

    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )
    assert _count_counterparties(db) == before
    assert _sent_party(db, kp_id) is None
    assert _exchange_files(tmp_path) == []


def test_archive_same_name_without_code_is_noop(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)
    before = _snapshot(db, kp_id)
    details_before = service.get_details(kp_id, user=ADMIN)

    details = service.create_and_bind_counterparty(
        kp_id, name="  СТАРОЕ ИМЯ  ", code_1c="", user=ADMIN
    )

    assert details.customer_name == "СТАРОЕ ИМЯ"
    assert details.counterparty_id == client_id
    assert details.customer_inn == "7701000001"
    assert details.customer_kpp == "770101001"
    assert details.invoice_export_block == details_before.invoice_export_block
    assert details.invoice_export_block != MSG_NEED_COUNTERPARTY
    assert _snapshot(db, kp_id) == before
    assert _exchange_files(tmp_path) == []


def test_unbind_write_keeps_bind_when_status_left_archive(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE kp_meta SET status = ? WHERE kp_id = ?",
            ("на согласовании", kp_id),
        )
        conn.commit()

    written = unbind_kp_counterparty(
        kp_id, customer_name="НОВОЕ ЮРЛИЦО ООО", db_path=db
    )

    assert written is False
    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )


def test_unbind_write_keeps_card_when_bind_already_null(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    with sqlite3.connect(db) as conn:
        conn.execute(
            """
            UPDATE KP_offers
            SET counterparty_id = NULL, customer_inn = NULL, customer_kpp = NULL
            WHERE kp_id = ?
            """,
            (kp_id,),
        )
        conn.commit()

    written = unbind_kp_counterparty(
        kp_id, customer_name="НОВОЕ ЮРЛИЦО ООО", db_path=db
    )

    assert written is False
    assert _snapshot(db, kp_id) == ("СТАРОЕ ИМЯ", None, None, None)


def test_stale_archive_read_does_not_unbind_after_status_change(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)
    service = _service(db, tmp_path)
    stale = service.repository.get_by_id(kp_id)
    assert stale is not None
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE kp_meta SET status = ? WHERE kp_id = ?",
            ("на согласовании", kp_id),
        )
        conn.commit()
    monkeypatch.setattr(
        service, "_offer_for_party_swap", lambda *_args, **_kwargs: stale
    )

    with pytest.raises(ArchiveValidationError) as caught:
        service.create_and_bind_counterparty(
            kp_id, name="НОВОЕ ЮРЛИЦО ООО", code_1c="", user=ADMIN
        )

    assert "не найдено" not in str(caught.value).lower()
    assert str(caught.value) in {
        MSG_BIND_ONLY_ARCHIVE,
        "Наименование и код 1С обязательны",
    }
    assert not isinstance(caught.value, ArchiveNotFoundError)
    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )
    assert _exchange_files(tmp_path) == []


def test_stale_archive_read_does_not_unbind_when_bind_already_null(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    service = _service(db, tmp_path)
    stale = service.repository.get_by_id(kp_id)
    assert stale is not None
    with sqlite3.connect(db) as conn:
        conn.execute(
            """
            UPDATE KP_offers
            SET counterparty_id = NULL, customer_inn = NULL, customer_kpp = NULL
            WHERE kp_id = ?
            """,
            (kp_id,),
        )
        conn.commit()
    monkeypatch.setattr(
        service, "_offer_for_party_swap", lambda *_args, **_kwargs: stale
    )

    with pytest.raises(ArchiveValidationError) as caught:
        service.create_and_bind_counterparty(
            kp_id, name="НОВОЕ ЮРЛИЦО ООО", code_1c="", user=ADMIN
        )

    assert "не найдено" not in str(caught.value).lower()
    assert _snapshot(db, kp_id) == ("СТАРОЕ ИМЯ", None, None, None)
    assert _exchange_files(tmp_path) == []


def _directory_row(db: str, code_1c: str) -> dict:
    row = CounterpartiesRepository(db_path=db).get_by_code_1c(code_1c)
    assert row is not None
    return row


def test_archive_repair_broken_directory_name_without_contract(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    gefest_id = int(seeded["client"]["id"])
    broken = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="2926011099",
        inn="2926011099",
        kpp=None,
        is_client=True,
        source="manual",
    )
    kp_id = _save_swap_kp(
        db,
        counterparty_id=int(broken["id"]),
        customer_name="2926011099",
        customer_inn="2926011099",
        customer_kpp="",
    )
    with sqlite3.connect(db) as conn:
        conn.execute(
            "UPDATE KP_offers SET customer_kpp = NULL WHERE kp_id = ?",
            (kp_id,),
        )
        conn.commit()
    service = _service(db, tmp_path)
    sent_before = _sent_party(db, kp_id)

    details = service.create_and_bind_counterparty(
        kp_id,
        name="ДОРОЖНЫЙ АРСЕНАЛ ООО",
        code_1c="00-00003532",
        inn="2926011099",
        kpp="290101001",
        user=ADMIN,
    )

    repaired = _directory_row(db, "00-00003532")
    assert repaired["name"] == "ДОРОЖНЫЙ АРСЕНАЛ ООО"
    assert repaired["name_normalized"] == "дорожный арсенал ооо"
    assert repaired["inn"] == "2926011099"
    assert repaired["kpp"] == "290101001"
    assert details.counterparty_id == broken["id"]
    assert details.customer_name == "ДОРОЖНЫЙ АРСЕНАЛ ООО"
    assert details.customer_inn == "2926011099"
    assert _snapshot(db, kp_id)[0] == "ДОРОЖНЫЙ АРСЕНАЛ ООО"
    assert _sent_party(db, kp_id) == sent_before
    assert _exchange_files(tmp_path) == []
    assert gefest_id != broken["id"]


def test_archive_repair_rewrites_snapshot_when_directory_name_already_legal(
    tmp_path: Path,
) -> None:
    db = fx.make_iso_db(tmp_path)
    _seed_clients(db)
    party = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="ДОРОЖНЫЙ АРСЕНАЛ ООО",
        inn="2926011099",
        kpp="290101001",
        is_client=True,
        source="manual",
    )
    kp_id = _save_swap_kp(
        db,
        counterparty_id=int(party["id"]),
        customer_name="2926011099",
        customer_inn="2926011099",
        customer_kpp="290101001",
    )
    service = _service(db, tmp_path)

    details = service.create_and_bind_counterparty(
        kp_id,
        name="ДОРОЖНЫЙ АРСЕНАЛ ООО",
        code_1c="00-00003532",
        user=ADMIN,
    )

    assert details.customer_name == "ДОРОЖНЫЙ АРСЕНАЛ ООО"
    assert _snapshot(db, kp_id) == (
        "ДОРОЖНЫЙ АРСЕНАЛ ООО",
        party["id"],
        "2926011099",
        "290101001",
    )
    assert _directory_row(db, "00-00003532")["name"] == "ДОРОЖНЫЙ АРСЕНАЛ ООО"
    assert _exchange_files(tmp_path) == []


@pytest.mark.parametrize(
    "name",
    ("0Б-000001", "TU-000014", "UZ-000028", "УТ-00000001"),
)
def test_archive_rename_rejects_leaked_1c_code_as_name(
    tmp_path: Path, name: str
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    service = _service(db, tmp_path)

    with pytest.raises(ArchiveValidationError, match="юридическое наименование"):
        service.create_and_bind_counterparty(
            kp_id, name=name, code_1c="", user=ADMIN
        )

    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"
    assert _snapshot(db, kp_id)[1] == seeded["client"]["id"]


def test_same_code_does_not_overwrite_normal_directory_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(
        db,
        counterparty_id=client_id,
        customer_name="РОМАШКА ООО",
    )
    service = _service(db, tmp_path)

    details = service.create_and_bind_counterparty(
        kp_id,
        name="ДРУГОЕ ЮРЛИЦО ООО",
        code_1c="00-client",
        user=ADMIN,
    )

    assert _directory_row(db, "00-client")["name"] == "РОМАШКА ООО"
    assert details.customer_name == "РОМАШКА ООО"
    assert _snapshot(db, kp_id)[0] == "РОМАШКА ООО"


def test_swap_patch_refuses_broken_directory_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    broken = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="2926011099",
        inn="2926011099",
        is_client=True,
        source="manual",
    )
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    service = _service(db, tmp_path)

    with pytest.raises(ArchiveValidationError, match="юридическое наименование"):
        service.bind_counterparty(kp_id, int(broken["id"]), user=ADMIN)

    assert _snapshot(db, kp_id)[1] == seeded["client"]["id"]
    assert _snapshot(db, kp_id)[0] == "СТАРОЕ ИМЯ"


def _http_archive_client(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> tuple[CsrfAwareTestClient, str, dict[str, str]]:
    db = fx.make_iso_db(tmp_path)
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("PLITA_DB_PATH", db)
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "admin",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    cookie = {
        "app_session": create_session_token(
            {"id": 1, "username": "admin", "role": "admin"},
            ttl_seconds=300,
        )
    }
    return CsrfAwareTestClient(create_app()), db, cookie


def test_post_inn_as_name_is_422_and_inserts_no_directory_row(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client, db, cookie = _http_archive_client(tmp_path, monkeypatch)
    seeded = _seed_clients(db)
    kp_id = _save_swap_kp(db, counterparty_id=int(seeded["client"]["id"]))
    before = _count_counterparties(db)

    for name in ("2926011099", "  2926011099  "):
        response = client.post(
            f"/api/v1/commercial/archive/{kp_id}/counterparty",
            json={"name": name, "code_1c": "00-NEW-INN-NAME"},
            cookies=cookie,
        )
        assert response.status_code == 422

    assert _count_counterparties(db) == before
    assert CounterpartiesRepository(db_path=db).get_by_code_1c("00-NEW-INN-NAME") is None
    assert _snapshot(db, kp_id)[1] == seeded["client"]["id"]


def test_archive_post_inn_name_without_code_keeps_bind(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client, db, cookie = _http_archive_client(tmp_path, monkeypatch)
    seeded = _seed_clients(db)
    client_id = int(seeded["client"]["id"])
    kp_id = _save_swap_kp(db, counterparty_id=client_id)

    response = client.post(
        f"/api/v1/commercial/archive/{kp_id}/counterparty",
        json={"name": "2926011099", "code_1c": ""},
        cookies=cookie,
    )

    assert response.status_code == 422
    assert _snapshot(db, kp_id) == (
        "СТАРОЕ ИМЯ",
        client_id,
        "7701000001",
        "770101001",
    )

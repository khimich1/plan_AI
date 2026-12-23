"""CTR-006: валидация counterparty_id на create/save и снапшот из справочника."""

from __future__ import annotations

import sqlite3
from pathlib import Path
from typing import Any

import pytest

from app.repositories.counterparties_repository import CounterpartiesRepository
from app.repositories.kp_repository import KpRepository
from app.schemas.offers import CreateOfferRequest, OfferOrderItem
from app.services.commercial_workflow_service import CommercialWorkflowService
from app.services.counterparties_service import (
    CounterpartyValidationError,
)
from app.services.offers_service import OffersService
from tests.helpers import kp_db_fixtures as fx
from tests.helpers.production_api_fixtures import VALID_APP_SECRET_KEY, session_cookie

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
_USER = {"id": 1, "role": "admin"}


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
    supplier = repo.insert(
        code_1c="00-sup",
        name="ПОСТАВЩИК ООО",
        inn="9900000000",
        is_client=False,
        source="import",
    )
    inactive = repo.insert(
        code_1c="00-off",
        name="АРХИВ ООО",
        inn="8800000000",
        is_client=True,
        is_active=False,
        source="import",
    )
    return {"client": client, "supplier": supplier, "inactive": inactive}


def _payload(**overrides: Any) -> CreateOfferRequest:
    data = {
        "creation_date": "01.01.2026",
        "customer_name": "Имя из формы",
        "manager_name": "Иванов",
        "order_data": [OfferOrderItem.model_validate(_ORDER[0])],
        "save_mode": "archive",
    }
    data.update(overrides)
    return CreateOfferRequest.model_validate(data)


def test_create_offer_request_allows_missing_counterparty_id() -> None:
    payload = _payload()
    assert payload.counterparty_id is None
    assert payload.customer_name == "Имя из формы"


def test_create_offer_archive_without_id_keeps_form_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    created = service.create_offer(_payload(), user=_USER)
    kp_id = int(created["kp_id"])
    with sqlite3.connect(db) as conn:
        row = conn.execute(
            "SELECT customer_name, counterparty_id, customer_inn, customer_kpp, "
            "(SELECT status FROM kp_meta WHERE kp_id = KP_offers.kp_id) "
            "FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    assert row[0] == "Имя из формы"
    assert row[1] is None
    assert row[2] is None
    assert row[3] is None
    assert row[4] == "в архиве"


def test_create_offer_work_without_id_raises(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match="не найден"):
        service.create_offer(_payload(save_mode="work"), user=_USER)


def test_create_offer_snapshots_name_from_directory_not_form(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    created = service.create_offer(
        _payload(counterparty_id=int(seeded["client"]["id"])),
        user=_USER,
    )
    kp_id = int(created["kp_id"])
    with sqlite3.connect(db) as conn:
        row = conn.execute(
            "SELECT customer_name, counterparty_id, customer_inn, customer_kpp "
            "FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    assert row[0] == "РОМАШКА ООО"
    assert row[1] == seeded["client"]["id"]
    assert row[2] == "7701000001"
    assert row[3] == "770101001"


@pytest.mark.parametrize(
    ("seed_key", "needle"),
    [
        ("supplier", "не отмечен как клиент"),
        ("inactive", "не найден"),
    ],
)
def test_create_offer_rejects_non_client_and_inactive(
    tmp_path: Path, seed_key: str, needle: str
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match=needle):
        service.create_offer(
            _payload(counterparty_id=int(seeded[seed_key]["id"])),
            user=_USER,
        )


def test_create_offer_rejects_missing_id(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    _seed_clients(db)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match="не найден"):
        service.create_offer(_payload(counterparty_id=999999), user=_USER)


def test_post_offers_without_counterparty_id_is_422(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.core.settings import get_settings
    from app.main import create_app
    from tests.helpers.auth_fixtures import patch_auth_users
    from tests.helpers.csrf import CsrfAwareTestClient

    db = fx.make_iso_db(tmp_path)
    monkeypatch.setenv("APP_SECRET_KEY", VALID_APP_SECRET_KEY)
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
                "session_version": 0,
                "created_at": "2026-01-01 00:00:00",
            }
        ],
    )
    client = CsrfAwareTestClient(create_app())
    response = client.post(
        "/api/v1/offers",
        json={
            "creation_date": "01.01.2026",
            "customer_name": "Имя",
            "manager_name": "Иванов",
            "order_data": _ORDER,
        },
        cookies=session_cookie(1, "admin", "admin"),
    )
    assert response.status_code == 422
    assert "не найден" in str(response.json()["detail"])

    archive = client.post(
        "/api/v1/offers",
        json={
            "creation_date": "01.01.2026",
            "customer_name": "ИП Петров",
            "manager_name": "Иванов",
            "save_mode": "archive",
            "order_data": _ORDER,
        },
        cookies=session_cookie(1, "admin", "admin"),
    )
    assert archive.status_code == 200
    kp_id = int(archive.json()["kp_id"])
    with sqlite3.connect(db) as conn:
        row = conn.execute(
            "SELECT customer_name, counterparty_id FROM KP_offers WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()
    assert row[0] == "ИП Петров"
    assert row[1] is None


def _draft(metadata: dict[str, Any]) -> dict[str, Any]:
    return {
        "draft_id": "draft-cp",
        "order": {},
        "optimization": {},
        "order_data": [
            {
                "name": "ПБ 78-12-8п",
                "qty": 1,
                "length_m": 7.8,
                "width_m": 1.2,
                "unit_price": 1000.0,
                "concrete_grade": "М500",
            }
        ],
        "metadata": metadata,
        "saved_offer": metadata.get("saved_offer"),
    }


def _patch_save(workflow: CommercialWorkflowService, monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> dict:
    fake_xlsx = tmp_path / "kp.xlsx"
    fake_xlsx.write_bytes(b"xlsx")
    captured: dict[str, Any] = {"create": [], "update": []}
    monkeypatch.setattr(
        workflow,
        "generate_files",
        lambda *a, **k: [{"kind": "xlsx", "filename": fake_xlsx.name}],
    )
    monkeypatch.setattr(workflow.export_service, "resolve_generated_file", lambda filename: fake_xlsx)
    monkeypatch.setattr(workflow.draft_store, "update_metadata", lambda *a, **k: None)
    monkeypatch.setattr(
        workflow.calculation_service,
        "compute_totals_from_metadata",
        lambda *a, **k: {"total_with_vat": 0},
    )
    monkeypatch.setattr(
        workflow.export_service,
        "build_offer_identity_payload",
        lambda *args, **kwargs: {
            "offer_number": "1",
            "offer_date": "01.01.2026",
            "file_stem": "kp_1",
        },
    )

    def fake_create(**kwargs: Any) -> int:
        captured["create"].append(kwargs)
        return 10

    def fake_update(kp_id: int, order_data: list, **kwargs: Any) -> int:
        captured["update"].append({"kp_id": kp_id, **kwargs})
        return kp_id

    monkeypatch.setattr(workflow.kp_repository, "save_offer", fake_create)
    monkeypatch.setattr(workflow.kp_repository, "update_offer_from_order_data", fake_update)
    return captured


def test_draft_save_create_without_id_uses_typed_name(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft({"client_name": "Имя из формы", "manager_name": "Иванов"})
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)

    result = workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert result["saved_offer"]["kp_id"] == 10
    assert captured["create"][0]["customer_name"] == "Имя из формы"
    assert captured["create"][0]["counterparty_id"] is None
    assert captured["create"][0]["customer_inn"] is None
    assert captured["create"][0]["customer_kpp"] is None


def test_draft_save_create_empty_name_raises(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft({"client_name": "   ", "manager_name": "Иванов"})
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(ValueError, match="Укажите имя клиента"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")


def test_draft_save_create_with_id_snapshots_directory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "Имя из формы",
            "manager_name": "Иванов",
            "counterparty_id": int(seeded["client"]["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    result = workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert result["saved_offer"]["kp_id"] == 10
    created = captured["create"][0]
    assert created["customer_name"] == "РОМАШКА ООО"
    assert created["counterparty_id"] == seeded["client"]["id"]
    assert created["customer_inn"] == "7701000001"
    assert created["customer_kpp"] == "770101001"


@pytest.mark.parametrize(
    ("seed_key", "needle"),
    [
        ("supplier", "не отмечен как клиент"),
        ("inactive", "не найден"),
    ],
)
def test_draft_save_create_rejects_non_client_and_inactive(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, seed_key: str, needle: str
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "Имя из формы",
            "manager_name": "Иванов",
            "counterparty_id": int(seeded[seed_key]["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(CounterpartyValidationError, match=needle):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")


def test_draft_save_archive_update_skips_counterparty(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "Старый клиент",
            "manager_name": "Иванов",
            "resume_kp_id": 55,
            "saved_offer": {"kp_id": 55, "status": "в архиве"},
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    workflow.save_offer("draft-cp", status="в работе", save_mode="archive")
    assert captured["create"] == []
    assert captured["update"][0]["kp_id"] == 55
    assert "counterparty_id" not in captured["update"][0]


def _count_counterparties(db: str) -> int:
    with sqlite3.connect(db) as conn:
        row = conn.execute("SELECT COUNT(*) FROM counterparties").fetchone()
    assert row is not None
    return int(row[0])


def test_draft_save_archive_without_id_writes_card_name_and_inn(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    CounterpartiesRepository(db_path=db).insert(
        code_1c="00-bystander",
        name="ПОСТОРОННИЙ ООО",
        inn="7703000003",
        is_client=True,
        source="import",
    )
    before = _count_counterparties(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "ИП Секлюцкий",
            "client_inn": "5904111223",
            "manager_name": "Иванов",
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)

    result = workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")

    assert result["saved_offer"]["kp_id"] == 10
    created = captured["create"][0]
    assert created["customer_name"] == "ИП Секлюцкий"
    assert created["customer_inn"] == "5904111223"
    assert created["counterparty_id"] is None
    assert created["customer_kpp"] is None
    assert _count_counterparties(db) == before


def test_draft_save_work_without_id_rejects_even_when_card_inn_present(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    before = _count_counterparties(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "ИП Секлюцкий",
            "client_inn": "5904111223",
            "manager_name": "Иванов",
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)

    with pytest.raises(CounterpartyValidationError, match="не найден"):
        workflow.save_offer("draft-cp", status="в работе", save_mode="database")

    assert captured["create"] == []
    assert _count_counterparties(db) == before


def test_draft_save_writes_directory_name_not_card_override(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    before = _count_counterparties(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "ООО Никольский",
            "client_inn": "5905123456",
            "manager_name": "Иванов",
            "counterparty_id": int(seeded["client"]["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)

    workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")

    created = captured["create"][0]
    assert created["customer_name"] == "РОМАШКА ООО"
    assert created["counterparty_id"] == seeded["client"]["id"]
    assert created["customer_inn"] == "5905123456"
    assert created["customer_kpp"] == "770101001"
    assert _count_counterparties(db) == before


def _patch_meta_updates(
    workflow: CommercialWorkflowService, monkeypatch: pytest.MonkeyPatch, draft: dict[str, Any]
) -> None:
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)

    def fake_update(draft_id: str, **kwargs: Any) -> None:
        del draft_id
        draft["metadata"].update(kwargs)

    monkeypatch.setattr(workflow.draft_store, "update_metadata", fake_update)
    monkeypatch.setattr(workflow, "_persist_wizard_step", lambda *a, **k: None)
    monkeypatch.setattr(workflow.draft_lifecycle, "get_draft_details", lambda _id: draft)


def test_update_draft_meta_stores_card_inn_and_later_edits_keep_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    before = _count_counterparties(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    workflow.update_draft_meta(
        "draft-cp",
        client_name="ИП Секлюцкий",
        client_inn="5904111223",
    )
    assert draft["metadata"]["client_name"] == "ИП Секлюцкий"
    assert draft["metadata"]["client_inn"] == "5904111223"
    assert draft["metadata"]["counterparty_id"] is None

    workflow.update_draft_meta("draft-cp", discount_percent=5, logistics_cost=12.0)
    assert draft["metadata"]["client_inn"] == "5904111223"
    assert draft["metadata"]["client_name"] == "ИП Секлюцкий"
    assert draft["metadata"]["discount_percent"] == 5.0
    assert draft["metadata"]["logistics_cost"] == 12.0
    assert _count_counterparties(db) == before


def test_update_draft_meta_free_name_clears_card_inn(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft(
        {
            "client_name": "ИП Секлюцкий",
            "client_inn": "5904111223",
            "manager_name": "Иванов",
        }
    )
    _patch_meta_updates(workflow, monkeypatch, draft)

    workflow.update_draft_meta("draft-cp", client_name="Имя с клавиатуры", client_inn=None)

    assert draft["metadata"]["client_name"] == "Имя с клавиатуры"
    assert draft["metadata"]["counterparty_id"] is None
    assert draft["metadata"]["client_inn"] is None


def test_update_draft_meta_with_id_copies_directory_name_and_keeps_card_inn(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    before = _count_counterparties(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    workflow.update_draft_meta(
        "draft-cp",
        client_name="ООО Никольский",
        client_inn="5905123456",
        counterparty_id=int(seeded["client"]["id"]),
    )

    assert draft["metadata"]["client_name"] == "РОМАШКА ООО"
    assert draft["metadata"]["counterparty_id"] == seeded["client"]["id"]
    assert draft["metadata"]["client_inn"] == "5905123456"
    assert _count_counterparties(db) == before


def test_update_draft_meta_validates_when_id_passed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    seeded = _seed_clients(db)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft({"client_name": "", "manager_name": ""})
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    updates: dict[str, Any] = {}

    def fake_update(draft_id: str, **kwargs: Any) -> None:
        updates.update(kwargs)
        draft["metadata"].update(kwargs)

    monkeypatch.setattr(workflow.draft_store, "update_metadata", fake_update)
    monkeypatch.setattr(workflow, "_persist_wizard_step", lambda *a, **k: None)
    monkeypatch.setattr(workflow.draft_lifecycle, "get_draft_details", lambda _id: draft)

    with pytest.raises(CounterpartyValidationError, match="не найден"):
        workflow.update_draft_meta("draft-cp", counterparty_id=999999)

    workflow.update_draft_meta("draft-cp", counterparty_id=int(seeded["client"]["id"]))
    assert updates["counterparty_id"] == seeded["client"]["id"]
    assert updates["client_name"] == "РОМАШКА ООО"

    updates.clear()
    workflow.update_draft_meta("draft-cp", client_name="пока без привязки")
    assert updates["client_name"] == "пока без привязки"
    assert updates["counterparty_id"] is None


def test_create_offer_archive_rejects_inn_as_customer_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match="юридическое наименование"):
        service.create_offer(_payload(customer_name="2926011099"), user=_USER)
    with sqlite3.connect(db) as conn:
        count = conn.execute("SELECT COUNT(*) FROM KP_offers").fetchone()
    assert count is not None
    assert int(count[0]) == 0


def test_create_offer_rejects_broken_directory_name(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    broken = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="2926011099",
        inn="2926011099",
        is_client=True,
        source="import",
    )
    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match="ИНН или код 1С"):
        service.create_offer(
            _payload(counterparty_id=int(broken["id"])),
            user=_USER,
        )


def test_draft_meta_and_save_reject_inn_as_client_name(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.schemas.commercial import CommercialDraftMetaUpdateRequest

    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    with pytest.raises(ValueError, match="юридическое наименование"):
        CommercialDraftMetaUpdateRequest.model_validate({"client_name": "2926011099"})
    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.update_draft_meta("draft-cp", client_name="  2926011099  ")

    draft["metadata"]["client_name"] = "2926011099"
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"] == []


def test_draft_save_create_rejects_broken_directory_snapshot(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    broken = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="2926011099",
        inn="2926011099",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "2926011099",
            "manager_name": "Иванов",
            "counterparty_id": int(broken["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"] == []


def test_constructor_update_rejects_rewriting_legal_name_to_inn(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "2926011099",
            "manager_name": "Иванов",
            "resume_kp_id": 55,
            "saved_offer": {"kp_id": 55, "status": "в архиве"},
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    monkeypatch.setattr(
        workflow.kp_repository,
        "get_offer",
        lambda _kp_id: {"customer_name": "РОМАШКА ООО"},
    )
    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["update"] == []


def test_constructor_update_keeps_already_broken_snapshot(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "2926011099",
            "manager_name": "Иванов",
            "resume_kp_id": 376,
            "saved_offer": {"kp_id": 376, "status": "в архиве"},
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    monkeypatch.setattr(
        workflow.kp_repository,
        "get_offer",
        lambda _kp_id: {"customer_name": "2926011099"},
    )
    workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["update"][0]["customer_name"] == "2926011099"


_LEAKED_DIRECTORY_CODES = (
    "0Б-000001",
    "TU-000014",
    "UZ-000028",
    "УТ-00000001",
)


@pytest.mark.parametrize("code", _LEAKED_DIRECTORY_CODES)
def test_wizard_save_and_create_offer_reject_leaked_1c_codes_as_name(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, code: str
) -> None:
    db = fx.make_iso_db(tmp_path)
    CounterpartiesRepository(db_path=db).insert(
        code_1c=code,
        name="АВАНГАРД ООО",
        inn="7701000099",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft({"client_name": code, "manager_name": "Иванов"})
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"] == []

    service = OffersService(kp_repository=KpRepository(db_path=db))
    with pytest.raises(CounterpartyValidationError, match="юридическое наименование"):
        service.create_offer(_payload(customer_name=code), user=_USER)


def test_wizard_saves_azk212_from_directory_row(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    azk = CounterpartiesRepository(db_path=db).insert(
        code_1c="БП0000193",
        name="АЗК212",
        inn=None,
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    workflow.update_draft_meta(
        "draft-cp",
        client_name="АЗК212",
        counterparty_id=int(azk["id"]),
    )
    assert draft["metadata"]["client_name"] == "АЗК212"
    assert draft["metadata"]["counterparty_id"] == azk["id"]

    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"][0]["customer_name"] == "АЗК212"
    assert captured["create"][0]["counterparty_id"] == azk["id"]


def test_update_draft_meta_refuses_broken_directory_when_name_and_id_sent_together(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    broken = CounterpartiesRepository(db_path=db).insert(
        code_1c="00-00003532",
        name="2926011099",
        inn="2926011099",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.update_draft_meta(
            "draft-cp",
            client_name="ДОРОЖНЫЙ АРСЕНАЛ ООО",
            counterparty_id=int(broken["id"]),
        )
    assert draft["metadata"].get("counterparty_id") in (None, "")


def test_save_offer_writes_directory_name_not_free_text_override(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    azk = CounterpartiesRepository(db_path=db).insert(
        code_1c="БП0000193",
        name="АЗК212",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "ПОДМЕНА ИМЕНИ",
            "manager_name": "Иванов",
            "counterparty_id": int(azk["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"][0]["customer_name"] == "АЗК212"


def test_save_offer_refuses_directory_name_that_is_another_1c_code(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    repo = CounterpartiesRepository(db_path=db)
    repo.insert(
        code_1c="0Б-000001",
        name="АВАНГАРД ООО",
        inn="4401180220",
        is_client=True,
        source="import",
    )
    poisoned = repo.insert(
        code_1c="00-00009999",
        name="0Б-000001",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    captured = _patch_save(workflow, monkeypatch, tmp_path)
    draft = _draft(
        {
            "client_name": "0Б-000001",
            "manager_name": "Иванов",
            "counterparty_id": int(poisoned["id"]),
        }
    )
    monkeypatch.setattr(workflow, "_load_draft_or_raise", lambda _id: draft)
    with pytest.raises(ValueError, match="ИНН или код 1С"):
        workflow.save_offer("draft-cp", status="в архиве", save_mode="archive")
    assert captured["create"] == []


def test_draft_meta_rejects_existing_directory_code_as_free_text_name(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    db = fx.make_iso_db(tmp_path)
    CounterpartiesRepository(db_path=db).insert(
        code_1c="00-client",
        name="РОМАШКА ООО",
        inn="7701000001",
        is_client=True,
        source="import",
    )
    workflow = CommercialWorkflowService()
    workflow.kp_repository = KpRepository(db_path=db)
    draft = _draft({"client_name": "", "manager_name": "Иванов"})
    _patch_meta_updates(workflow, monkeypatch, draft)

    with pytest.raises(ValueError, match="юридическое наименование"):
        workflow.update_draft_meta("draft-cp", client_name="00-CLIENT")

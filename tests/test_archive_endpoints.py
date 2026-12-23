from __future__ import annotations

from datetime import date
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from fastapi.testclient import TestClient

from tests.helpers.csrf import CsrfAwareTestClient

from app.api.v1.endpoints.archive import get_promise_service
from app.dependencies.services import get_archive_service, get_supply_contract_service
from app.core.settings import get_settings
from app.main import create_app
from app.repositories.auth_repository import AuthRepository
from tests.helpers.auth_fixtures import patch_auth_users
from app.schemas.archive import (
    ArchiveOfferDetails,
    ArchiveOfferFinance,
    ArchiveOfferListItem,
    ArchiveSearchResponse,
    KpReadinessPositionItem,
    KpReadinessPositionsResponse,
    KpReadinessStep,
    KpReadinessStepState,
    KpReadinessSummary,
)
from app.schemas.sgp import SgpProgress
from app.security.session import create_session_token

TESTER_USER = {
    "id": 1,
    "username": "tester",
    "role": "admin",
    "manager_id": None,
    "is_active": 1,
    "created_at": "2026-01-01 00:00:00",
    "session_version": 0,
}


@pytest.fixture()
def fake_service() -> MagicMock:
    return MagicMock()


@pytest.fixture()
def fake_promise_service() -> MagicMock:
    return MagicMock()


@pytest.fixture()
def fake_supply_service() -> MagicMock:
    return MagicMock()


@pytest.fixture()
def client(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
    fake_supply_service: MagicMock,
) -> TestClient:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "tester",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: fake_service
    app.dependency_overrides[get_promise_service] = lambda: fake_promise_service
    app.dependency_overrides[get_supply_contract_service] = lambda: fake_supply_service
    return CsrfAwareTestClient(app)


@pytest.fixture()
def auth_cookie() -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": 1, "username": "tester", "role": "admin"},
            ttl_seconds=300,
        ),
    }


def _fake_details(
    kp_id: int = 42,
    status: str = "в архиве",
    *,
    finance: ArchiveOfferFinance | None = None,
    logistics_cost: float = 0.0,
    total_cargo_weight_kg: float = 0.0,
    delivery_service_total_rub: float = 0.0,
    **extra: object,
) -> ArchiveOfferDetails:
    return ArchiveOfferDetails(
        kp_id=kp_id,
        creation_date="01.03.2026",
        customer_name="ООО Тест",
        manager_name="Иван Иванов",
        status=status,
        execution_terms=None,
        delivery_conditions=None,
        payment_conditions=None,
        finance=finance
        or ArchiveOfferFinance(
            subtotal=1000, vat_amount=220, total_amount=1220, discount_percent=5
        ),
        logistics_cost=logistics_cost,
        total_cargo_weight_kg=total_cargo_weight_kg,
        delivery_service_total_rub=delivery_service_total_rub,
        plates=[],
        completion_percentage=None,
        **extra,  # type: ignore[arg-type]
    )


def test_list_on_approval_section_is_accepted(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.list_offers.return_value = [
        ArchiveOfferListItem(
            kp_id=7,
            creation_date="01.03.2026",
            customer_name="ООО Тест",
            manager_name="Иван",
            discount_percent=0,
            subtotal=1,
            vat_amount=1,
            total_amount=1,
            status="на согласовании",
        )
    ]

    response = client.get(
        "/api/v1/commercial/archive?section=on_approval",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.json()[0]["status"] == "на согласовании"
    fake_service.list_offers.assert_called_once_with(
        "on_approval",
        product_type="all",
        user=TESTER_USER,
    )


def test_list_requires_auth(client: TestClient) -> None:
    response = client.get("/api/v1/commercial/archive?section=archived")
    assert response.status_code == 401


def test_list_returns_items(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.list_offers.return_value = [
        ArchiveOfferListItem(
            kp_id=42,
            creation_date="01.03.2026",
            customer_name="ООО Тест",
            manager_name="Иван",
            discount_percent=5.0,
            subtotal=1000,
            vat_amount=220,
            total_amount=1220,
            status="в архиве",
        )
    ]

    response = client.get(
        "/api/v1/commercial/archive?section=archived",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert len(payload) == 1
    assert payload[0]["kp_id"] == 42
    fake_service.list_offers.assert_called_once_with(
        "archived",
        product_type="all",
        user=TESTER_USER,
    )


def test_list_returns_product_types_for_mixed_badges(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    """MNA-602 / Q3: archive list JSON includes product_types for multi badges."""
    assert "product_types" in ArchiveOfferListItem.model_fields, (
        "ArchiveOfferListItem.product_types missing (MNA-602)"
    )
    fake_service.list_offers.return_value = [
        ArchiveOfferListItem(
            kp_id=42,
            creation_date="01.03.2026",
            customer_name="ООО Тест",
            manager_name="Иван",
            discount_percent=5.0,
            subtotal=1000,
            vat_amount=220,
            total_amount=1220,
            status="в архиве",
            product_type="plates",
            product_types=["plates", "piles"],
        )
    ]

    response = client.get(
        "/api/v1/commercial/archive?section=archived",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload[0]["product_types"] == ["plates", "piles"]


def test_get_details_404(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveNotFoundError

    fake_service.get_details.side_effect = ArchiveNotFoundError("нет такого")

    response = client.get(
        "/api/v1/commercial/archive/999",
        cookies=auth_cookie,
    )

    assert response.status_code == 404


def test_update_discount_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.update_discount.return_value = _fake_details()

    response = client.patch(
        "/api/v1/commercial/archive/42/discount",
        json={"discount": 10},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    fake_service.update_discount.assert_called_once_with(42, 10.0, user=TESTER_USER)


def test_update_line_discount_route(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.update_line_discount.return_value = _fake_details()
    response = client.patch(
        "/api/v1/commercial/archive/42/lines/ln-1/discount",
        json={"discount": 10},
        cookies=auth_cookie,
    )
    assert response.status_code == 200
    fake_service.update_line_discount.assert_called_once_with(
        42, "ln-1", 10.0, user=TESTER_USER
    )


def test_update_line_discount_rejects_out_of_range(
    client: TestClient,
    auth_cookie: dict[str, str],
) -> None:
    for value in (100.01, -100.01):
        response = client.patch(
            "/api/v1/commercial/archive/42/lines/ln-1/discount",
            json={"discount": value},
            cookies=auth_cookie,
        )
        assert response.status_code == 422


def test_bind_counterparty_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.bind_counterparty.return_value = _fake_details(
        customer_inn="7701000001",
        customer_kpp="770101001",
        counterparty_id=7,
    )

    response = client.patch(
        "/api/v1/commercial/archive/42/counterparty",
        json={"counterparty_id": 7},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["counterparty_id"] == 7
    assert payload["customer_inn"] == "7701000001"
    fake_service.bind_counterparty.assert_called_once_with(42, 7, user=TESTER_USER)


def test_bind_counterparty_validation(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.bind_counterparty.side_effect = ArchiveValidationError(
        "Контрагент не найден в справочнике"
    )
    response = client.patch(
        "/api/v1/commercial/archive/42/counterparty",
        json={"counterparty_id": 9},
        cookies=auth_cookie,
    )
    assert response.status_code == 400
    assert "не найден" in response.json()["detail"]


def test_create_and_bind_counterparty_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.create_and_bind_counterparty.return_value = _fake_details(
        customer_inn="7701000001",
        customer_kpp="770101001",
        counterparty_id=11,
    )

    response = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={
            "name": "ООО Бармалей",
            "code_1c": "00-BARM",
            "inn": "7701000001",
            "kpp": "770101001",
        },
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["counterparty_id"] == 11
    assert payload["customer_inn"] == "7701000001"
    fake_service.create_and_bind_counterparty.assert_called_once_with(
        42,
        name="ООО Бармалей",
        code_1c="00-BARM",
        inn="7701000001",
        kpp="770101001",
        user=TESTER_USER,
    )


def test_create_and_bind_counterparty_requires_auth(client: TestClient) -> None:
    response = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={"name": "ООО Бармалей", "code_1c": "00-BARM"},
    )
    assert response.status_code == 401


def test_create_and_bind_counterparty_empty_fields_are_422(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    response = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={"name": "", "code_1c": ""},
        cookies=auth_cookie,
    )
    assert response.status_code == 422
    fake_service.create_and_bind_counterparty.assert_not_called()


def test_create_and_bind_counterparty_rejects_inn_or_code_as_name(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    for name in (
        "2926011099",
        "  2926011099  ",
        "00-00003532",
        "Б00000077",
        "0Б-000001",
        "TU-000014",
        "UZ-000028",
        "УТ-00000001",
    ):
        fake_service.create_and_bind_counterparty.reset_mock()
        response = client.post(
            "/api/v1/commercial/archive/42/counterparty",
            json={"name": name, "code_1c": "00-NEW-INN"},
            cookies=auth_cookie,
        )
        assert response.status_code == 422
        fake_service.create_and_bind_counterparty.assert_not_called()

    fake_service.create_and_bind_counterparty.return_value = _fake_details(
        counterparty_id=11,
    )
    accepted = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={"name": "21 ВЕК ООО", "code_1c": "00-NEW-INN"},
        cookies=auth_cookie,
    )
    assert accepted.status_code == 200
    fake_service.create_and_bind_counterparty.assert_called_once()


def test_create_and_bind_counterparty_accepts_name_without_code(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.create_and_bind_counterparty.return_value = _fake_details(
        counterparty_id=None,
        customer_inn=None,
        customer_kpp=None,
    )

    response = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={"name": "НОВОЕ ЮРЛИЦО ООО"},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["counterparty_id"] is None
    fake_service.create_and_bind_counterparty.assert_called_once_with(
        42,
        name="НОВОЕ ЮРЛИЦО ООО",
        code_1c=None,
        inn=None,
        kpp=None,
        user=TESTER_USER,
    )


def test_create_and_bind_counterparty_validation(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.create_and_bind_counterparty.side_effect = ArchiveValidationError(
        "Контрагент не отмечен как клиент в 1С"
    )
    response = client.post(
        "/api/v1/commercial/archive/42/counterparty",
        json={"name": "ПОСТАВЩИК", "code_1c": "00-sup"},
        cookies=auth_cookie,
    )
    assert response.status_code == 400
    assert "не отмечен как клиент" in response.json()["detail"]


def test_update_discount_validation(
    client: TestClient,
    auth_cookie: dict[str, str],
) -> None:
    response = client.patch(
        "/api/v1/commercial/archive/42/discount",
        json={"discount": 150},
        cookies=auth_cookie,
    )
    assert response.status_code == 422


def test_update_logistics_cost_requires_auth(client: TestClient) -> None:
    response = client.patch(
        "/api/v1/commercial/archive/42/logistics-cost",
        json={"logistics_cost": 100},
    )
    assert response.status_code == 401


def test_update_logistics_cost_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.update_logistics_cost.return_value = _fake_details(
        finance=ArchiveOfferFinance(
            subtotal=607.0,
            vat_amount=143.0,
            total_amount=750.0,
            discount_percent=0.0,
        ),
        logistics_cost=100.0,
        total_cargo_weight_kg=18414.5,
        delivery_service_total_rub=100.0,
    )

    response = client.patch(
        "/api/v1/commercial/archive/42/logistics-cost",
        json={"logistics_cost": 100},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    fake_service.update_logistics_cost.assert_called_once_with(
        42, 100.0, user=TESTER_USER, pile_logistics_cost=None, pile_trip_overrides=None
    )
    payload = response.json()
    assert payload["logistics_cost"] == 100.0
    assert payload["finance"]["total_amount"] == 750.0


def test_update_logistics_cost_forwards_pile_fields(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.update_logistics_cost.return_value = _fake_details(
        finance=ArchiveOfferFinance(
            subtotal=607.0,
            vat_amount=143.0,
            total_amount=750.0,
            discount_percent=0.0,
        ),
        logistics_cost=0.0,
        pile_logistics_cost=2000.0,
        pile_trips=47,
        pile_delivery_total=94000.0,
    )

    response = client.patch(
        "/api/v1/commercial/archive/42/logistics-cost",
        json={
            "logistics_cost": 0,
            "pile_logistics_cost": 2000,
            "pile_trip_overrides": {"C18-40T8": 5},
        },
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    fake_service.update_logistics_cost.assert_called_once_with(
        42,
        0.0,
        user=TESTER_USER,
        pile_logistics_cost=2000.0,
        pile_trip_overrides={"C18-40T8": 5},
    )


def test_update_logistics_cost_validation_negative(
    client: TestClient,
    auth_cookie: dict[str, str],
) -> None:
    response = client.patch(
        "/api/v1/commercial/archive/42/logistics-cost",
        json={"logistics_cost": -1},
        cookies=auth_cookie,
    )
    assert response.status_code == 422


def test_update_logistics_cost_404(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveNotFoundError

    fake_service.update_logistics_cost.side_effect = ArchiveNotFoundError("нет такого")

    response = client.patch(
        "/api/v1/commercial/archive/999/logistics-cost",
        json={"logistics_cost": 50},
        cookies=auth_cookie,
    )

    assert response.status_code == 404


def test_delete_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    response = client.delete(
        "/api/v1/commercial/archive/42",
        cookies=auth_cookie,
    )

    assert response.status_code == 204
    fake_service.delete_offer.assert_called_once_with(42, user=TESTER_USER)


def test_invoice_export_returns_card(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.export_invoice.return_value = _fake_details(status="на согласовании")

    response = client.post(
        "/api/v1/commercial/archive/42/invoice-export",
        cookies=auth_cookie,
    )

    assert response.status_code == 200, response.text
    assert response.json()["status"] == "на согласовании"
    fake_service.export_invoice.assert_called_once_with(
        42, user=TESTER_USER, warehouse=None
    )


def test_invoice_export_passes_warehouse(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.export_invoice.return_value = _fake_details(status="на согласовании")

    response = client.post(
        "/api/v1/commercial/archive/42/invoice-export",
        json={"warehouse": "Склад Готовой Продукции"},
        cookies=auth_cookie,
    )

    assert response.status_code == 200, response.text
    fake_service.export_invoice.assert_called_once_with(
        42, user=TESTER_USER, warehouse="Склад Готовой Продукции"
    )


def test_invoice_correction_passes_warehouse_when_present(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.export_invoice_correction.return_value = _fake_details(
        status="на согласовании"
    )

    response = client.post(
        "/api/v1/commercial/archive/42/invoice-correction",
        json={"warehouse": "БСУ склад"},
        cookies=auth_cookie,
    )

    assert response.status_code == 200, response.text
    fake_service.export_invoice_correction.assert_called_once_with(
        42, user=TESTER_USER, warehouse="БСУ склад"
    )


def test_invoice_export_validation_error_is_russian(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.export_invoice.side_effect = ArchiveValidationError(
        "Нет действующего договора поставки"
    )

    response = client.post(
        "/api/v1/commercial/archive/42/invoice-export",
        cookies=auth_cookie,
    )

    assert response.status_code == 400
    assert response.json()["detail"] == "Нет действующего договора поставки"


def test_payment_unmark_validation_is_russian(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.set_payment.side_effect = ArchiveValidationError(
        "Снять оплату можно только в статусе «на согласовании»"
    )

    response = client.post(
        "/api/v1/commercial/archive/42/payment",
        cookies=auth_cookie,
        json={"paid": False},
    )

    assert response.status_code == 400
    assert "на согласовании" in response.json()["detail"]
    fake_service.set_payment.assert_called_once_with(42, paid=False, user=TESTER_USER)


def test_move_to_production_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.move_to_production.return_value = _fake_details(status="в работе")

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "5 дней"},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.json()["status"] == "в работе"
    fake_service.move_to_production.assert_called_once_with(
        42, "5 дней", user=TESTER_USER, kp_ids=[]
    )


def test_move_to_production_validation_error(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.move_to_production.side_effect = ArchiveValidationError("bad")

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "скоро"},
        cookies=auth_cookie,
    )

    assert response.status_code == 400


def test_move_to_production_promise_gate_returns_earliest(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.move_to_production.side_effect = ArchiveValidationError(
        "Срок раньше ближайшей возможной даты 04.09.2026."
    )

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "03.09.2026"},
        cookies=auth_cookie,
    )

    assert response.status_code == 400
    assert "04.09.2026" in response.json()["detail"]


def test_move_to_production_passes_kp_ids(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.move_to_production.return_value = _fake_details(status="в работе")

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "15.10.2026", "kp_ids": [2, 2, 1]},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    fake_service.move_to_production.assert_called_once_with(
        42, "15.10.2026", user=TESTER_USER, kp_ids=[2, 2, 1]
    )


def test_move_to_production_no_room_body_has_no_new_fields(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from datetime import date

    from app.services.promise_service import PromiseNoRoomError

    fake_service.move_to_production.side_effect = PromiseNoRoomError(
        requested_date=date(2026, 9, 3),
        earliest_date=date(2026, 9, 7),
        blocker=None,
        far_warning=False,
        far_weeks=4,
    )

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "03.09.2026", "kp_ids": [2]},
        cookies=auth_cookie,
    )

    assert response.status_code == 409
    body = response.json()["detail"]
    assert set(body) == {
        "code",
        "requested_date",
        "earliest_date",
        "blocker",
        "far_warning",
        "far_weeks",
    }
    assert body["code"] == "promise_no_room"
    assert body["earliest_date"] == "2026-09-07"


def test_move_to_production_archive_error_returns_500(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveError

    fake_service.move_to_production.side_effect = ArchiveError("tx failed")

    response = client.post(
        "/api/v1/commercial/archive/42/move-to-production",
        json={"execution_terms": "01.04.2026"},
        cookies=auth_cookie,
    )

    assert response.status_code == 500


def test_capacity_snapshot_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.schemas.archive import CapacitySnapshotResponse

    fake_service.get_capacity_snapshot.return_value = CapacitySnapshotResponse(
        start_date="2026-03-03",
        target_date="2026-03-20",
        tracks_needed=2,
        tracks_free_in_window=40,
        delta=38,
        status="green",
        hint=None,
        days_info={},
        holidays=[],
        extra_workdays=[],
        calendar_from_month="2026-03",
        calendar_to_month="2026-03",
    )

    response = client.get(
        "/api/v1/commercial/archive/42/capacity-snapshot?target=2026-03-20",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "green"
    assert body["tracks_needed"] == 2
    assert body["calendar_from_month"] == "2026-03"
    fake_service.get_capacity_snapshot.assert_called_once()


def test_capacity_snapshot_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveNotFoundError

    fake_service.get_capacity_snapshot.side_effect = ArchiveNotFoundError("нет")

    response = client.get(
        "/api/v1/commercial/archive/999/capacity-snapshot?target=2026-03-20",
        cookies=auth_cookie,
    )

    assert response.status_code == 404


def _fake_promise_quote():
    from datetime import date

    from app.schemas.archive import (
        PromiseQuoteResponse,
        PromiseQuoteWeek,
        PromiseQuoteWindow,
    )

    return PromiseQuoteResponse(
        tracks=2,
        solo_days=1,
        solo_date=date(2026, 9, 4),
        solo_week_end_date=date(2026, 9, 4),
        earliest_start_week=date(2026, 8, 31),
        window=PromiseQuoteWindow(
            from_week=date(2026, 8, 31),
            to_week=date(2026, 8, 31),
            promised_date=date(2026, 9, 4),
        ),
        weeks=[
            PromiseQuoteWeek(
                week_start=date(2026, 8, 31),
                workdays=2,
                capacity=6,
                planned=0,
                promised=0,
                held=0,
                free=6,
            )
        ],
        knob=3,
    )


def test_promise_quote_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    fake_promise_service.get_quote.return_value = _fake_promise_quote()

    response = client.get(
        "/api/v1/commercial/archive/42/promise-quote",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    body = response.json()
    assert body["tracks"] == 2
    assert body["solo_days"] == 1
    assert body["solo_date"] == "2026-09-04"
    assert body["solo_week_end_date"] == "2026-09-04"
    assert body["earliest_start_week"] == "2026-08-31"
    assert body["window"]["promised_date"] == "2026-09-04"
    assert body["weeks"][0]["free"] == 6
    assert body["weeks"][0]["held"] == 0
    assert body["knob"] == 3
    assert body["holidays"] == []
    assert body["extra_workdays"] == []
    fake_promise_service.get_quote.assert_called_once()


def test_promise_quote_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from app.services.promise_service import PromiseNotFoundError

    fake_promise_service.get_quote.side_effect = PromiseNotFoundError("нет")

    response = client.get(
        "/api/v1/commercial/archive/999/promise-quote",
        cookies=auth_cookie,
    )

    assert response.status_code == 404


def test_promise_quote_occupancy_unavailable_is_503(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from core.production.promise_buckets import OccupancyUnavailableError

    fake_promise_service.get_quote.side_effect = OccupancyUnavailableError(
        "Недоступна занятость плана — котировка остановлена (fail-closed)."
    )

    response = client.get(
        "/api/v1/commercial/archive/42/promise-quote",
        cookies=auth_cookie,
    )

    assert response.status_code == 503
    assert "занятость" in response.json()["detail"]


def test_promise_quote_forbidden_for_accountant(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
) -> None:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 2,
                "username": "acc",
                "role": "accountant",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: fake_service
    app.dependency_overrides[get_promise_service] = lambda: fake_promise_service
    client = CsrfAwareTestClient(app)
    cookie = {
        "app_session": create_session_token(
            {"id": 2, "username": "acc", "role": "accountant"},
            ttl_seconds=300,
        ),
    }

    response = client.get(
        "/api/v1/commercial/archive/42/promise-quote",
        cookies=cookie,
    )
    assert response.status_code == 403


def _fake_occupants():
    from app.schemas.archive import PromiseWeekOccupant, PromiseWeekOccupantsResponse

    return PromiseWeekOccupantsResponse(
        week_start=date(2026, 8, 31),
        planned=2,
        occupants=[
            PromiseWeekOccupant(
                kp_id=7,
                customer_name="АО Чужой",
                kind="promise",
                tracks=4,
                promised_date=date(2026, 9, 18),
                is_current=False,
            ),
            PromiseWeekOccupant(
                kp_id=42,
                customer_name="ООО Тест",
                kind="hold",
                tracks=3,
                promised_date=date(2026, 9, 18),
                is_current=True,
            ),
        ],
    )


def test_promise_week_occupants_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    fake_promise_service.list_week_occupants.return_value = _fake_occupants()

    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/2026-08-31/occupants",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    body = response.json()
    assert body["week_start"] == "2026-08-31"
    assert body["planned"] == 2
    assert "created_by" not in body
    assert [row["kind"] for row in body["occupants"]] == ["promise", "hold"]
    assert body["occupants"][1]["is_current"] is True
    assert body["occupants"][1]["kp_id"] == 42
    assert "created_by" not in body["occupants"][0]
    fake_promise_service.list_week_occupants.assert_called_once()


def test_promise_week_occupants_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from app.services.promise_service import PromiseNotFoundError

    fake_promise_service.list_week_occupants.side_effect = PromiseNotFoundError("нет")

    response = client.get(
        "/api/v1/commercial/archive/999/promise-weeks/2026-08-31/occupants",
        cookies=auth_cookie,
    )

    assert response.status_code == 404


def test_promise_week_occupants_not_monday_is_422(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from app.services.promise_service import PromiseWeekInvalidError

    fake_promise_service.list_week_occupants.side_effect = PromiseWeekInvalidError(
        "week_start должен быть понедельником."
    )

    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/2026-09-02/occupants",
        cookies=auth_cookie,
    )

    assert response.status_code == 422


def test_promise_week_occupants_garbage_date_is_422(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/not-a-date/occupants",
        cookies=auth_cookie,
    )

    assert response.status_code == 422
    fake_promise_service.list_week_occupants.assert_not_called()


def test_promise_week_occupants_occupancy_unavailable_is_503(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from core.production.promise_buckets import OccupancyUnavailableError

    fake_promise_service.list_week_occupants.side_effect = OccupancyUnavailableError(
        "Недоступна занятость плана — котировка остановлена (fail-closed)."
    )

    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/2026-08-31/occupants",
        cookies=auth_cookie,
    )

    assert response.status_code == 503


def _client_for_role(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
    *,
    role: str,
    username: str = "roleuser",
    user_id: int = 2,
) -> tuple[TestClient, dict[str, str]]:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": user_id,
                "username": username,
                "role": role,
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: fake_service
    app.dependency_overrides[get_promise_service] = lambda: fake_promise_service
    client = CsrfAwareTestClient(app)
    cookie = {
        "app_session": create_session_token(
            {"id": user_id, "username": username, "role": role},
            ttl_seconds=300,
        ),
    }
    return client, cookie


def test_promise_week_occupants_ok_for_manager(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
) -> None:
    fake_promise_service.list_week_occupants.return_value = _fake_occupants()
    client, cookie = _client_for_role(
        monkeypatch, fake_service, fake_promise_service, role="manager", username="mgr"
    )

    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/2026-08-31/occupants",
        cookies=cookie,
    )

    assert response.status_code == 200


def test_promise_week_occupants_forbidden_for_production(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
) -> None:
    client, cookie = _client_for_role(
        monkeypatch,
        fake_service,
        fake_promise_service,
        role="production",
        username="prod",
    )

    response = client.get(
        "/api/v1/commercial/archive/42/promise-weeks/2026-08-31/occupants",
        cookies=cookie,
    )

    assert response.status_code == 403


def test_capacity_snapshot_forbidden_for_accountant(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
) -> None:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 2,
                "username": "acc",
                "role": "accountant",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: fake_service
    client = CsrfAwareTestClient(app)
    cookie = {
        "app_session": create_session_token(
            {"id": 2, "username": "acc", "role": "accountant"},
            ttl_seconds=300,
        ),
    }

    response = client.get(
        "/api/v1/commercial/archive/42/capacity-snapshot?target=2026-03-20",
        cookies=cookie,
    )
    assert response.status_code == 403


def _fake_list_item(kp_id: int = 42, customer_name: str = "ООО Тест") -> ArchiveOfferListItem:
    return ArchiveOfferListItem(
        kp_id=kp_id,
        creation_date="01.03.2026",
        customer_name=customer_name,
        manager_name="Иван",
        discount_percent=5.0,
        subtotal=1000,
        vat_amount=220,
        total_amount=1220,
        status="в архиве",
    )


def _fake_search_response(
    *,
    mode: str = "number",
    items: list[ArchiveOfferListItem] | None = None,
    total: int | None = None,
    truncated: bool = False,
) -> ArchiveSearchResponse:
    resolved_items = items if items is not None else [_fake_list_item()]
    resolved_total = total if total is not None else len(resolved_items)
    return ArchiveSearchResponse(
        mode=mode,  # type: ignore[arg-type]
        items=resolved_items,
        total=resolved_total,
        truncated=truncated,
    )


def test_search_by_number_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(mode="number")

    response = client.get(
        "/api/v1/commercial/archive/search?kp_id=42",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["mode"] == "number"
    assert payload["total"] == 1
    assert len(payload["items"]) == 1
    assert payload["items"][0]["kp_id"] == 42
    fake_service.search.assert_called_once_with(user=TESTER_USER, kp_id=42)


def test_search_by_number_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(mode="number", items=[], total=0)

    response = client.get(
        "/api/v1/commercial/archive/search?kp_id=999",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["mode"] == "number"
    assert payload["total"] == 0
    assert payload["items"] == []


def test_search_by_customer_returns_items(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(
        mode="customer",
        items=[_fake_list_item(10, "ООО Ромашка"), _fake_list_item(5, "ООО Ромашка-2")],
        total=2,
    )

    response = client.get(
        "/api/v1/commercial/archive/search?customer=Ромашка",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["mode"] == "customer"
    assert payload["total"] == 2
    assert len(payload["items"]) == 2
    fake_service.search.assert_called_once_with(user=TESTER_USER, customer="Ромашка")


def test_search_by_customer_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(mode="customer", items=[], total=0)

    response = client.get(
        "/api/v1/commercial/archive/search?customer=Несуществующий",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["total"] == 0
    assert payload["items"] == []


def test_search_customer_too_short_returns_400(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    response = client.get(
        "/api/v1/commercial/archive/search?customer=А",
        cookies=auth_cookie,
    )

    assert response.status_code == 400
    assert "2" in response.json()["detail"]
    fake_service.search.assert_not_called()


def test_search_without_params_returns_422(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    response = client.get(
        "/api/v1/commercial/archive/search",
        cookies=auth_cookie,
    )

    assert response.status_code == 422
    fake_service.search.assert_not_called()


def test_search_both_params_prefers_kp_id(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(mode="number")

    response = client.get(
        "/api/v1/commercial/archive/search?kp_id=42&customer=Ромашка",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    fake_service.search.assert_called_once_with(user=TESTER_USER, kp_id=42)


def test_search_customer_truncated_flag(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.search.return_value = _fake_search_response(
        mode="customer",
        items=[_fake_list_item(i, "ООО Тест") for i in range(50)],
        total=73,
        truncated=True,
    )

    response = client.get(
        "/api/v1/commercial/archive/search?customer=Тест",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["truncated"] is True
    assert payload["total"] == 73
    assert len(payload["items"]) == 50


def test_download_file_returns_file(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
    tmp_path: Path,
) -> None:
    target = tmp_path / "КП_42.pdf"
    target.write_bytes(b"%PDF-TEST")

    async def fake_generate(kp_id: int, kind: str, **kwargs) -> Path:
        return target

    fake_service.generate_document = fake_generate  # type: ignore[assignment]

    response = client.get(
        "/api/v1/commercial/archive/42/files/pdf",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.content == b"%PDF-TEST"


def test_download_xlsx_delivery_in_unit_returns_spreadsheet(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
    tmp_path: Path,
) -> None:
    target = tmp_path / "КП_42_с_доставкой_в_цене.xlsx"
    target.write_bytes(b"PK\x03\x04EMBED")

    async def fake_generate(kp_id: int, kind: str, **kwargs) -> Path:
        assert kind == "xlsx_delivery_in_unit"
        return target

    fake_service.generate_document = fake_generate  # type: ignore[assignment]

    response = client.get(
        "/api/v1/commercial/archive/42/files/xlsx_delivery_in_unit",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert (
        response.headers.get("content-type", "")
        == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    from urllib.parse import unquote

    assert "с_доставкой_в_цене.xlsx" in unquote(response.headers.get("content-disposition", ""))
    assert response.content == b"PK\x03\x04EMBED"


def test_download_unknown_kind_is_validation_error(
    client: TestClient,
    auth_cookie: dict[str, str],
) -> None:
    response = client.get(
        "/api/v1/commercial/archive/42/files/docx",
        cookies=auth_cookie,
    )
    assert response.status_code == 422


def _fake_readiness_summary(*, kp_id: int = 42) -> KpReadinessSummary:
    return KpReadinessSummary(
        completion_percentage=72.0,
        sgp_progress=SgpProgress(n=14, m=20),
        issuable_qty=14,
        in_production_qty=6,
        summary_text="14 из 20 шт на складе, 6 в производстве. Можно выдать 14 шт.",
        client_copy_text="Здравствуйте! По вашему заказу №42: 14 из 20 шт уже на складе.",
        steps=[
            KpReadinessStep(id="kp", label="КП", state=KpReadinessStepState.DONE),
            KpReadinessStep(
                id="production",
                label="Производство",
                state=KpReadinessStepState.ACTIVE,
                hint="72%",
            ),
            KpReadinessStep(
                id="sgp",
                label="СГП",
                state=KpReadinessStepState.ACTIVE,
                hint="14/20",
            ),
            KpReadinessStep(id="release", label="Выдача", state=KpReadinessStepState.DISABLED),
            KpReadinessStep(id="closed", label="Закрыто", state=KpReadinessStepState.DISABLED),
        ],
        release_note="Выдача с СГП — в следующем обновлении",
    )


def test_get_details_includes_readiness(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    details = _fake_details(status="в работе")
    details = details.model_copy(update={"readiness": _fake_readiness_summary()})
    fake_service.get_details.return_value = details

    response = client.get("/api/v1/commercial/archive/42", cookies=auth_cookie)

    assert response.status_code == 200
    payload = response.json()
    assert payload["readiness"] is not None
    assert payload["readiness"]["issuable_qty"] == 14
    assert payload["readiness"]["sgp_progress"]["n"] == 14


def test_get_details_readiness_null_for_archived(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.get_details.return_value = _fake_details(status="в архиве")

    response = client.get("/api/v1/commercial/archive/42", cookies=auth_cookie)

    assert response.status_code == 200
    assert response.json()["readiness"] is None


def test_get_details_readiness_null_for_completed(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.get_details.return_value = _fake_details(status="выполнено")

    response = client.get("/api/v1/commercial/archive/42", cookies=auth_cookie)

    assert response.status_code == 200
    assert response.json()["readiness"] is None


def test_readiness_positions_requires_auth(client: TestClient) -> None:
    response = client.get("/api/v1/commercial/archive/42/readiness/positions")
    assert response.status_code == 401


def test_readiness_positions_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.get_readiness_positions.return_value = KpReadinessPositionsResponse(
        items=[
            KpReadinessPositionItem(
                position_number=1,
                plate_name="ПБ 59-12-8",
                length_m=5.9,
                width_m=1.2,
                load_class=800,
                label="ПБ 59-12-8",
                ordered=10,
                in_plan=4,
                on_sgp=6,
                remaining=0,
            )
        ],
        count=1,
    )

    response = client.get(
        "/api/v1/commercial/archive/42/readiness/positions",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    payload = response.json()
    assert payload["count"] == 1
    assert payload["items"][0]["ordered"] == 10
    fake_service.get_readiness_positions.assert_called_once_with(42, user=TESTER_USER)


def test_readiness_positions_empty_for_archived(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    fake_service.get_readiness_positions.return_value = KpReadinessPositionsResponse(
        items=[], count=0
    )

    response = client.get(
        "/api/v1/commercial/archive/42/readiness/positions",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.json()["items"] == []


def test_readiness_positions_404(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveNotFoundError

    fake_service.get_readiness_positions.side_effect = ArchiveNotFoundError("нет")

    response = client.get(
        "/api/v1/commercial/archive/999/readiness/positions",
        cookies=auth_cookie,
    )

    assert response.status_code == 404


# --- MNA-402: HTTP archive download/regen for mixed KP (real service) ---------


_MIXED_ORDER_HTTP = [
    {
        "line_id": "ln_plate",
        "product_type": "plates",
        "name": "ПБ 60-12-8п",
        "mark": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 10,
        "unit_price": 100.0,
        "weight": 2000.0,
        # Explicit grade so resolve_concrete_grade short-circuits (no pb.db).
        "concrete_grade": "М500",
    },
    {
        "line_id": "ln_pile",
        "product_type": "piles",
        "product_kind": "pile",
        "name": "С120.35-12",
        "mark": "С120.35-12",
        "concrete_grade": "B25",
        "qty": 3,
        "unit_price": 44634.03,
    },
]


@pytest.fixture()
def mixed_archive_client(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> tuple[TestClient, str, Path]:
    """Real app + iso DB for mixed archive file download/regen."""
    from tests.helpers import kp_db_fixtures as fx
    from tests.helpers.auth_fixtures import patch_auth_users

    db_path = fx.make_iso_db(tmp_path)
    outputs_dir = tmp_path / "archive_outputs"
    outputs_dir.mkdir()
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("PLITA_DB_PATH", db_path)
    monkeypatch.setenv("OUTPUTS_DIR", str(outputs_dir))
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "tester",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    return CsrfAwareTestClient(create_app()), db_path, outputs_dir


def _admin_cookie_mna402() -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": 1, "username": "tester", "role": "admin"},
            ttl_seconds=300,
        )
    }


def test_download_mixed_xlsx_regenerates_unified_layout(
    mixed_archive_client: tuple[TestClient, str, Path],
) -> None:
    """MNA-402: GET archive .../files/xlsx for mixed KP returns unified workbook."""
    import io

    import pandas as pd
    from core.kp_persistence_service import KpPersistenceService

    client, db_path, _outputs = mixed_archive_client
    kp_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        _MIXED_ORDER_HTTP,
        customer_name="Mixed HTTP",
        status="в архиве",
        logistics_cost=5000.0,
        db_path=db_path,
    )

    response = client.get(
        f"/api/v1/commercial/archive/{kp_id}/files/xlsx",
        cookies=_admin_cookie_mna402(),
    )
    assert response.status_code == 200, response.text
    assert (
        response.headers.get("content-type", "")
        == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    df = pd.read_excel(io.BytesIO(response.content), sheet_name="КП", header=None)
    headers: list[str] = []
    for _, row in df.iterrows():
        vals = [str(v).strip() for v in row.tolist() if pd.notna(v)]
        if vals and vals[0] == "№":
            raw = [v if pd.notna(v) else "" for v in row.tolist()]
            while raw and raw[-1] == "":
                raw.pop()
            headers = [str(c).strip() if c != "" else "" for c in raw]
            break
    assert headers == ["№", "Тип", "Наименование", "Кол-во", "Цена", "Сумма"], headers
    # PB-only delivery present when logistics_cost > 0 and plates have weight
    name_col = headers.index("Наименование")
    names = [
        str(row.tolist()[name_col]).strip()
        for _, row in df.iterrows()
        if name_col < len(row.tolist()) and pd.notna(row.tolist()[name_col])
    ]
    assert any("доставк" in n.lower() for n in names), names


def test_download_xlsx_delivery_in_unit_embeds_and_leaves_db(
    mixed_archive_client: tuple[TestClient, str, Path],
) -> None:
    import io
    import sqlite3

    import pandas as pd
    from core.kp_persistence_service import KpPersistenceService

    client, db_path, _outputs = mixed_archive_client
    kp_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        _MIXED_ORDER_HTTP,
        customer_name="Embed HTTP",
        status="в архиве",
        discount_percent=10.0,
        logistics_cost=5000.0,
        db_path=db_path,
    )
    conn = sqlite3.connect(db_path)
    meta_before = conn.execute(
        "SELECT discount_percent, logistics_cost FROM KP_offers WHERE kp_id = ?",
        (kp_id,),
    ).fetchone()
    plate_before = [
        row[0]
        for row in conn.execute(
            "SELECT unit_price FROM kp_plates WHERE kp_id = ? ORDER BY id",
            (kp_id,),
        )
    ]
    conn.close()

    embedded = client.get(
        f"/api/v1/commercial/archive/{kp_id}/files/xlsx_delivery_in_unit",
        cookies=_admin_cookie_mna402(),
    )
    assert embedded.status_code == 200, embedded.text
    assert (
        embedded.headers.get("content-type", "")
        == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    from urllib.parse import unquote

    assert "с_доставкой_в_цене.xlsx" in unquote(embedded.headers.get("content-disposition", ""))

    df = pd.read_excel(io.BytesIO(embedded.content), sheet_name="КП", header=None)
    headers: list[str] = []
    header_idx = None
    for i, row in df.iterrows():
        vals = [str(v).strip() for v in row.tolist() if pd.notna(v)]
        if vals and vals[0] == "№":
            header_idx = int(i)
            raw = [v if pd.notna(v) else "" for v in row.tolist()]
            while raw and raw[-1] == "":
                raw.pop()
            headers = [str(c).strip() if c != "" else "" for c in raw]
            break
    assert header_idx is not None and "Наименование" in headers
    name_col = headers.index("Наименование")
    names = [
        str(row.tolist()[name_col]).strip()
        for _, row in df.iloc[header_idx + 1 :].iterrows()
        if name_col < len(row.tolist()) and pd.notna(row.tolist()[name_col])
    ]
    table_names = [n for n in names if n and not n.startswith("Всего") and "НДС" not in n]
    assert not any("доставк" in n.lower() for n in table_names), table_names

    plain = client.get(
        f"/api/v1/commercial/archive/{kp_id}/files/xlsx",
        cookies=_admin_cookie_mna402(),
    )
    assert plain.status_code == 200, plain.text
    plain_df = pd.read_excel(io.BytesIO(plain.content), sheet_name="КП", header=None)
    plain_names: list[str] = []
    for _, row in plain_df.iterrows():
        vals = [str(v).strip() for v in row.tolist() if pd.notna(v)]
        plain_names.extend(vals)
    assert any("доставк" in n.lower() for n in plain_names), plain_names

    conn = sqlite3.connect(db_path)
    meta_after = conn.execute(
        "SELECT discount_percent, logistics_cost FROM KP_offers WHERE kp_id = ?",
        (kp_id,),
    ).fetchone()
    plate_after = [
        row[0]
        for row in conn.execute(
            "SELECT unit_price FROM kp_plates WHERE kp_id = ? ORDER BY id",
            (kp_id,),
        )
    ]
    conn.close()
    assert meta_after == meta_before
    assert plate_after == plate_before


def test_download_mixed_pdf_regenerates_successfully(
    mixed_archive_client: tuple[TestClient, str, Path],
) -> None:
    """MNA-402: GET archive .../files/pdf for mixed KP regenerates a PDF."""
    from core.kp_persistence_service import KpPersistenceService

    client, db_path, _outputs = mixed_archive_client
    kp_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        _MIXED_ORDER_HTTP,
        customer_name="Mixed PDF",
        status="в архиве",
        db_path=db_path,
    )

    response = client.get(
        f"/api/v1/commercial/archive/{kp_id}/files/pdf",
        cookies=_admin_cookie_mna402(),
    )
    assert response.status_code == 200, response.text
    assert response.headers["content-type"] == "application/pdf"
    assert response.content[:4] == b"%PDF"
    assert len(response.content) > 100


# --- MNA-601: hydrate / resume draft from archive KP (status «в архиве» only) ---
#
# Assumed HTTP contract:
#   POST /api/v1/commercial/archive/{kp_id}/resume
#     → 200 CommercialDraftDetailsResponse
#        order_data + header from KP; saved_offer.kp_id == kp_id; resume_kp_id set
#     → 401 without session
#     → 404 if KP missing
#     → 409 or 400 if status ≠ «в архиве»
#   Service method (ArchiveService): resume_as_draft(kp_id, *, user) -> draft details dict


def _fake_resume_draft_details(kp_id: int = 42) -> dict:
    """Minimal draft body matching CommercialDraftDetailsResponse for resume HTTP tests."""
    return {
        "draft_id": f"draft-resume-{kp_id}",
        "order": {},
        "optimization": {},
        "order_data": [
            {
                "line_id": "ln_plate_resume",
                "product_type": "plates",
                "name": "ПБ 78-12-8п",
                "qty": 2,
                "unit_price": 1000.0,
            },
            {
                "line_id": "ln_pile_resume",
                "product_type": "piles",
                "mark": "С120.35-12",
                "concrete_grade": "B25",
                "qty": 3,
                "unit_price": 40000.0,
            },
        ],
        "metadata": {
            "product_type": "plates",
            "client_name": "ООО Тест",
            "manager_name": "Иван Иванов",
            "discount_percent": 5.0,
            "logistics_cost": 0.0,
            "wide_plates_resolved": True,
            "current_step": "result",
            "resume_kp_id": kp_id,
            "append_batches": [],
        },
        "wizard_state": {
            "current_step": "result",
            "can_proceed_to": [],
            "next_required_action": "none",
            "validation_errors": [],
        },
        "files": [],
        "saved_offer": {
            "kp_id": kp_id,
            "status": "в архиве",
            "mode": "archive",
            "execution_terms": "",
            "saved_at": "2026-08-12T12:00:00",
        },
        "totals": {"subtotal": 1000.0, "vat_amount": 200.0, "total_with_vat": 1200.0},
        "offer_identity": {
            "offer_number": str(kp_id),
            "offer_date": "12.08.2026",
            "file_stem": f"kp_{kp_id}",
        },
    }


def test_resume_archive_kp_as_draft_requires_auth(client: TestClient) -> None:
    """MNA-601: POST .../archive/{kp_id}/resume requires session."""
    response = client.post("/api/v1/commercial/archive/42/resume")
    assert response.status_code == 401


def test_resume_archive_kp_as_draft_ok(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    """MNA-601: resume hydrates draft bound to same kp_id with order_data + header."""
    fake_service.resume_as_draft.return_value = _fake_resume_draft_details(42)

    response = client.post(
        "/api/v1/commercial/archive/42/resume",
        cookies=auth_cookie,
    )

    assert response.status_code == 200, response.text
    body = response.json()
    assert body["draft_id"]
    assert body["saved_offer"]["kp_id"] == 42
    assert body["saved_offer"]["status"] == "в архиве"
    assert body["metadata"]["resume_kp_id"] == 42
    assert body["metadata"]["client_name"] == "ООО Тест"
    assert len(body["order_data"]) >= 2
    product_types = {line.get("product_type") for line in body["order_data"]}
    assert "plates" in product_types
    assert "piles" in product_types
    fake_service.resume_as_draft.assert_called_once_with(42, user=TESTER_USER)


def test_resume_archive_kp_as_draft_rejects_non_archived(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    """Archive-edit: non-«в архиве» → 409 Conflict or 400 Bad Request."""
    from app.services.archive_service import ArchiveValidationError

    fake_service.resume_as_draft.side_effect = ArchiveValidationError(
        "Дополнить КП можно только в статусе «в архиве»."
    )

    response = client.post(
        "/api/v1/commercial/archive/42/resume",
        cookies=auth_cookie,
    )

    assert response.status_code in (400, 409), response.text
    fake_service.resume_as_draft.assert_called_once_with(42, user=TESTER_USER)


def test_resume_archive_kp_as_draft_not_found(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    """MNA-601: missing KP → 404."""
    from app.services.archive_service import ArchiveNotFoundError

    fake_service.resume_as_draft.side_effect = ArchiveNotFoundError("нет такого")

    response = client.post(
        "/api/v1/commercial/archive/999/resume",
        cookies=auth_cookie,
    )

    assert response.status_code == 404
    fake_service.resume_as_draft.assert_called_once_with(999, user=TESTER_USER)


def test_get_promise_tracks_per_day(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from datetime import datetime

    from app.schemas.archive import PromiseTracksPerDayResponse

    fake_promise_service.get_tracks_per_day.return_value = PromiseTracksPerDayResponse(
        tracks_per_day=3,
        updated_by="system",
        updated_at=datetime(2026, 9, 1, 12, 0, 0),
        min=1,
        max=5,
    )

    response = client.get(
        "/api/v1/commercial/settings/promise-tracks-per-day",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    body = response.json()
    assert body["tracks_per_day"] == 3
    assert body["updated_by"] == "system"
    assert body["min"] == 1
    assert body["max"] == 5
    fake_promise_service.get_tracks_per_day.assert_called_once()


def test_put_promise_tracks_per_day(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    from datetime import datetime

    from app.schemas.archive import PromiseTracksPerDayResponse

    fake_promise_service.set_tracks_per_day.return_value = PromiseTracksPerDayResponse(
        tracks_per_day=4,
        updated_by="tester",
        updated_at=datetime(2026, 9, 3, 15, 30, 0),
        min=1,
        max=5,
    )

    response = client.put(
        "/api/v1/commercial/settings/promise-tracks-per-day",
        json={"tracks_per_day": 4},
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.json()["tracks_per_day"] == 4
    assert response.json()["updated_by"] == "tester"
    fake_promise_service.set_tracks_per_day.assert_called_once()
    assert fake_promise_service.set_tracks_per_day.call_args.kwargs["user"]["username"] == "tester"
    assert fake_promise_service.set_tracks_per_day.call_args.args[0] == 4


def test_put_promise_tracks_per_day_rejects_out_of_range(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_promise_service: MagicMock,
) -> None:
    response = client.put(
        "/api/v1/commercial/settings/promise-tracks-per-day",
        json={"tracks_per_day": 6},
        cookies=auth_cookie,
    )

    assert response.status_code == 422
    fake_promise_service.set_tracks_per_day.assert_not_called()


def test_promise_tracks_per_day_forbidden_for_accountant(
    monkeypatch: pytest.MonkeyPatch,
    fake_service: MagicMock,
    fake_promise_service: MagicMock,
) -> None:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 2,
                "username": "acc",
                "role": "accountant",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: fake_service
    app.dependency_overrides[get_promise_service] = lambda: fake_promise_service
    client = CsrfAwareTestClient(app)
    cookie = {
        "app_session": create_session_token(
            {"id": 2, "username": "acc", "role": "accountant"},
            ttl_seconds=300,
        ),
    }

    response = client.get(
        "/api/v1/commercial/settings/promise-tracks-per-day",
        cookies=cookie,
    )
    assert response.status_code == 403


_SUPPLY_BODY = {
    "legal_form": "ooo",
    "full_name": "Ромашка",
    "short_name": "Ромашка",
    "signatory_position": "Генерального директора",
    "signatory_name": "Иванов Иван",
    "authority_basis": "устав",
    "inn": "760401001",
    "kpp": "760401001",
    "ogrn": "1027600000001",
    "legal_address": "Ярославль",
    "email": "is-ag@mail.ru",
    "bank_name": "Промсвязьбанк",
    "account": "40702810000000000001",
    "corr_account": "30101810000000000760",
    "bik": "044525555",
    "contract_date": "2026-09-25",
}

_SUPPLY_ROW = {
    "id": 4,
    "counterparty_id": 7,
    "number": "1028/09/26",
    "contract_date": "2026-09-25",
    "manager_name": "Иван Иванов",
    "status": "нет",
    "legal_form": "ooo",
    "full_name": "Ромашка",
    "short_name": "Ромашка",
    "signatory_position": "Генерального директора",
    "signatory_name": "Иванов Иван",
    "signatory_verb": "действующего",
    "authority_basis": "устав",
    "inn": "760401001",
    "kpp": "760401001",
    "ogrn": "1027600000001",
    "legal_address": "Ярославль",
    "email": "is-ag@mail.ru",
    "bank_name": "Промсвязьбанк",
    "account": "40702810000000000001",
    "corr_account": "30101810000000000760",
    "bik": "044525555",
}


def test_supply_contract_requires_auth(client: TestClient) -> None:
    response = client.get("/api/v1/commercial/archive/42/supply-contract")
    assert response.status_code == 401
    response = client.post(
        "/api/v1/commercial/archive/42/supply-contract",
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 401


def test_supply_contract_without_counterparty_is_400(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractValidationError

    fake_supply_service.create_for_kp.side_effect = SupplyContractValidationError(
        "Сначала занесите контрагента из 1С"
    )
    response = client.post(
        "/api/v1/commercial/archive/42/supply-contract",
        cookies=auth_cookie,
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 400
    assert response.json()["detail"] == "Сначала занесите контрагента из 1С"


def test_supply_contract_rejects_offer_outside_archive(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractValidationError

    fake_supply_service.create_for_kp.side_effect = SupplyContractValidationError(
        "Договор можно оформить только у КП в статусе «в архиве»"
    )
    response = client.post(
        "/api/v1/commercial/archive/42/supply-contract",
        cookies=auth_cookie,
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 400
    assert "в архиве" in response.json()["detail"]


def test_supply_contract_post_returns_existing_number(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.create_for_kp.return_value = _SUPPLY_ROW
    response = client.post(
        "/api/v1/commercial/archive/42/supply-contract",
        cookies=auth_cookie,
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 200
    assert response.json()["number"] == "1028/09/26"
    fake_supply_service.create_for_kp.assert_called_once()
    assert fake_supply_service.create_for_kp.call_args.args[0] == 42
    assert fake_supply_service.create_for_kp.call_args.kwargs["user"] == TESTER_USER


def test_supply_contract_get_empty(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.get_for_kp.return_value = None
    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract",
        cookies=auth_cookie,
    )
    assert response.status_code == 200
    assert response.json() is None


def test_supply_contract_ooo_without_kpp_is_422(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractFieldError

    fake_supply_service.create_for_kp.side_effect = SupplyContractFieldError(
        "Для ООО и АО укажите КПП"
    )
    response = client.post(
        "/api/v1/commercial/archive/42/supply-contract",
        cookies=auth_cookie,
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 422
    assert "КПП" in response.json()["detail"]


def test_supply_contract_registry_requires_auth(client: TestClient) -> None:
    response = client.get("/api/v1/commercial/archive/supply-contracts")
    assert response.status_code == 401
    response = client.patch(
        "/api/v1/commercial/archive/supply-contracts/4",
        json={"status": "подписан по ЭДО"},
    )
    assert response.status_code == 401


def test_supply_contract_registry_returns_columns(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.list_registry.return_value = [
        {
            "id": 4,
            "number": "1028/09/26",
            "contract_date": "2026-09-25",
            "counterparty_name": "РОМАШКА ООО",
            "counterparty_id": 7,
            "manager_name": "Иван Иванов",
            "status": "нет",
            "scan_note": "получен скан",
            "has_scan": True,
            "scan_path": "/secret/scan.pdf",
        }
    ]
    response = client.get(
        "/api/v1/commercial/archive/supply-contracts",
        cookies=auth_cookie,
    )
    assert response.status_code == 200
    row = response.json()[0]
    assert row["number"] == "1028/09/26"
    assert row["counterparty_name"] == "РОМАШКА ООО"
    assert row["manager_name"] == "Иван Иванов"
    assert row["status"] == "нет"
    assert row["scan_note"] == "получен скан"
    assert row["has_scan"] is True
    assert "scan_path" not in row


def test_supply_contract_registry_patch_status(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.update_contract.return_value = {
        **_SUPPLY_ROW,
        "status": "подписан по ЭДО",
        "has_scan": True,
        "scan_path": "/secret/scan.pdf",
    }
    response = client.patch(
        "/api/v1/commercial/archive/supply-contracts/4",
        cookies=auth_cookie,
        json={"status": "подписан по ЭДО"},
    )
    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "подписан по ЭДО"
    assert body["number"] == "1028/09/26"
    assert body["has_scan"] is True
    assert "scan_path" not in body
    fake_supply_service.update_contract.assert_called_once()
    assert fake_supply_service.update_contract.call_args.kwargs["status"] == "подписан по ЭДО"
    assert fake_supply_service.update_contract.call_args.kwargs["user"] == TESTER_USER


def test_supply_contract_replace_without_cancel_is_russian_400(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractValidationError

    fake_supply_service.replace_contract.side_effect = SupplyContractValidationError(
        "У контрагента уже есть договор 1028/09/26"
    )
    response = client.post(
        "/api/v1/commercial/archive/supply-contracts/4/replace",
        cookies=auth_cookie,
        json=_SUPPLY_BODY,
    )
    assert response.status_code == 400
    assert response.json()["detail"] == "У контрагента уже есть договор 1028/09/26"


def test_get_specification_endpoint(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.schemas.archive import SpecificationChoiceOut, SpecificationView

    fake_service.get_specification.return_value = SpecificationView(
        saved=False,
        stale_custom=False,
        has_piles=False,
        payment_paragraph="1 000,00 (одна тысяча рублей) — предварительная оплата в размере 100%.",
        choice=SpecificationChoiceOut(payment="prepay_100", delivery="pickup"),
    )

    response = client.get(
        "/api/v1/commercial/archive/42/specification",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    body = response.json()
    assert body["saved"] is False
    assert body["choice"]["payment"] == "prepay_100"
    assert "1 000,00" in body["payment_paragraph"]
    fake_service.get_specification.assert_called_once_with(42, user=TESTER_USER)


def test_put_specification_validation_is_russian(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_service: MagicMock,
) -> None:
    from app.services.archive_service import ArchiveValidationError

    fake_service.save_specification.side_effect = ArchiveValidationError(
        "Самовывоз нельзя сохранить: уберите доставку в конструкторе или выберите доставку на объект."
    )

    response = client.put(
        "/api/v1/commercial/archive/42/specification",
        cookies=auth_cookie,
        json={
            "payment": "prepay_100",
            "term": "by_date",
            "term_date": "2026-10-01",
            "delivery": "pickup",
        },
    )

    assert response.status_code == 400
    assert "уберите доставку" in response.json()["detail"]


def test_supply_contract_document_without_format_stays_docx(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.document_for_kp.return_value = (
        b"PK\x03\x04docx",
        "dogovor-1028-09-26.docx",
    )

    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract/document",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.content.startswith(b"PK")
    assert response.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    assert 'filename="dogovor-1028-09-26.docx"' in response.headers["content-disposition"]
    assert fake_supply_service.document_for_kp.call_args.kwargs["file_format"] == "docx"


def test_supply_contract_pdf_returns_converter_bytes(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.document_for_kp.return_value = (
        b"%PDF-1.4 mocked",
        "dogovor-1028-09-26.pdf",
    )

    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract/document?format=pdf",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.content == b"%PDF-1.4 mocked"
    assert response.headers["content-type"].startswith("application/pdf")
    assert 'filename="dogovor-1028-09-26.pdf"' in response.headers["content-disposition"]
    assert not response.content.startswith(b"PK")
    assert fake_supply_service.document_for_kp.call_args.kwargs["file_format"] == "pdf"


def test_supply_contract_pdf_missing_soffice_is_503_not_docx(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractPdfError

    fake_supply_service.document_for_kp.side_effect = SupplyContractPdfError(
        "Не удалось собрать PDF. На сервере недоступен LibreOffice."
    )

    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract/document?format=pdf",
        cookies=auth_cookie,
    )

    assert response.status_code == 503
    assert response.json()["detail"] == "Не удалось собрать PDF. На сервере недоступен LibreOffice."
    assert response.headers["content-type"].startswith("application/json")
    assert not response.content.startswith(b"PK")


def test_edo_agreement_pdf_uses_specified_filename(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    fake_supply_service.edo_agreement_for_kp.return_value = (
        b"%PDF-1.4 agreement",
        "soglashenie-edo-1028-09-26.pdf",
    )

    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract/edo-agreement?format=pdf",
        cookies=auth_cookie,
    )

    assert response.status_code == 200
    assert response.content == b"%PDF-1.4 agreement"
    assert response.headers["content-type"].startswith("application/pdf")
    assert 'filename="soglashenie-edo-1028-09-26.pdf"' in response.headers["content-disposition"]
    assert fake_supply_service.edo_agreement_for_kp.call_args.kwargs["file_format"] == "pdf"


def test_edo_agreement_import_shell_is_400_without_a_file(
    client: TestClient,
    auth_cookie: dict[str, str],
    fake_supply_service: MagicMock,
) -> None:
    from app.services.supply_contract_service import SupplyContractValidationError

    fake_supply_service.edo_agreement_for_kp.side_effect = SupplyContractValidationError(
        "В договоре не хватает реквизитов покупателя для соглашения об ЭДО"
    )

    response = client.get(
        "/api/v1/commercial/archive/42/supply-contract/edo-agreement",
        cookies=auth_cookie,
    )

    assert response.status_code == 400
    assert (
        response.json()["detail"]
        == "В договоре не хватает реквизитов покупателя для соглашения об ЭДО"
    )
    assert response.headers["content-type"].startswith("application/json")
    assert not response.content.startswith(b"PK")


def test_supply_contract_pdf_converter_missing_soffice(monkeypatch: pytest.MonkeyPatch) -> None:
    from app.services.supply_contract_service import SupplyContractPdfError, convert_docx_to_pdf

    monkeypatch.setattr(
        "app.services.supply_contract_service.shutil.which",
        lambda _name: None,
    )

    with pytest.raises(SupplyContractPdfError, match="LibreOffice"):
        convert_docx_to_pdf(b"PK")


def test_supply_contract_pdf_converter_returns_mocked_bytes(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import subprocess

    from app.services.supply_contract_service import convert_docx_to_pdf

    def fake_run(cmd, timeout, capture_output, check):
        assert timeout == 60
        assert "--convert-to" in cmd
        assert "pdf" in cmd
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        (outdir / "document.pdf").write_bytes(b"%PDF-1.4 mocked")
        return subprocess.CompletedProcess(cmd, 0, b"", b"")

    monkeypatch.setattr(
        "app.services.supply_contract_service.shutil.which",
        lambda name: "/usr/bin/soffice" if name == "soffice" else None,
    )
    monkeypatch.setattr("app.services.supply_contract_service.subprocess.run", fake_run)

    assert convert_docx_to_pdf(b"PK") == b"%PDF-1.4 mocked"


_EDO_URL = "/api/v1/commercial/archive/1/supply-contract/edo-agreement"
_LIBREOFFICE_DETAIL = "Не удалось собрать PDF. На сервере недоступен LibreOffice."
_CONVERTER_PDF = b"%PDF-1.4 agreement"


def _db_with_contract_1028(tmp_path: Path) -> str:
    import sqlite3

    from core.kp_db_common import _connect
    from core.supply_contract import CANCELLED_STATUS
    from tests.test_supply_contract import (
        ADMIN,
        _buyer,
        _fresh_db,
        _insert_contract,
        _seed_counterparty,
        _seed_offer,
        _service,
    )

    db_path = _fresh_db(tmp_path, "edo-http.db")
    with _connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        old_id = _seed_counterparty(conn, "00-old")
        client_id = _seed_counterparty(conn, "00-new")
        _insert_contract(
            conn,
            counterparty_id=old_id,
            number="1027/09/26",
            status=CANCELLED_STATUS,
        )
        _seed_offer(conn, kp_id=1, counterparty_id=client_id)
    created = _service(db_path).create_for_kp(1, _buyer(okved="  "), user=ADMIN)
    assert created["number"] == "1028/09/26"
    assert created["okved"] is None
    return db_path


def _edo_client(db_path: str, monkeypatch: pytest.MonkeyPatch) -> CsrfAwareTestClient:
    from app.services.supply_contract_service import SupplyContractService

    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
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
    app = create_app()
    app.dependency_overrides[get_supply_contract_service] = lambda: SupplyContractService(
        db_path=db_path
    )
    return CsrfAwareTestClient(app)


def _admin_cookie() -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": 1, "username": "admin", "role": "admin"},
            ttl_seconds=300,
        )
    }


def _block_soffice(monkeypatch: pytest.MonkeyPatch) -> None:
    def fail_run(*_args: object, **_kwargs: object) -> None:
        raise AssertionError("soffice must not run")

    monkeypatch.setattr(
        "app.services.supply_contract_service.shutil.which",
        lambda _name: None,
    )
    monkeypatch.setattr("app.services.supply_contract_service.subprocess.run", fail_run)


def _stub_soffice(monkeypatch: pytest.MonkeyPatch, pdf: bytes) -> None:
    import subprocess

    def fake_run(cmd, timeout, capture_output, check):
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        (outdir / "document.pdf").write_bytes(pdf)
        return subprocess.CompletedProcess(cmd, 0, b"", b"")

    monkeypatch.setattr(
        "app.services.supply_contract_service.shutil.which",
        lambda name: "/usr/bin/soffice" if name == "soffice" else None,
    )
    monkeypatch.setattr("app.services.supply_contract_service.subprocess.run", fake_run)


def test_saved_contract_agreement_docx_omits_blank_okved(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from tests.test_edo_agreement_docx import _TEMPLATE, _docx_text

    db_path = _db_with_contract_1028(tmp_path)
    _block_soffice(monkeypatch)
    client = _edo_client(db_path, monkeypatch)

    response = client.get(_EDO_URL, cookies=_admin_cookie())

    assert response.status_code == 200
    text = _docx_text(response.content)
    blank = _docx_text(_TEMPLATE.read_bytes())
    assert response.content.startswith(b"PK")
    assert response.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    assert 'filename="soglashenie-edo-1028-09-26.docx"' in response.headers["content-disposition"]
    assert "is-ag@mail.ru" in text
    assert "Ярославль" in text
    assert "ОКВЭД 23.61" in text
    assert text.count("ОКВЭД") == blank.count("ОКВЭД")
    assert "{{" not in text


def test_saved_contract_agreement_pdf_uses_converter_bytes_and_spec_filename(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    db_path = _db_with_contract_1028(tmp_path)
    _stub_soffice(monkeypatch, _CONVERTER_PDF)
    client = _edo_client(db_path, monkeypatch)

    response = client.get(f"{_EDO_URL}?format=pdf", cookies=_admin_cookie())

    assert response.status_code == 200
    assert response.content == _CONVERTER_PDF
    assert response.headers["content-type"].startswith("application/pdf")
    assert 'filename="soglashenie-edo-1028-09-26.pdf"' in response.headers["content-disposition"]
    assert not response.content.startswith(b"PK")


def test_saved_contract_agreement_pdf_without_soffice_is_503_not_docx(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    db_path = _db_with_contract_1028(tmp_path)
    _block_soffice(monkeypatch)
    client = _edo_client(db_path, monkeypatch)

    response = client.get(f"{_EDO_URL}?format=pdf", cookies=_admin_cookie())

    assert response.status_code == 503
    assert response.json()["detail"] == _LIBREOFFICE_DETAIL
    assert response.headers["content-type"].startswith("application/json")
    assert not response.content.startswith(b"PK")


_SPEC_XLSX_MEDIA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_SPEC_PDF = b"%PDF-1.4 specification"


def _specification_file_client(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> tuple[CsrfAwareTestClient, int]:
    from tests.test_specification_archive import (
        ADMIN,
        _active_contract,
        _choice,
        _forbid_invoice_guids,
        _seed_plate,
        _service,
    )

    monkeypatch.setattr(
        "app.services.archive_service.SupplyContractRepository.get_active_by_counterparty",
        _active_contract,
    )
    monkeypatch.setattr(
        "app.services.archive_service.assert_invoice_guids",
        _forbid_invoice_guids,
    )
    db_path, kp_id = _seed_plate(tmp_path, counterparty_id=5, qty=2, unit_price=1000)
    service = _service(db_path, tmp_path)
    service._today_override = "2026-09-18"
    service.save_specification(kp_id, _choice(), user=ADMIN)
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "tester",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_archive_service] = lambda: service
    return CsrfAwareTestClient(app), kp_id


def _tester_cookie() -> dict[str, str]:
    return {
        "app_session": create_session_token(
            {"id": 1, "username": "tester", "role": "admin"},
            ttl_seconds=300,
        )
    }


def test_specification_file_without_format_stays_xlsx(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _block_soffice(monkeypatch)
    client, kp_id = _specification_file_client(tmp_path, monkeypatch)

    response = client.get(
        f"/api/v1/commercial/archive/{kp_id}/specification/file",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    assert response.content.startswith(b"PK")
    assert response.headers["content-type"].startswith(_SPEC_XLSX_MEDIA)
    assert ".xlsx" in response.headers["content-disposition"]


def test_specification_file_pdf_returns_application_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _stub_soffice(monkeypatch, _SPEC_PDF)
    client, kp_id = _specification_file_client(tmp_path, monkeypatch)

    response = client.get(
        f"/api/v1/commercial/archive/{kp_id}/specification/file?format=pdf",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    assert response.content == _SPEC_PDF
    assert response.headers["content-type"].startswith("application/pdf")
    assert ".pdf" in response.headers["content-disposition"]
    assert not response.content.startswith(b"PK")


def test_specification_file_pdf_without_soffice_is_503_not_xlsx(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _block_soffice(monkeypatch)
    client, kp_id = _specification_file_client(tmp_path, monkeypatch)

    response = client.get(
        f"/api/v1/commercial/archive/{kp_id}/specification/file?format=pdf",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 503
    assert response.json()["detail"] == _LIBREOFFICE_DETAIL
    assert response.headers["content-type"].startswith("application/json")
    assert not response.content.startswith(b"PK")


def _companions_client(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *,
    opened: dict,
    rows: list[dict],
) -> CsrfAwareTestClient:
    from app.services.archive_service import ArchiveService

    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.return_value = opened
    repository.list_by_status.return_value = rows
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "tester",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    service = ArchiveService(repository=repository, outputs_dir=tmp_path)
    app.dependency_overrides[get_archive_service] = lambda: service
    return CsrfAwareTestClient(app)


def _companion_http_row(kp_id: int, **extra: object) -> dict:
    base = {
        "kp_id": kp_id,
        "customer_name": f"Клиент {kp_id}",
        "order_number_1c": f"СЧ-{kp_id}",
        "status": "на согласовании",
        "paid_at": "2026-09-28T10:00:00",
        "product_type": "plates",
        "specification_json": (
            '{"payment":"prepay_100","term":"by_date","term_date":"2026-10-01",'
            '"delivery":"pickup","spec_date":"2026-09-18","composition_hash":"x"}'
        ),
        "counterparty_id": 15,
        "plates": [{"length_m": 10, "qty": 1}],
        "owner_user_id": 1,
    }
    base.update(extra)
    return base


def test_production_companions_returns_ready_plates(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """HTTP-список: плиты и пустой тип, без чужих типов и серого гейта."""
    from core.production.promise_buckets import estimate_tracks

    spec_stale = (
        '{"payment":"custom","term":"by_date","term_date":"2026-10-01",'
        '"delivery":"pickup","spec_date":"2026-09-18",'
        '"custom_text":"Два транша по договорённости сторон.",'
        '"composition_hash":"stale"}'
    )
    opened = _companion_http_row(25)
    http = _companions_client(
        tmp_path,
        monkeypatch,
        opened=opened,
        rows=[
            _companion_http_row(30),
            opened,
            _companion_http_row(12),
            _companion_http_row(20, product_type=""),
            _companion_http_row(18, counterparty_id=None, customer_name="Без контрагента"),
            _companion_http_row(40, product_type="mixed"),
            _companion_http_row(41, product_type="piles"),
            _companion_http_row(42, product_type="steps"),
            _companion_http_row(43, product_type="marches"),
            _companion_http_row(44, product_type="bridge_piles"),
            _companion_http_row(45, product_type="composite_piles"),
            _companion_http_row(46, product_type="fbs"),
            _companion_http_row(50, order_number_1c=""),
            _companion_http_row(51, paid_at=None),
            _companion_http_row(52, specification_json=None),
            _companion_http_row(53, specification_json=spec_stale),
            _companion_http_row(54, status="в работе"),
        ],
    )

    response = http.get(
        "/api/v1/commercial/archive/25/production-companions",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    body = response.json()
    assert [item["kp_id"] for item in body] == [25, 12, 18, 20, 30]
    assert body[0]["locked"] is True
    assert all(item["locked"] is False for item in body[1:])
    assert body[0]["customer_name"] == "Клиент 25"
    assert body[0]["order_number_1c"] == "СЧ-25"
    assert body[0]["tracks"] == estimate_tracks(10)
    assert body[2]["customer_name"] == "Без контрагента"


def test_production_companions_empty_for_open_mixed(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    opened = _companion_http_row(7, product_type="mixed", customer_name="Смесь")
    http = _companions_client(
        tmp_path,
        monkeypatch,
        opened=opened,
        rows=[opened, _companion_http_row(8)],
    )

    response = http.get(
        "/api/v1/commercial/archive/7/production-companions",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    assert response.json() == []


def _preview_http(
    db_path: str,
    monkeypatch: pytest.MonkeyPatch,
) -> CsrfAwareTestClient:
    from app.services.promise_service import PromiseService

    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    get_settings.cache_clear()
    patch_auth_users(
        monkeypatch,
        [
            {
                "id": 1,
                "username": "tester",
                "role": "admin",
                "manager_id": None,
                "is_active": 1,
                "created_at": "2026-01-01 00:00:00",
                "session_version": 0,
            }
        ],
    )
    app = create_app()
    app.dependency_overrides[get_promise_service] = lambda: PromiseService(
        db_path=db_path,
        occupancy_loader=lambda: {},
        today=date(2026, 9, 2),
        is_workday=lambda day: day.weekday() < 5,
        week_count=3,
    )
    return CsrfAwareTestClient(app)


def test_production_company_preview_returns_sum_day(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _seed_ready_plate
    from core.kp_db_common import _connect

    db_path = _fresh_db(tmp_path, "preview.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M * 4)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M * 4)
        conn.commit()
    http = _preview_http(db_path, monkeypatch)

    response = http.get(
        "/api/v1/commercial/archive/1/production-company-preview?kp_ids=2,2,1",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    body = response.json()
    assert body["tracks"] == 8
    assert body["solo_date"] == "2026-09-07"
    assert body["pour_days"] == [
        {"date": "2026-09-03", "tracks": 3},
        {"date": "2026-09-04", "tracks": 3},
        {"date": "2026-09-07", "tracks": 2},
    ]


def test_production_company_preview_foreign_type_is_400(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _promise_count, _seed_ready_plate
    from core.kp_db_common import _connect

    db_path = _fresh_db(tmp_path, "preview-400.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        _seed_ready_plate(conn, 2, length_m=MAX_TRACK_LENGTH_M, product_type="piles")
        conn.commit()
    before = _promise_count(db_path)
    http = _preview_http(db_path, monkeypatch)

    response = http.get(
        "/api/v1/commercial/archive/1/production-company-preview?kp_ids=2",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 400
    assert _promise_count(db_path) == before


def test_promise_hold_body_uses_the_field_date(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.kp_db_common import _connect
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _seed_ready_plate, _service

    db_path = _fresh_db(tmp_path, "hold-date.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    week_end = _service(db_path).get_quote(1, user={"id": 1, "role": "admin"}).window
    assert week_end is not None
    http = _preview_http(db_path, monkeypatch)

    response = http.post(
        "/api/v1/commercial/archive/1/promise-hold",
        json={"execution_terms": "10.09.2026"},
        cookies=_tester_cookie(),
    )

    assert response.status_code == 201
    assert response.json()["promised_date"] == "2026-09-10"
    assert response.json()["promised_date"] != week_end.promised_date.isoformat()
    with _connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = 1"
        ).fetchone()[0]
    assert status == "на согласовании"


def test_promise_hold_without_body_uses_week_end(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.kp_db_common import _connect
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _seed_ready_plate, _service

    db_path = _fresh_db(tmp_path, "hold-week.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    week_end = _service(db_path).get_quote(1, user={"id": 1, "role": "admin"}).window
    assert week_end is not None
    http = _preview_http(db_path, monkeypatch)

    response = http.post(
        "/api/v1/commercial/archive/1/promise-hold",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 201
    assert response.json()["promised_date"] == week_end.promised_date.isoformat()


def test_promise_hold_no_room_is_409_and_writes_nothing(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.kp_db_common import _connect
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _promise_count, _seed_ready_plate

    db_path = _fresh_db(tmp_path, "hold-409.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    http = _preview_http(db_path, monkeypatch)

    response = http.post(
        "/api/v1/commercial/archive/1/promise-hold",
        json={"execution_terms": "05.09.2026"},
        cookies=_tester_cookie(),
    )

    assert response.status_code == 409
    assert response.json()["detail"]["code"] == "promise_no_room"
    assert _promise_count(db_path) == 0


def test_promise_hold_delete_releases_and_keeps_status(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from core.kp_db_common import _connect
    from core.production_capacity import MAX_TRACK_LENGTH_M
    from tests.test_promise_service import _fresh_db, _seed_ready_plate

    db_path = _fresh_db(tmp_path, "hold-delete.db")
    with _connect(db_path) as conn:
        _seed_ready_plate(conn, 1, length_m=MAX_TRACK_LENGTH_M)
        conn.commit()
    http = _preview_http(db_path, monkeypatch)
    created = http.post(
        "/api/v1/commercial/archive/1/promise-hold",
        json={"execution_terms": "10.09.2026"},
        cookies=_tester_cookie(),
    )
    assert created.status_code == 201

    response = http.delete(
        "/api/v1/commercial/archive/1/promise-hold",
        cookies=_tester_cookie(),
    )

    assert response.status_code == 200
    assert response.json()["status"] == "released"
    with _connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = 1"
        ).fetchone()[0]
        kind = conn.execute(
            "SELECT kind, status FROM kp_promise WHERE kp_id = 1"
        ).fetchone()
    assert status == "на согласовании"
    assert tuple(kind) == ("hold", "released")



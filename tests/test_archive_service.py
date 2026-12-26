from __future__ import annotations

import asyncio
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock

import pytest

from app.services.archive_service import (
    ArchiveNotFoundError,
    ArchiveService,
    ArchiveValidationError,
)
from app.services.counterparties_service import CounterpartyValidationError
from core.cargo_delivery_pricing import (
    delivery_service_charge_rub,
    total_order_cargo_weight_kg,
)
from core.kp_plate_weight import resolve_kp_line_weight_kg

ADMIN = {"id": 1, "role": "admin"}


@pytest.fixture(autouse=True)
def _allow_active_client(monkeypatch: pytest.MonkeyPatch) -> None:
    def _require(self, cid):  # noqa: ANN001
        if cid is None:
            raise CounterpartyValidationError("Контрагент не найден в справочнике")
        return {"id": int(cid), "name": "ООО Тест", "inn": None, "kpp": None}

    monkeypatch.setattr(
        "app.services.archive_service.CounterpartiesService.require_active_client",
        _require,
    )


def _make_raw(**overrides: Any) -> dict:
    base = {
        "kp_id": 42,
        "creation_date": "01.03.2026",
        "customer_name": "ООО Тест",
        "manager_name": "Иван Иванов",
        "discount_percent": 5.0,
        "subtotal": 1000.0,
        "vat_amount": 220.0,
        "total_amount": 1220.0,
        "logistics_cost": 0.0,
        "delivery_conditions": "Самовывоз",
        "payment_conditions": "100% предоплата",
        "execution_terms": "",
        "status": "в архиве",
        "owner_user_id": 1,
        "counterparty_id": 15,
        "plates": [
            {
                "position_number": 1,
                "plate_name": "ПБ 78-12-8п",
                "length_m": 7.8,
                "width_m": 1.2,
                "qty": 2,
                "load_class": 800,
                "unit_price": 500.0,
                "discounted_price": 475.0,
                "unit_weight": 1000,
                "total_weight": 2000,
            }
        ],
    }
    base.update(overrides)
    return base


def _passthrough_promise_service(repository: MagicMock) -> MagicMock:
    stub = MagicMock()

    def _commit(kp_id, execution_terms, kp_ids=(), *, user, gate=None):
        from core.kp.offers_write import commit_move_to_production

        return commit_move_to_production(kp_id, execution_terms, repository.db_path)

    stub.commit_company_move.side_effect = _commit
    return stub


def _make_service(
    repository: MagicMock,
    tmp_path: Path,
    promise_service: MagicMock | None = None,
) -> ArchiveService:
    repository.db_path = str(tmp_path / "plita.db")
    return ArchiveService(
        repository=repository,
        outputs_dir=tmp_path,
        promise_service=promise_service or _passthrough_promise_service(repository),
    )


def test_list_offers_for_archived_skips_completion(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.list_by_section.return_value = [_make_raw()]
    service = _make_service(repository, tmp_path)

    items = service.list_offers("archived", user=ADMIN)

    assert len(items) == 1
    assert items[0].kp_id == 42
    assert items[0].product_type == "plates"
    assert items[0].counterparty_id == 15
    assert items[0].completion_percentage is None
    repository.get_completion_percentage.assert_not_called()
    repository.list_by_section.assert_called_once_with("archived", product_type="all")


def test_list_offers_for_production_includes_completion(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.list_by_section.return_value = [_make_raw(status="в работе")]
    repository.get_completion_percentage.return_value = {"percentage": 42.5}
    service = _make_service(repository, tmp_path)

    items = service.list_offers("in_production", user=ADMIN)

    assert items[0].completion_percentage == pytest.approx(42.5)
    repository.get_completion_percentage.assert_called_once_with(42)


def test_get_details_raises_when_missing(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = None
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveNotFoundError):
        service.get_details(999, user=ADMIN)


def test_get_details_mixed_cargo_weight_uses_plates_only_helper(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """MNA-303: archive details cargo_kg ignores non-plates (plates-only helper)."""
    plate_line = {
        "name": "ПБ 60-12-8п",
        "product_type": "plates",
        "qty": 2,
        "length_m": 1.0,
        "width_m": 1.0,
        "unit_price": 100.0,
    }
    pile_line = {
        "name": "С120.35-12",
        "mark": "С120.35-12",
        "product_type": "piles",
        "qty": 10,
        "length_m": 3.0,
        "width_m": 0.3,
        "unit_price": 1000.0,
    }
    mixed_order = [plate_line, pile_line]
    plates_only_kg = total_order_cargo_weight_kg(
        mixed_order, product_types={"plates"}
    )
    all_lines_kg = total_order_cargo_weight_kg(mixed_order)
    assert plates_only_kg > 0.0
    assert all_lines_kg > plates_only_kg
    assert resolve_kp_line_weight_kg(pile_line)[1] > 0.0

    monkeypatch.setattr(
        "app.services.archive_service.order_data_from_kp_info",
        lambda _raw: mixed_order,
    )

    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(
        # Header type stays schema-valid; mixed composition via order_data spy.
        product_type="plates",
        logistics_cost=500.0,
        plates=[
            {
                "position_number": 1,
                "plate_name": "ПБ 60-12-8п",
                "length_m": 1.0,
                "width_m": 1.0,
                "qty": 2,
                "load_class": 800,
                "unit_price": 100.0,
                "discounted_price": 100.0,
                "unit_weight": 0.0,
                "total_weight": 0.0,
                "product_type": "plates",
                "line_id": "ln_plate",
            }
        ],
        piles=[
            {
                "position_number": 2,
                "mark": "С120.35-12",
                "concrete_grade": "B25",
                "qty": 10,
                "unit_price": 1000.0,
                "discounted_price": 1000.0,
                "product_type": "piles",
                "line_id": "ln_pile",
            }
        ],
    )
    service = _make_service(repository, tmp_path)

    details = service.get_details(42, user=ADMIN)

    assert details.total_cargo_weight_kg == pytest.approx(plates_only_kg)
    assert details.total_cargo_weight_kg != pytest.approx(all_lines_kg)
    assert details.delivery_service_total_rub == pytest.approx(
        delivery_service_charge_rub(500.0, plates_only_kg)
    )


def test_get_details_mixed_cargo_calls_helper_with_plates_filter(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """MNA-303: _to_details must pass product_types={'plates'} into cargo helper."""
    captured: dict[str, object] = {}

    def _spy_cargo(order_data, product_types=None):  # type: ignore[no-untyped-def]
        captured["product_types"] = product_types
        return 1234.5

    monkeypatch.setattr(
        "app.services.archive_service.total_order_cargo_weight_kg",
        _spy_cargo,
    )
    monkeypatch.setattr(
        "app.services.archive_service.order_data_from_kp_info",
        lambda _raw: [
            {"name": "ПБ", "product_type": "plates", "qty": 1, "length_m": 1, "width_m": 1},
            {"name": "С30", "product_type": "piles", "qty": 1, "length_m": 3, "width_m": 0.3},
        ],
    )

    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(
        product_type="plates",
        piles=[{"position_number": 2, "mark": "С30", "qty": 1, "concrete_grade": "B25"}],
    )
    service = _make_service(repository, tmp_path)

    details = service.get_details(42, user=ADMIN)

    assert captured.get("product_types") == {"plates"}
    assert details.total_cargo_weight_kg == pytest.approx(1234.5)


def test_update_discount_out_of_range(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw()
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError):
        service.update_discount(1, 150, user=ADMIN)


def test_update_discount_not_found(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw()
    repository.update_discount.return_value = False
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveNotFoundError):
        service.update_discount(1, 10, user=ADMIN)


def test_update_logistics_cost_not_found(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw()
    repository.update_logistics_cost.return_value = False
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveNotFoundError):
        service.update_logistics_cost(1, 100.0, user=ADMIN)


def test_update_logistics_cost_calls_repository_and_returns_details(tmp_path: Path) -> None:
    """После успешного апдейта возвращаются детали с logistics_cost из свежего снимка БД (get_by_id)."""
    repository = MagicMock()
    repository.update_logistics_cost.return_value = True
    repository.get_by_id.return_value = _make_raw(
        discount_percent=0.0,
        subtotal=607.0,
        vat_amount=143.0,
        total_amount=750.0,
        logistics_cost=100.0,
        plates=[
            {
                "position_number": 1,
                "plate_name": "ПБ",
                "length_m": 1.0,
                "width_m": 1.0,
                "qty": 65,
                "load_class": 800,
                "unit_price": 10.0,
                "discounted_price": 10.0,
                "unit_weight": 0.0,
                "total_weight": 0.0,
            }
        ],
    )
    service = _make_service(repository, tmp_path)

    details = service.update_logistics_cost(42, 100.0, user=ADMIN)

    repository.update_logistics_cost.assert_called_once_with(
        42, 100.0, pile_logistics_cost=None, pile_trip_overrides=None
    )
    assert details.logistics_cost == 100.0
    assert details.finance.total_amount == 750.0
    assert details.delivery_service_total_rub == pytest.approx(100.0)


def test_move_to_production_requires_active_client(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _approval_raw(counterparty_id=None)
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="не найден"):
        service.move_to_production(42, "5 дней", user=ADMIN)
    repository.update_status.assert_not_called()


def test_move_to_production_requires_archived_status(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(status="в работе")
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError):
        service.move_to_production(42, "5 дней", user=ADMIN)


def _approval_raw(**overrides: Any) -> dict:
    base = _make_raw(
        status="на согласовании",
        paid_at="2026-09-28T10:00:00",
        order_number_1c="ЯР-1",
        specification_json=(
            '{"payment":"prepay_100","term":"by_date","term_date":"2026-10-01",'
            '"delivery":"pickup","spec_date":"2026-09-18","composition_hash":"x"}'
        ),
    )
    base.update(overrides)
    return base


def test_move_to_production_refuses_archive_status(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _approval_raw(
        status="в архиве",
        paid_at="2026-09-28T10:00:00",
        order_number_1c="ЯР-1",
    )
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="на согласовании"):
        service.move_to_production(42, "5 дней", user=ADMIN)


def test_payment_without_number_does_not_move_to_production(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _approval_raw(order_number_1c=None)
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="номер"):
        service.move_to_production(42, "5 дней", user=ADMIN)


def test_number_without_payment_does_not_move_to_production(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _approval_raw(paid_at=None)
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="оплат"):
        service.move_to_production(42, "5 дней", user=ADMIN)


def test_set_payment_marks_and_clears_only_on_approval(tmp_path: Path) -> None:
    repository = MagicMock()
    raw = _approval_raw(paid_at=None, order_number_1c=None)
    repository.get_by_id.return_value = raw

    def _set(_kp_id: int, paid_at: str | None) -> bool:
        raw["paid_at"] = paid_at
        return True

    repository.set_paid_at.side_effect = _set
    service = _make_service(repository, tmp_path)

    marked = service.set_payment(42, paid=True, user=ADMIN)
    assert marked.paid_at
    cleared = service.set_payment(42, paid=False, user=ADMIN)
    assert cleared.paid_at is None


def test_set_payment_unmark_refuses_outside_approval(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(
        status="в работе",
        paid_at="2026-09-28T10:00:00",
    )
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="на согласовании"):
        service.set_payment(42, paid=False, user=ADMIN)
    repository.set_paid_at.assert_not_called()


def test_move_to_production_happy_path(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.side_effect = [
        _approval_raw(),
        _make_raw(status="в работе", execution_terms="01.04.2026"),
    ]
    commit = MagicMock(return_value=2)
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production", commit
    )
    monkeypatch.setattr(
        "app.services.archive_service.ArchiveService._load_occupancy",
        staticmethod(lambda: {}),
    )
    service = _make_service(repository, tmp_path)
    service._today_override = "2026-03-01"

    details = service.move_to_production(42, "01.04.2026", user=ADMIN)

    assert details.status == "в работе"
    assert details.execution_terms == "01.04.2026"
    assert commit.call_args.args[:3] == (42, "01.04.2026", repository.db_path)


def test_move_to_production_blocks_before_promised_date(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from datetime import date

    from app.services.promise_service import PromiseGateError

    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.return_value = _approval_raw()
    commit = MagicMock(return_value=2)
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production", commit
    )
    promise_service = MagicMock()
    promise_service.commit_company_move.side_effect = PromiseGateError(
        "Срок раньше ближайшей возможной даты 06.03.2026.",
        earliest=date(2026, 3, 6),
    )
    service = _make_service(repository, tmp_path, promise_service=promise_service)

    with pytest.raises(ArchiveValidationError, match="06.03.2026"):
        service.move_to_production(42, "2026-03-03", user=ADMIN)

    commit.assert_not_called()


def test_move_to_production_normalizes_iso_date(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.side_effect = [
        _approval_raw(),
        _make_raw(status="в работе", execution_terms="05.06.2026"),
    ]
    commit = MagicMock(return_value=1)
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production", commit
    )
    monkeypatch.setattr(
        "app.services.archive_service.ArchiveService._load_occupancy",
        staticmethod(lambda: {}),
    )
    service = _make_service(repository, tmp_path)
    service._today_override = "2026-03-01"

    service.move_to_production(42, "2026-06-05", user=ADMIN)

    assert commit.call_args.args[:3] == (42, "05.06.2026", repository.db_path)


def test_move_to_production_normalizes_ddmmyyyy(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.side_effect = [
        _approval_raw(),
        _make_raw(status="в работе", execution_terms="05.06.2026"),
    ]
    commit = MagicMock(return_value=1)
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production", commit
    )
    monkeypatch.setattr(
        "app.services.archive_service.ArchiveService._load_occupancy",
        staticmethod(lambda: {}),
    )
    service = _make_service(repository, tmp_path)
    service._today_override = "2026-03-01"

    service.move_to_production(42, "05.06.2026", user=ADMIN)

    assert commit.call_args.args[:3] == (42, "05.06.2026", repository.db_path)


def test_move_to_production_normalizes_five_days(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from datetime import datetime as dt_cls

    base = dt_cls(2026, 5, 31, 12, 0, 0)

    class FixedNowDatetime(dt_cls):
        @classmethod
        def now(cls, tz=None):
            return cls(base.year, base.month, base.day, base.hour, base.minute, base.second)

    monkeypatch.setattr("core.execution_terms.datetime", FixedNowDatetime)
    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.side_effect = [
        _approval_raw(),
        _make_raw(status="в работе", execution_terms="05.06.2026"),
    ]
    commit = MagicMock(return_value=1)
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production", commit
    )
    monkeypatch.setattr(
        "app.services.archive_service.ArchiveService._load_occupancy",
        staticmethod(lambda: {}),
    )
    service = _make_service(repository, tmp_path)
    service._today_override = "2026-05-31"

    service.move_to_production(42, "5 дней", user=ADMIN)

    assert commit.call_args.args[:3] == (42, "05.06.2026", repository.db_path)


def test_move_to_production_raises_archive_error_on_commit_failure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from app.services.archive_service import ArchiveError

    repository = MagicMock()
    repository.db_path = str(tmp_path / "plita.db")
    repository.get_by_id.return_value = _approval_raw()
    monkeypatch.setattr(
        "core.kp.offers_write.commit_move_to_production",
        MagicMock(side_effect=RuntimeError("boom")),
    )
    monkeypatch.setattr(
        "app.services.archive_service.ArchiveService._load_occupancy",
        staticmethod(lambda: {}),
    )
    service = _make_service(repository, tmp_path)
    service._today_override = "2026-03-01"

    with pytest.raises(ArchiveError, match="Не удалось перевести"):
        service.move_to_production(42, "01.04.2026", user=ADMIN)


def test_parse_execution_terms_formats() -> None:
    assert ArchiveService._parse_execution_terms("01.04.2026") == "01.04.2026"
    assert ArchiveService._parse_execution_terms("2026-04-01") == "01.04.2026"
    result_days = ArchiveService._parse_execution_terms("7 дней")
    assert len(result_days) == 10


def test_parse_execution_terms_invalid() -> None:
    with pytest.raises(ArchiveValidationError):
        ArchiveService._parse_execution_terms("")
    with pytest.raises(ArchiveValidationError):
        ArchiveService._parse_execution_terms("скоро")


def test_estimate_production(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(
        plates=[
            {"length_m": 50.0, "qty": 2},
            {"length_m": 100.0, "qty": 1},
        ]
    )
    service = _make_service(repository, tmp_path)

    estimate = service.estimate_production(42, user=ADMIN)

    assert estimate["total_length_m"] == 200.0
    assert estimate["estimated_tracks"] >= 1
    assert estimate["estimated_days"] >= 1


def test_delete_offer_not_found(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = None
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveNotFoundError):
        service.delete_offer(42, user=ADMIN)


def test_delete_offer_releases_active_promises_before_delete(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(kp_id=42)
    repository.delete.return_value = True
    promise_service = MagicMock()
    service = _make_service(repository, tmp_path, promise_service=promise_service)

    service.delete_offer(42, user=ADMIN)

    promise_service.release_on_delete.assert_called_once_with(42)
    repository.delete.assert_called_once_with(42)


def test_generate_document_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw()
    service = _make_service(repository, tmp_path)

    class FakeBuffer:
        def getvalue(self) -> bytes:
            return b"%PDF-FAKE"

    fake_pdf = MagicMock(return_value=FakeBuffer())
    monkeypatch.setattr(
        "app.services.archive_service.generate_commercial_offer_pdf",
        fake_pdf,
    )

    path = asyncio.run(service.generate_document(42, "pdf", user=ADMIN))

    assert path.exists()
    assert path.name == "КП_42.pdf"
    assert path.read_bytes() == b"%PDF-FAKE"
    fake_pdf.assert_called_once()
    call_kwargs = fake_pdf.call_args.kwargs
    assert call_kwargs["delivery_conditions"] == "Самовывоз"
    assert call_kwargs["payment_conditions"] == "100% предоплата"


def test_generate_document_rejects_empty_plates(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(plates=[])
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError):
        asyncio.run(service.generate_document(42, "xlsx", user=ADMIN))


def test_generate_document_rejects_awaiting_price(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(status="ждёт цену")
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="Файл появится после цены"):
        asyncio.run(service.generate_document(42, "pdf", user=ADMIN))


def test_move_to_production_rejects_awaiting_price(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(status="ждёт цену", paid_at="2026-03-01")
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="на согласовании"):
        service.move_to_production(42, "01.04.2026", user=ADMIN)


def test_export_invoice_rejects_awaiting_price(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(status="ждёт цену")
    service = _make_service(repository, tmp_path)

    with pytest.raises(ArchiveValidationError, match="в архиве"):
        service.export_invoice(42, user=ADMIN)
    repository.commit_invoice_snapshot.assert_not_called()


def test_search_by_number_found(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = _make_raw(kp_id=42)
    service = _make_service(repository, tmp_path)

    result = service.search(user=ADMIN, kp_id=42)

    assert result.mode == "number"
    assert result.total == 1
    assert result.items[0].kp_id == 42
    assert result.truncated is False


def test_search_by_number_not_found(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.get_by_id.return_value = None
    service = _make_service(repository, tmp_path)

    result = service.search(user=ADMIN, kp_id=999)

    assert result.mode == "number"
    assert result.total == 0
    assert result.items == []


def test_search_by_customer_delegates_to_repository(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.search_by_customer_name.return_value = (
        [_make_raw(kp_id=10, customer_name="ООО Ромашка")],
        1,
    )
    service = _make_service(repository, tmp_path)

    result = service.search(user=ADMIN, customer="Ромашка")

    assert result.mode == "customer"
    assert result.total == 1
    assert result.items[0].customer_name == "ООО Ромашка"
    assert result.truncated is False
    repository.search_by_customer_name.assert_called_once_with("Ромашка", limit=50)


def test_search_by_customer_truncated_flag(tmp_path: Path) -> None:
    repository = MagicMock()
    repository.search_by_customer_name.return_value = (
        [_make_raw(kp_id=i) for i in range(50)],
        60,
    )
    service = _make_service(repository, tmp_path)

    result = service.search(user=ADMIN, customer="Тест")

    assert result.truncated is True
    assert result.total == 60
    assert len(result.items) == 50


# --- MNA-602: multi badges (product_types) + filter «contains type» -------------


def test_archive_offer_list_item_schema_has_product_types() -> None:
    """MNA-602 / Q3: list DTO exposes product_types for N type badges."""
    from app.schemas.archive import ArchiveOfferListItem

    assert "product_types" in ArchiveOfferListItem.model_fields, (
        "ArchiveOfferListItem.product_types missing (MNA-602)"
    )
    item = ArchiveOfferListItem(
        kp_id=7,
        product_types=["plates", "piles"],
    )
    assert item.product_types == ["plates", "piles"]


def test_list_offers_mono_serializes_single_product_types(tmp_path: Path) -> None:
    """MNA-602: mono KP → product_types is a one-element list matching product_type."""
    from app.schemas.archive import ArchiveOfferListItem

    assert "product_types" in ArchiveOfferListItem.model_fields

    repository = MagicMock()
    repository.list_by_section.return_value = [_make_raw(product_type="piles")]
    service = _make_service(repository, tmp_path)

    items = service.list_offers("archived", user=ADMIN)

    assert len(items) == 1
    assert items[0].product_type == "piles"
    assert items[0].product_types == ["piles"]


def test_list_offers_mixed_serializes_product_types_badges(tmp_path: Path) -> None:
    """MNA-602 / Q3: mixed KP list row carries all present types for badges."""
    from app.schemas.archive import ArchiveOfferListItem

    assert "product_types" in ArchiveOfferListItem.model_fields

    repository = MagicMock()
    repository.list_by_section.return_value = [
        _make_raw(
            kp_id=42,
            product_type="mixed",
            product_types=["plates", "piles"],
            plates=[
                {
                    "position_number": 1,
                    "plate_name": "ПБ 60-12-8п",
                    "qty": 1,
                    "product_type": "plates",
                }
            ],
            piles=[
                {
                    "position_number": 2,
                    "mark": "С120.35-12",
                    "qty": 2,
                    "concrete_grade": "B25",
                    "product_type": "piles",
                }
            ],
        )
    ]
    service = _make_service(repository, tmp_path)

    items = service.list_offers("archived", user=ADMIN)

    assert len(items) == 1
    assert set(items[0].product_types) == {"plates", "piles"}
    assert len(items[0].product_types) == 2


def test_list_offers_filter_plates_includes_mixed_with_plates(
    tmp_path: Path,
) -> None:
    """MNA-602 / Q3: product_type=plates filter is «contains type» (mixed with plates OK)."""
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from core.kp_db_schema import init_schema
    from core.kp_persistence_service import KpPersistenceService

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)

    plate_line = {
        "line_id": "ln_plate_1",
        "product_type": "plates",
        "name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 1000.0,
        "weight": 500.0,
        "concrete_grade": "М500",
    }
    pile_line = {
        "line_id": "ln_pile_1",
        "product_type": "piles",
        "product_kind": "pile",
        "name": "С120.35-12",
        "mark": "С120.35-12",
        "concrete_grade": "B25",
        "qty": 2,
        "unit_price": 100.0,
    }

    mixed_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [plate_line, {**pile_line, "line_id": "ln_pile_mixed"}],
        customer_name="Mixed with plates",
        status="в архиве",
        db_path=db_path,
    )
    piles_only_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [{**pile_line, "line_id": "ln_pile_only"}],
        customer_name="Piles only",
        status="в архиве",
        product_type="piles",
        db_path=db_path,
    )
    plates_only_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [{**plate_line, "line_id": "ln_plate_only"}],
        customer_name="Plates only",
        status="в архиве",
        db_path=db_path,
    )

    service = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path / "out",
    )
    items = service.list_offers("archived", product_type="plates", user=ADMIN)
    ids = {item.kp_id for item in items}

    assert mixed_id in ids, "mixed-with-plates must pass filter product_type=plates"
    assert plates_only_id in ids
    assert piles_only_id not in ids


def test_list_offers_filter_piles_includes_mixed_with_piles(
    tmp_path: Path,
) -> None:
    """MNA-602: product_type=piles also uses contains-type (mixed with piles included)."""
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from core.kp_db_schema import init_schema
    from core.kp_persistence_service import KpPersistenceService

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)

    plate_line = {
        "line_id": "ln_plate_1",
        "product_type": "plates",
        "name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 1000.0,
        "weight": 500.0,
        "concrete_grade": "М500",
    }
    pile_line = {
        "line_id": "ln_pile_1",
        "product_type": "piles",
        "product_kind": "pile",
        "name": "С120.35-12",
        "mark": "С120.35-12",
        "concrete_grade": "B25",
        "qty": 2,
        "unit_price": 100.0,
    }

    mixed_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [plate_line, pile_line],
        customer_name="Mixed with piles",
        status="в архиве",
        db_path=db_path,
    )
    plates_only_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [{**plate_line, "line_id": "ln_plate_only"}],
        customer_name="Plates only",
        status="в архиве",
        db_path=db_path,
    )

    service = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path / "out",
    )
    items = service.list_offers("archived", product_type="piles", user=ADMIN)
    ids = {item.kp_id for item in items}

    assert mixed_id in ids, "mixed-with-piles must pass filter product_type=piles"
    assert plates_only_id not in ids


def test_list_offers_mixed_from_db_exposes_product_types(
    tmp_path: Path,
) -> None:
    """MNA-602: real mixed KP list row exposes product_types for UI badges."""
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from app.schemas.archive import ArchiveOfferListItem
    from core.kp_db_schema import init_schema
    from core.kp_persistence_service import KpPersistenceService

    assert "product_types" in ArchiveOfferListItem.model_fields

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)

    mixed_id = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [
            {
                "line_id": "ln_plate_1",
                "product_type": "plates",
                "name": "ПБ 60-12-8п",
                "length_m": 6.0,
                "width_m": 1.2,
                "load_class": 800,
                "qty": 1,
                "unit_price": 1000.0,
                "weight": 500.0,
                "concrete_grade": "М500",
            },
            {
                "line_id": "ln_pile_1",
                "product_type": "piles",
                "product_kind": "pile",
                "name": "С120.35-12",
                "mark": "С120.35-12",
                "concrete_grade": "B25",
                "qty": 2,
                "unit_price": 100.0,
            },
        ],
        customer_name="Mixed badges",
        status="в архиве",
        db_path=db_path,
    )

    service = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path / "out",
    )
    items = service.list_offers("archived", user=ADMIN)
    item = next(row for row in items if row.kp_id == mixed_id)

    assert set(item.product_types) == {"plates", "piles"}
    assert len(item.product_types) == 2


def test_schema_invoice_warehouse_empty_reads_as_absent(tmp_path: Path) -> None:
    import sqlite3

    from app.repositories.kp_archive_repository import KpArchiveRepository
    from core.kp_db_schema import init_schema

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO KP_offers (
                kp_id, creation_date, customer_name, discount_percent,
                subtotal, vat_amount, total_amount
            ) VALUES (7, '01.03.2026', 'ООО Тест', 0, 1, 0, 1)
            """
        )
        conn.execute(
            "INSERT INTO kp_meta (kp_id, status, owner_user_id) VALUES (7, 'в архиве', 1)"
        )
        conn.commit()
    init_schema(db_path)

    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT invoice_warehouse FROM KP_offers WHERE kp_id = 7"
        ).fetchone()
        still_there = conn.execute("SELECT kp_id FROM KP_offers WHERE kp_id = 7").fetchone()
    assert row[0] in (None, "")
    assert still_there is not None

    raw = KpArchiveRepository(db_path=db_path).get_by_id(7)
    assert raw is not None
    assert not str(raw.get("invoice_warehouse") or "").strip()

    service = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path / "out",
    )
    details = service.get_details(7, user=ADMIN)
    assert details.invoice_warehouse is None


def test_schema_paid_at_and_invoice_snapshot_hash_survives_repeat(tmp_path: Path) -> None:
    import sqlite3

    from core.kp_db_schema import _init_schema_impl

    db_path = str(tmp_path / "plita.db")
    _init_schema_impl(db_path)
    _init_schema_impl(db_path)

    with sqlite3.connect(db_path) as conn:
        meta_cols = {row[1] for row in conn.execute("PRAGMA table_info(kp_meta)")}
        offer_cols = {row[1] for row in conn.execute("PRAGMA table_info(KP_offers)")}
    assert "paid_at" in meta_cols
    assert "invoice_snapshot_hash" in offer_cols


def test_on_approval_section_keeps_other_statuses_in_place(tmp_path: Path) -> None:
    from core.kp.offers_read import get_all_kp_list
    from core.kp_db_schema import init_schema
    from core.kp_persistence_service import KpPersistenceService

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    line = {
        "line_id": "ln_plate_1",
        "product_type": "plates",
        "name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 1000.0,
    }
    ids = {
        status: KpPersistenceService.save_kp_to_db(
            "12.08.2026",
            [{**line, "line_id": f"ln_{status}"}],
            customer_name=status,
            status=status,
            db_path=db_path,
        )
        for status in ("в архиве", "на согласовании", "в работе", "На СГП", "выполнено")
    }

    grouped = get_all_kp_list(db_path)

    assert {row["kp_id"] for row in grouped["archived"]} == {ids["в архиве"]}
    assert {row["kp_id"] for row in grouped["on_approval"]} == {ids["на согласовании"]}
    assert {row["kp_id"] for row in grouped["in_production"]} == {ids["в работе"], ids["На СГП"]}
    assert {row["kp_id"] for row in grouped["completed"]} == {ids["выполнено"]}
    assert all(row["status"] == "на согласовании" for row in grouped["on_approval"])


def test_archive_list_is_newest_kp_first(tmp_path: Path) -> None:
    from core.kp.offers_read import get_all_kp_list
    from core.kp_db_schema import init_schema
    from core.kp_persistence_service import KpPersistenceService

    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    line = {
        "line_id": "ln_plate_1",
        "product_type": "plates",
        "name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "unit_price": 1000.0,
    }
    older = KpPersistenceService.save_kp_to_db(
        "12.08.2026",
        [line],
        customer_name="старое",
        status="в архиве",
        db_path=db_path,
    )
    newer = KpPersistenceService.save_kp_to_db(
        "13.08.2026",
        [{**line, "line_id": "ln_plate_2"}],
        customer_name="новое",
        status="в архиве",
        db_path=db_path,
    )

    archived = get_all_kp_list(db_path)["archived"]

    assert [row["kp_id"] for row in archived] == [newer, older]


_SPEC_STALE = (
    '{"payment":"custom","term":"by_date","term_date":"2026-10-01",'
    '"delivery":"pickup","spec_date":"2026-09-18",'
    '"custom_text":"Два транша по договорённости сторон.",'
    '"composition_hash":"stale"}'
)


def _companion_raw(kp_id: int, **overrides: Any) -> dict:
    raw = _approval_raw(
        kp_id=kp_id,
        customer_name=f"Клиент {kp_id}",
        order_number_1c=f"СЧ-{kp_id}",
        product_type="plates",
        plates=[{"length_m": 10, "qty": 1}],
    )
    raw.update(overrides)
    return raw


def test_production_companions_keep_ready_plates_only(tmp_path: Path) -> None:
    """Плиты и пустой тип проходят. Чужой тип, серый гейт и контрагент — нет."""
    from core.production.promise_buckets import estimate_tracks

    opened = _companion_raw(25)
    earlier = _companion_raw(12, customer_name="Раньше")
    later = _companion_raw(30, customer_name="Позже")
    empty_type = _companion_raw(20, product_type="")
    inactive = _companion_raw(18, counterparty_id=None, customer_name="Без контрагента")
    foreign = [
        _companion_raw(40, product_type="mixed"),
        _companion_raw(41, product_type="piles"),
        _companion_raw(42, product_type="steps"),
        _companion_raw(43, product_type="marches"),
        _companion_raw(44, product_type="bridge_piles"),
        _companion_raw(45, product_type="composite_piles"),
        _companion_raw(46, product_type="fbs"),
        _companion_raw(50, order_number_1c=""),
        _companion_raw(51, paid_at=None),
        _companion_raw(52, specification_json=None),
        _companion_raw(53, specification_json=_SPEC_STALE),
        _companion_raw(54, status="в работе"),
    ]
    repository = MagicMock()
    repository.get_by_id.return_value = opened
    repository.list_by_status.return_value = [
        later,
        opened,
        earlier,
        empty_type,
        inactive,
        *foreign,
    ]
    service = _make_service(repository, tmp_path)

    result = service.list_production_companions(25, user=ADMIN)

    assert [item.kp_id for item in result] == [25, 12, 18, 20, 30]
    assert result[0].locked is True
    assert all(item.locked is False for item in result[1:])
    assert result[0].customer_name == "Клиент 25"
    assert result[0].order_number_1c == "СЧ-25"
    assert result[0].tracks == estimate_tracks(10)
    assert result[3].tracks == estimate_tracks(10)
    names = {item.kp_id: item.customer_name for item in result}
    assert names[18] == "Без контрагента"


def test_production_companions_empty_when_open_offer_is_not_plates(
    tmp_path: Path,
) -> None:
    opened = _companion_raw(7, product_type="mixed")
    repository = MagicMock()
    repository.get_by_id.return_value = opened
    repository.list_by_status.return_value = [opened, _companion_raw(8)]
    service = _make_service(repository, tmp_path)

    assert service.list_production_companions(7, user=ADMIN) == []


def test_get_details_includes_origin_plate_id_after_plan_split(tmp_path: Path) -> None:
    """H5: GET details отдаёт origin_plate_id остатка после разреза плана."""
    from app.repositories.kp_archive_repository import KpArchiveRepository
    from core import kp_db_schema
    from core.kp_db_common import _connect
    from core.kp_db_plates_planning import mark_plates_as_planned

    db_path = str(tmp_path / "plita.db")
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date, customer_name) "
            "VALUES (1, '2026-08-07', 'ООО Тест')"
        )
        cur.execute(
            "INSERT INTO kp_meta (kp_id, status, owner_user_id, product_type) "
            "VALUES (1, 'в работе', 1, 'plates')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            )
            VALUES (1, 1, 'ПБ 60-12-8п', 8, 6.0, 1.2, 800)
            """
        )
        plate_id = int(cur.lastrowid)
        conn.commit()

    planned = mark_plates_as_planned(
        1, "ПБ 60-12-8п", 3, "plan-split-origin", db_path, day_number=1
    )
    assert planned["success"], planned

    service = ArchiveService(
        repository=KpArchiveRepository(db_path=db_path),
        outputs_dir=tmp_path,
    )
    details = service.get_details(1, user=ADMIN)
    origins = {
        (plate.id, plate.origin_plate_id, plate.qty) for plate in details.plates
    }
    remainder = [plate for plate in details.plates if plate.id != plate_id]
    assert remainder, details.plates
    assert remainder[0].origin_plate_id == plate_id
    assert any(origin == plate_id for _id, origin, _qty in origins)

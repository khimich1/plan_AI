from __future__ import annotations

import logging
from datetime import datetime
from typing import Any

from fastapi import HTTPException

from app.domain.counterparty_legal_name import (
    MSG_NAME_NOT_LEGAL,
    MSG_PATCH_BROKEN_DIRECTORY_NAME,
    directory_row_name_broken,
    is_rejected_legal_name,
)
from app.repositories.kp_repository import KpRepository
from app.schemas.offers import CreateOfferRequest
from app.security.offer_access import (
    assert_offer_read_access,
    assert_offer_write_access,
    list_filters_for_user,
)
from app.services.counterparties_service import (
    CounterpartiesService,
    CounterpartyValidationError,
)
from app.services.guid_queue_sync import sync_guid_queue_with_kp
from app.services.promise_service import (
    PromiseGateError,
    PromiseNoRoomError,
    PromiseService,
)
from core.kp_persistence_service import KpPersistenceService
from core.execution_terms import parse_execution_terms
from core.commercial_offer import generate_commercial_offer_pdf
from core.commercial_offer_xlsx import generate_commercial_offer_xlsx
from core.production.promise_buckets import OccupancyUnavailableError

logger = logging.getLogger(__name__)


class OffersService:
    def __init__(
        self,
        kp_repository: KpRepository | None = None,
        promise_service: PromiseService | None = None,
        counterparties: CounterpartiesService | None = None,
    ) -> None:
        self.kp_repository = kp_repository or KpRepository()
        self._promise_service = promise_service
        self.counterparties = counterparties or CounterpartiesService(
            db_path=self.kp_repository.db_path
        )

    def list_offers(
        self,
        *,
        user: dict,
        status: str = "all",
        limit: int = 200,
        kp_id: int | None = None,
    ) -> list[dict[str, Any]]:
        list_filters = list_filters_for_user(user)
        if kp_id is not None:
            item = self.kp_repository.get_offer(kp_id)
            if not item:
                return []
            assert_offer_read_access(user, item)
            return [self._to_offer_summary(item)]

        grouped = self.kp_repository.list_offers_grouped(**list_filters)
        groups_map = {
            "archived": grouped.get("archived", []),
            "in_production": grouped.get("in_production", []),
            "completed": grouped.get("completed", []),
        }
        if status == "all":
            items = groups_map["archived"] + groups_map["in_production"] + groups_map["completed"]
        else:
            items = groups_map.get(status, [])
        items = sorted(items, key=lambda x: int(x.get("kp_id") or 0), reverse=True)
        return [self._to_offer_summary(item) for item in items[: max(limit, 1)]]

    def get_offer(self, kp_id: int, *, user: dict) -> dict[str, Any] | None:
        item = self.kp_repository.get_offer(kp_id)
        if not item:
            return None
        assert_offer_read_access(user, item)
        return self._to_offer_details(item)

    def create_offer(self, payload: CreateOfferRequest, *, user: dict) -> dict[str, Any]:
        execution_terms = None
        status = "в архиве"
        used_default_execution_terms = False
        if payload.save_mode == "work":
            execution_terms, used_default_execution_terms = self._parse_execution_terms(payload.execution_terms_input)
            status = "в работе"

        if payload.save_mode == "work" or payload.counterparty_id is not None:
            counterparty = self.counterparties.require_active_client(payload.counterparty_id)
            if directory_row_name_broken(
                counterparty, db_path=self.kp_repository.db_path
            ):
                raise CounterpartyValidationError(MSG_PATCH_BROKEN_DIRECTORY_NAME)
            customer_name = counterparty["name"]
            counterparty_id = int(counterparty["id"])
            customer_inn = counterparty.get("inn")
            customer_kpp = counterparty.get("kpp")
        else:
            customer_name = payload.customer_name.strip()
            if not customer_name:
                raise CounterpartyValidationError("Укажите имя клиента.")
            if is_rejected_legal_name(
                customer_name, db_path=self.kp_repository.db_path
            ):
                raise CounterpartyValidationError(MSG_NAME_NOT_LEGAL)
            counterparty_id = None
            customer_inn = None
            customer_kpp = None
        kp_id = KpPersistenceService.save_kp_to_db(
            creation_date=payload.creation_date,
            order_data=[item.model_dump() for item in payload.order_data],
            customer_name=customer_name,
            manager_name=payload.manager_name,
            discount_percent=payload.discount_percent,
            delivery_conditions=payload.delivery_conditions,
            payment_conditions=payload.payment_conditions,
            execution_terms=execution_terms,
            status=status,
            owner_user_id=int(user["id"]),
            db_path=self.kp_repository.db_path,
            counterparty_id=counterparty_id,
            customer_inn=customer_inn,
            customer_kpp=customer_kpp,
        )
        if status == "в архиве":
            self._notify_guid_missing(kp_id, payload.order_data)
        created = self.kp_repository.get_offer(kp_id)
        if not created:
            return {"kp_id": kp_id, "status": status, "execution_terms": execution_terms}
        return {
            "kp_id": kp_id,
            "status": status,
            "execution_terms": execution_terms,
            "used_default_execution_terms": used_default_execution_terms,
            "offer": self._to_offer_summary(created),
        }

    def update_discount(self, kp_id: int, discount_percent: float, *, user: dict) -> dict[str, Any] | None:
        item = self.kp_repository.get_offer(kp_id)
        if not item:
            return None
        assert_offer_write_access(user, item)
        if not self.kp_repository.update_offer_discount(kp_id, discount_percent):
            return None
        item = self.kp_repository.get_offer(kp_id)
        if not item:
            return None
        return self._to_offer_details(item)

    def move_to_production(self, kp_id: int, execution_terms_input: str, *, user: dict) -> dict[str, Any]:
        item = self.kp_repository.get_offer(kp_id)
        if not item:
            raise ValueError("not_found")
        assert_offer_write_access(user, item)
        if item.get("status") != "в архиве":
            raise ValueError("invalid_status")
        self.counterparties.require_active_client(item.get("counterparty_id"))
        execution_terms, used_default = self._parse_execution_terms(execution_terms_input)
        try:
            self._promises().commit_move_with_gate(
                kp_id, execution_terms, user=user, raw=item
            )
        except HTTPException:
            raise
        except PromiseNoRoomError as exc:
            raise HTTPException(status_code=409, detail=exc.body()) from exc
        except PromiseGateError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except OccupancyUnavailableError as exc:
            raise HTTPException(status_code=503, detail=str(exc)) from exc
        except Exception as exc:
            logger.exception("move_to_production failed for kp_id=%s", kp_id)
            raise ValueError("move_to_production_failed") from exc
        updated = self.kp_repository.get_offer(kp_id)
        if not updated:
            raise ValueError("not_found")
        return {
            "kp_id": kp_id,
            "execution_terms": execution_terms,
            "used_default_execution_terms": used_default,
            "offer": self._to_offer_summary(updated),
        }

    def delete_offer(self, kp_id: int, *, user: dict) -> bool:
        item = self.kp_repository.get_offer(kp_id)
        if not item:
            return False
        assert_offer_write_access(user, item)
        return self.kp_repository.delete_offer(kp_id)

    def generate_pdf(self, kp_id: int, *, user: dict) -> tuple[str, bytes]:
        offer = self.kp_repository.get_offer(kp_id)
        if not offer:
            raise ValueError("not_found")
        assert_offer_read_access(user, offer)
        order_data = self._order_data_from_offer(offer)
        if not order_data:
            raise ValueError("empty_order_data")
        offer_date = offer.get("creation_date") or datetime.now().strftime("%d.%m.%Y")
        pdf_buffer = generate_commercial_offer_pdf(
            order_data=order_data,
            offer_number=str(kp_id),
            offer_date=offer_date,
            customer_name=offer.get("customer_name"),
            manager_name=offer.get("manager_name"),
            manager_phone=None,
            manager_email=None,
            discount_percent=float(offer.get("discount_percent") or 0),
            kp_db_id=kp_id,
            delivery_conditions=offer.get("delivery_conditions"),
            payment_conditions=offer.get("payment_conditions"),
        )
        return (f"KP_{kp_id}.pdf", pdf_buffer.getvalue())

    def generate_xlsx(self, kp_id: int, *, user: dict) -> tuple[str, bytes]:
        offer = self.kp_repository.get_offer(kp_id)
        if not offer:
            raise ValueError("not_found")
        assert_offer_read_access(user, offer)
        order_data = self._order_data_from_offer(offer)
        if not order_data:
            raise ValueError("empty_order_data")
        offer_date = offer.get("creation_date") or datetime.now().strftime("%d.%m.%Y")
        xlsx_buffer = generate_commercial_offer_xlsx(
            order_data=order_data,
            offer_number=str(kp_id),
            offer_date=offer_date,
            customer_name=offer.get("customer_name"),
            manager_name=offer.get("manager_name"),
            manager_phone=None,
            manager_email=None,
            discount_percent=float(offer.get("discount_percent") or 0),
            delivery_conditions=offer.get("delivery_conditions"),
            payment_conditions=offer.get("payment_conditions"),
            kp_db_id=kp_id,
        )
        return (f"KP_{kp_id}.xlsx", xlsx_buffer.getvalue())

    def _promises(self) -> PromiseService:
        if self._promise_service is not None:
            return self._promise_service
        return PromiseService(db_path=self.kp_repository.db_path)

    def _notify_guid_missing(self, kp_id: int, order_data: Any) -> None:
        try:
            from app.core.settings import get_settings
            from app.services.kp_guid_notify import notify_kp_guid_missing

            notify_kp_guid_missing(
                kp_id=int(kp_id),
                seq=int(kp_id),
                order_data=order_data,
                pb_db_path=str(get_settings().pb_db_path),
                plita_db_path=self.kp_repository.db_path,
            )
        except Exception:
            logger.exception(
                "Не удалось уведомить экономистов о GUID для КП №%s", kp_id
            )
        self._sync_guid_queue()

    def _sync_guid_queue(self) -> None:
        from app.core.settings import get_settings

        sync_guid_queue_with_kp(
            get_settings().pb_db_path, self.kp_repository.db_path
        )

    def _parse_execution_terms(self, raw_terms: str) -> tuple[str, bool]:
        return parse_execution_terms(raw_terms, policy="default_if_empty")

    def _to_offer_summary(self, item: dict[str, Any]) -> dict[str, Any]:
        kp_id = int(item.get("kp_id") or 0)
        summary = {
            "kp_id": kp_id,
            "creation_date": item.get("creation_date"),
            "customer_name": item.get("customer_name"),
            "manager_name": item.get("manager_name"),
            "discount_percent": float(item.get("discount_percent") or 0),
            "subtotal": float(item.get("subtotal") or 0),
            "vat_amount": float(item.get("vat_amount") or 0),
            "total_amount": float(item.get("total_amount") or 0),
            "delivery_conditions": item.get("delivery_conditions"),
            "payment_conditions": item.get("payment_conditions"),
            "execution_terms": item.get("execution_terms"),
            "status": item.get("status") or "в работе",
            "counterparty_id": item.get("counterparty_id"),
            "customer_inn": item.get("customer_inn"),
            "customer_kpp": item.get("customer_kpp"),
        }
        if summary["status"] in {"в работе", "выполнено"}:
            completion = self.kp_repository.get_completion_percentage(kp_id)
            summary["completion_percentage"] = completion.get("percentage", 0)
        else:
            summary["completion_percentage"] = 0
        return summary

    def _to_offer_details(self, item: dict[str, Any]) -> dict[str, Any]:
        details = self._to_offer_summary(item)
        details["plates"] = item.get("plates", [])
        return details

    def _order_data_from_offer(self, offer: dict[str, Any]) -> list[dict[str, Any]]:
        order_data: list[dict[str, Any]] = []
        for plate in offer.get("plates", []):
            qty = plate.get("qty") or 0
            if qty <= 0:
                continue
            unit_price = plate.get("unit_price")
            if unit_price is None:
                unit_price = plate.get("discounted_price") or 0
            weight = plate.get("total_weight")
            if not weight:
                unit_weight = plate.get("unit_weight") or 0
                weight = unit_weight * qty
            order_data.append(
                {
                    "name": plate.get("plate_name") or "",
                    "length_m": plate.get("length_m") or 0,
                    "width_m": plate.get("width_m") or 0,
                    "qty": qty,
                    "load_class": plate.get("load_class") or 800,
                    "unit_price": float(unit_price or 0),
                    "weight": float(weight or 0),
                    "length_dm_raw": plate.get("length_dm_raw") or "",
                    "nomenclature_id": plate.get("nomenclature_id"),
                }
            )
        return order_data

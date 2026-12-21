from __future__ import annotations

from typing import Literal

from app.core.settings import get_settings
from app.repositories.kp_offers_repository import KpOffersRepository
from core.kp import offers_write


ArchiveSection = Literal["archived", "on_approval", "in_production", "completed"]


class KpArchiveRepository:
    """Archive access to saved KP — reads via KpOffersRepository, writes via offers_write."""

    def __init__(self, db_path: str | None = None) -> None:
        settings = get_settings()
        self.db_path = db_path or str(settings.plita_db_path)
        self._offers = KpOffersRepository(self.db_path)

    def list_by_status(self, status: str) -> list[dict]:
        return self._offers.list_by_status(status)

    def list_by_section(
        self,
        section: ArchiveSection,
        *,
        product_type: str | None = None,
        **list_filters,
    ) -> list[dict]:
        return self._offers.list_by_section(section, product_type=product_type, **list_filters)

    def get_by_id(self, kp_id: int) -> dict | None:
        return self._offers.get_by_id(kp_id)

    def search_by_customer_name(
        self,
        name: str,
        *,
        limit: int = 50,
        product_type: str | None = None,
        **list_filters,
    ) -> tuple[list[dict], int]:
        return self._offers.search_by_customer_name(
            name,
            limit=limit,
            product_type=product_type,
            **list_filters,
        )

    def get_completion_percentage(self, kp_id: int) -> dict:
        return self._offers.get_completion_percentage(kp_id)

    def update_counterparty(
        self,
        kp_id: int,
        *,
        counterparty_id: int,
        customer_name: str,
        customer_inn: str | None,
        customer_kpp: str | None,
    ) -> bool:
        return offers_write.update_kp_counterparty(
            kp_id,
            counterparty_id=counterparty_id,
            customer_name=customer_name,
            customer_inn=customer_inn,
            customer_kpp=customer_kpp,
            db_path=self.db_path,
        )

    def unbind_counterparty(self, kp_id: int, *, customer_name: str) -> bool:
        """Снимает привязку: имя остаётся, FK и реквизиты — SQL NULL."""
        return offers_write.unbind_kp_counterparty(
            kp_id,
            customer_name=customer_name,
            db_path=self.db_path,
        )

    def set_counterparty_id(self, kp_id: int, counterparty_id: int) -> bool:
        """Только ссылка на справочник. Имя и ИНН КП остаются как были."""
        return offers_write.set_kp_counterparty_id(
            kp_id, counterparty_id, self.db_path
        )

    def update_discount(self, kp_id: int, discount_percent: float) -> bool:
        return offers_write.update_kp_discount(kp_id, discount_percent, self.db_path)

    def update_line_discount(self, kp_id: int, line_id: str, discount_percent: float) -> bool:
        return offers_write.update_kp_line_discount(
            kp_id, line_id, discount_percent, self.db_path
        )

    def update_logistics_cost(self, kp_id: int, logistics_cost: float, *, pile_logistics_cost: float | None = None, pile_trip_overrides: dict | None = None, long_pile_delivery: dict | None = None, delivery_sum_enabled: bool | None = None, delivery_sum_rub: float | None = None) -> bool:
        return offers_write.update_kp_logistics_cost(
            kp_id,
            logistics_cost,
            self.db_path,
            pile_logistics_cost=pile_logistics_cost,
            pile_trip_overrides=pile_trip_overrides,
            long_pile_delivery=long_pile_delivery,
            delivery_sum_enabled=delivery_sum_enabled,
            delivery_sum_rub=delivery_sum_rub,
        )

    def update_status(self, kp_id: int, status: str) -> bool:
        return offers_write.update_kp_status(kp_id, status, self.db_path)

    def commit_invoice_snapshot(
        self,
        kp_id: int,
        snapshot_hash: str,
        *,
        status: str | None = None,
        warehouse: str | None = None,
        counterparty_id: int | None = None,
    ) -> None:
        offers_write.commit_invoice_snapshot(
            kp_id,
            snapshot_hash,
            self.db_path,
            status=status,
            warehouse=warehouse,
            counterparty_id=counterparty_id,
        )

    def remember_sent_counterparty_if_empty(self, kp_id: int, counterparty_id: int) -> None:
        offers_write.remember_invoice_sent_counterparty_if_empty(
            kp_id, counterparty_id, self.db_path
        )

    def set_paid_at(self, kp_id: int, paid_at: str | None) -> bool:
        return offers_write.set_kp_paid_at(kp_id, paid_at, self.db_path)

    def set_specification_json(self, kp_id: int, specification_json: str | None) -> bool:
        return offers_write.set_kp_specification_json(kp_id, specification_json, self.db_path)

    def update_execution_date(self, kp_id: int, execution_date: str) -> bool:
        return offers_write.update_kp_execution_date(kp_id, execution_date, self.db_path)

    def delete(self, kp_id: int) -> bool:
        return offers_write.delete_kp_by_id(kp_id, self.db_path)

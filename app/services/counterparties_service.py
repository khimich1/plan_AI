"""Directory of 1C counterparties: search, create, resolve for KP save."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from app.domain.counterparty_legal_name import (
    MSG_NAME_NOT_LEGAL,
    directory_row_name_broken,
    is_rejected_legal_name,
)
from app.repositories.counterparties_repository import CounterpartiesRepository


class DuplicateCodeError(ValueError):
    """Повторный ``code_1c`` при ручном создании."""

    def __init__(self, existing: dict[str, Any]) -> None:
        self.existing = existing
        super().__init__("Контрагент с таким кодом 1С уже есть")


class CounterpartyValidationError(ValueError):
    """Контрагент не подходит для нового КП (нет / не клиент / неактивен)."""


@dataclass(frozen=True)
class CreateResult:
    item: dict[str, Any]
    warning: str | None = None


class CounterpartiesService:
    def __init__(
        self,
        *,
        db_path: str,
        repository: CounterpartiesRepository | None = None,
    ) -> None:
        self.db_path = db_path
        self.repo = repository or CounterpartiesRepository(db_path=db_path)

    def get_by_id(self, counterparty_id: int) -> dict[str, Any] | None:
        return self.repo.get_by_id(counterparty_id)

    def get_by_code_1c(self, code_1c: str) -> dict[str, Any] | None:
        return self.repo.get_by_code_1c(code_1c)

    def search(
        self,
        q: str,
        *,
        limit: int = 10,
        clients_only: bool = True,
    ) -> list[dict[str, Any]]:
        return self.repo.search(q, limit=limit, clients_only=clients_only)

    def require_active_client(self, counterparty_id: int | None) -> dict[str, Any]:
        if counterparty_id is None:
            raise CounterpartyValidationError("Контрагент не найден в справочнике")
        row = self.get_by_id(int(counterparty_id))
        if row is None or not int(row.get("is_active") or 0):
            raise CounterpartyValidationError("Контрагент не найден в справочнике")
        if not int(row.get("is_client") or 0):
            raise CounterpartyValidationError("Контрагент не отмечен как клиент в 1С")
        return row

    def resolve_active_client_for_bind(
        self,
        *,
        name: str,
        code_1c: str,
        inn: str | None = None,
        kpp: str | None = None,
    ) -> dict[str, Any]:
        """Найти активного клиента по ``code_1c`` или завести ручную карточку.

        Не использует ``create()``: повтор кода активного клиента — это bind,
        а не 409. Нормальное имя существующей карточки не перезаписываем.
        Сломанное имя (ИНН или код вместо юрлица) чиним, если запрос несёт
        юридическое наименование.
        """
        code = (code_1c or "").strip()
        trimmed_name = (name or "").strip()
        if not code or not trimmed_name:
            raise ValueError("Наименование и код 1С обязательны")
        if is_rejected_legal_name(trimmed_name, db_path=self.db_path):
            raise ValueError(MSG_NAME_NOT_LEGAL)
        existing = self.repo.get_by_code_1c(code)
        if existing is not None:
            party = self.require_active_client(int(existing["id"]))
            if directory_row_name_broken(
                party, db_path=self.db_path
            ) and not is_rejected_legal_name(
                trimmed_name, db_path=self.db_path
            ):
                return self.repo.repair_broken_name(
                    int(party["id"]),
                    name=trimmed_name,
                    inn=inn,
                    kpp=kpp,
                )
            return party

        return self.repo.insert(
            code_1c=code,
            name=trimmed_name,
            inn=(inn or "").strip() or None,
            kpp=(kpp or "").strip() or None,
            is_client=True,
            source="manual",
        )

    def create(
        self,
        *,
        name: str,
        code_1c: str,
        inn: str | None = None,
        kpp: str | None = None,
        is_client: bool = True,
    ) -> CreateResult:
        code = (code_1c or "").strip()
        trimmed_name = (name or "").strip()
        if not code or not trimmed_name:
            raise ValueError("Наименование и код 1С обязательны")
        if is_rejected_legal_name(trimmed_name, db_path=self.db_path):
            raise ValueError(MSG_NAME_NOT_LEGAL)
        existing = self.repo.get_by_code_1c(code)
        if existing is not None:
            raise DuplicateCodeError(existing)

        inn_value = (inn or "").strip() or None
        kpp_value = (kpp or "").strip() or None
        warning: str | None = None
        if inn_value:
            twins = self.repo.find_by_inn(inn_value)
            if twins:
                warning = "В справочнике уже есть контрагент с таким ИНН"

        item = self.repo.insert(
            code_1c=code,
            name=trimmed_name,
            inn=inn_value,
            kpp=kpp_value,
            is_client=is_client,
            source="manual",
        )
        return CreateResult(item=item, warning=warning)

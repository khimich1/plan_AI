from __future__ import annotations

from pydantic import BaseModel, Field, field_validator

from app.domain.counterparty_legal_name import (
    MSG_NAME_NOT_LEGAL,
    is_rejected_legal_name,
)

COUNTERPARTY_NAME_MAX_LENGTH = 255
COUNTERPARTY_CODE_1C_MAX_LENGTH = 64
COUNTERPARTY_INN_MAX_LENGTH = 12
COUNTERPARTY_KPP_MAX_LENGTH = 9
COUNTERPARTY_SEARCH_Q_MAX_LENGTH = 128


class CounterpartyShort(BaseModel):
    id: int
    code_1c: str
    name: str
    inn: str | None = None
    kpp: str | None = None


class CounterpartySearchResponse(BaseModel):
    items: list[CounterpartyShort]
    count: int


class KpClientCardHit(BaseModel):
    """Карточка договора для шага «Клиент». Имя и ИНН — с карточки, не из справочника."""

    id: int
    name: str
    inn: str | None = None
    number: str
    requisites_complete: bool
    counterparty: CounterpartyShort | None = None


class KpClientCardSearchResponse(BaseModel):
    items: list[KpClientCardHit]
    count: int


class CounterpartyCreateRequest(BaseModel):
    name: str = Field(min_length=1, max_length=COUNTERPARTY_NAME_MAX_LENGTH)
    code_1c: str = Field(min_length=1, max_length=COUNTERPARTY_CODE_1C_MAX_LENGTH)
    inn: str | None = Field(default=None, max_length=COUNTERPARTY_INN_MAX_LENGTH)
    kpp: str | None = Field(default=None, max_length=COUNTERPARTY_KPP_MAX_LENGTH)
    is_client: bool = True

    @field_validator("name", mode="before")
    @classmethod
    def _legal_party_name(cls, value: object) -> object:
        if not isinstance(value, str):
            return value
        stripped = value.strip()
        if is_rejected_legal_name(stripped):
            raise ValueError(MSG_NAME_NOT_LEGAL)
        return stripped


class CounterpartyCreateResponse(BaseModel):
    item: CounterpartyShort
    warning: str | None = None

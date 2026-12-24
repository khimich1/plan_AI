"""Pydantic contracts for balcony cards (s1)."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field, field_validator, model_validator

from core.balcony_card_xlsx import CONCRETE_CLASSES, EMBED_ROWS, ITEM_QTY_ROWS, MAX_MARKS

BalconyCardStatus = Literal["draft", "on_review", "confirmed"]
_ALLOWED_QTY_ROWS = frozenset(ITEM_QTY_ROWS)
_ALLOWED_EMBED_ROWS = frozenset(EMBED_ROWS)


def _strip_optional(value: str | None) -> str | None:
    if value is None:
        return None
    text = value.strip()
    return text or None


class BalconyCardCreate(BaseModel):
    title: str
    customer_name: str | None = None
    comment: str | None = None
    amo_deal_id: str | None = None

    @field_validator("title")
    @classmethod
    def title_required(cls, value: str) -> str:
        text = (value or "").strip()
        if not text:
            raise ValueError("Название карточки обязательно.")
        return text

    @field_validator("customer_name", "comment", "amo_deal_id")
    @classmethod
    def strip_optional_text(cls, value: str | None) -> str | None:
        return _strip_optional(value)


class BalconyCardListItem(BaseModel):
    id: int
    title: str
    customer_name: str | None = None
    amo_deal_id: str | None = None
    status: BalconyCardStatus
    updated_at: str
    has_drawing: bool


class BalconyCardItemIn(BaseModel):
    mark_name: str
    qty: int = Field(ge=0)
    concrete_m3: float = Field(gt=0)
    qty_by_row: dict[int, float] = Field(default_factory=dict)

    @field_validator("mark_name")
    @classmethod
    def mark_name_required(cls, value: str) -> str:
        text = (value or "").strip()
        if not text:
            raise ValueError("Имя марки обязательно.")
        return text

    @field_validator("qty_by_row")
    @classmethod
    def qty_rows_allowed(cls, value: dict[int, float]) -> dict[int, float]:
        cleaned: dict[int, float] = {}
        for raw_row, raw_qty in value.items():
            row = int(raw_row)
            qty = 0.0 if raw_qty is None else float(raw_qty)
            if row not in _ALLOWED_QTY_ROWS:
                raise ValueError(f"Строка шаблона {row} не входит в карту ввода.")
            if qty < 0:
                raise ValueError("Количество по строке шаблона не может быть отрицательным.")
            cleaned[row] = qty
        return cleaned


class BalconyCardEmbedIn(BaseModel):
    template_row: int
    name: str | None = None
    unit_price: float | None = Field(default=None, ge=0)

    @field_validator("template_row")
    @classmethod
    def embed_row_allowed(cls, value: int) -> int:
        if value not in _ALLOWED_EMBED_ROWS:
            raise ValueError("Строка закладной должна быть от 85 до 100.")
        return value

    @field_validator("name")
    @classmethod
    def strip_name(cls, value: str | None) -> str | None:
        return _strip_optional(value)


class BalconyCardAdminPatch(BaseModel):
    title: str | None = None
    customer_name: str | None = None
    comment: str | None = None
    amo_deal_id: str | None = None
    concrete_class: str | None = None
    concrete_label: str | None = None
    items: list[BalconyCardItemIn] | None = None
    embeds: list[BalconyCardEmbedIn] | None = None

    @field_validator("title")
    @classmethod
    def title_if_present(cls, value: str | None) -> str | None:
        if value is None:
            return None
        text = value.strip()
        if not text:
            raise ValueError("Название карточки обязательно.")
        return text

    @field_validator("customer_name", "comment", "amo_deal_id", "concrete_label")
    @classmethod
    def strip_optional_text(cls, value: str | None) -> str | None:
        return _strip_optional(value)

    @field_validator("concrete_class")
    @classmethod
    def class_allowed(cls, value: str | None) -> str | None:
        text = _strip_optional(value)
        if text is None:
            return None
        if text not in CONCRETE_CLASSES:
            raise ValueError("Неизвестный класс бетона.")
        return text

    @model_validator(mode="after")
    def items_limit(self) -> BalconyCardAdminPatch:
        if self.items is not None and len(self.items) > MAX_MARKS:
            raise ValueError(f"На карточке не больше {MAX_MARKS} марок.")
        if self.embeds is not None:
            rows = [embed.template_row for embed in self.embeds]
            if len(rows) != len(set(rows)):
                raise ValueError("Строки закладных не должны повторяться.")
        return self


class BalconyCardManagerPatch(BaseModel):
    amo_deal_id: str | None = None

    @field_validator("amo_deal_id")
    @classmethod
    def strip_amo(cls, value: str | None) -> str | None:
        return _strip_optional(value)


class BalconyCardStatusIn(BaseModel):
    status: BalconyCardStatus


class BalconyCardItemOut(BaseModel):
    id: int
    sort_order: int
    mark_name: str
    qty: int
    concrete_m3: float
    qty_by_row: dict[int, float]


class BalconyCardEmbedOut(BaseModel):
    template_row: int
    name: str | None = None
    unit_price: float | None = None


class BalconyOcrFlagOut(BaseModel):
    code: str
    message: str
    suggested_value: object | None = None
    details: dict = Field(default_factory=dict)


class BalconyOcrItemOut(BaseModel):
    mark_name: str
    concrete_m3: float | None = None
    qty_by_row: dict[int, float] = Field(default_factory=dict)
    suggested_qty_by_row: dict[int, float] = Field(default_factory=dict)
    mass_kg_ocr: float | None = None


class BalconyOcrDraftOut(BaseModel):
    items: list[BalconyOcrItemOut]
    flags: list[BalconyOcrFlagOut]
    steel_grid: list[list[str]] | None = None
    spec_grid: list[list[str]] | None = None
    composition_unchanged: bool = True
    crop_ids: list[int] = Field(default_factory=list)


class BalconyCropOut(BaseModel):
    id: int
    kind: Literal["spec", "steel"]
    mark_hint: str | None = None
    filename: str
    content_type: str
    created_at: str


class BalconyPdfBoxOut(BaseModel):
    x0: float
    y0: float
    x1: float
    y1: float


class BalconyPdfPageCropOut(BaseModel):
    kind: Literal["spec", "steel"]
    box: BalconyPdfBoxOut


class BalconyPdfPageOut(BaseModel):
    page_number: int
    role: Literal["spec", "steel", "both", "no_steel", "skip"]
    stamp_excluded: bool = True
    stamp_box: BalconyPdfBoxOut | None = None
    crops: list[BalconyPdfPageCropOut] = Field(default_factory=list)


class BalconyPdfLayoutOut(BaseModel):
    pages: list[BalconyPdfPageOut]
    crops: list[BalconyCropOut] = Field(default_factory=list)
    composition_unchanged: bool = True


class BalconyOcrStoredIn(BaseModel):
    crop_ids: list[int] | None = None


class BalconyOcrApplyItemOut(BaseModel):
    mark_name: str
    qty: int = 0
    concrete_m3: float | None = None
    qty_by_row: dict[int, float] = Field(default_factory=dict)


class BalconyOcrApplyOut(BaseModel):
    items: list[BalconyOcrApplyItemOut]
    flags: list[BalconyOcrFlagOut]
    composition_unchanged: bool = True
    status_unchanged: bool = True


class BalconyCardDetail(BaseModel):
    id: int
    title: str
    customer_name: str | None = None
    comment: str | None = None
    amo_deal_id: str | None = None
    status: BalconyCardStatus
    concrete_class: str | None = None
    concrete_label: str | None = None
    drawing_filename: str | None = None
    has_drawing: bool
    created_by: int
    updated_by: int | None = None
    updated_by_name: str | None = None
    created_at: str
    updated_at: str
    qty_sum: int
    items: list[BalconyCardItemOut]
    embeds: list[BalconyCardEmbedOut]

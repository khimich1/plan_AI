from __future__ import annotations

from datetime import date, datetime
from enum import Enum
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator

from app.domain.counterparty_legal_name import (
    MSG_NAME_NOT_LEGAL,
    is_rejected_legal_name,
)
from app.schemas.counterparties import (
    COUNTERPARTY_CODE_1C_MAX_LENGTH,
    COUNTERPARTY_INN_MAX_LENGTH,
    COUNTERPARTY_KPP_MAX_LENGTH,
    COUNTERPARTY_NAME_MAX_LENGTH,
)
from app.schemas.sgp import SgpProgress
from core.production.capacity import TRACKS_PER_DAY_HARD_CAP


ArchiveSection = Literal["archived", "on_approval", "in_production", "completed"]
ArchiveFileKind = Literal["pdf", "xlsx", "schema", "xlsx_delivery_in_unit"]
ProductType = Literal[
    "plates", "piles", "steps", "marches", "bridge_piles", "composite_piles", "fbs", "mixed"
]
ArchiveProductTypeFilter = Literal[
    "all", "plates", "piles", "steps", "marches", "bridge_piles", "composite_piles"
]


class ArchiveOfferListItem(BaseModel):
    """Строка списка архива (аналог inline-кнопки в боте)."""

    model_config = ConfigDict(populate_by_name=True)

    kp_id: int
    creation_date: str | None = None
    customer_name: str | None = None
    manager_name: str | None = None
    discount_percent: float = 0.0
    line_discount_percents: list[float] = Field(
        default_factory=list,
        description="Разрешённые проценты строк. Пустой список — в списке остаётся процент шапки.",
    )
    subtotal: float = 0.0
    vat_amount: float = 0.0
    total_amount: float = 0.0
    execution_terms: str | None = None
    status: str | None = None
    completion_percentage: float | None = Field(
        default=None,
        description="Процент выполнения плит (для разделов in_production / completed).",
    )
    sgp_progress: dict[str, int] | None = Field(
        default=None,
        description="Бейдж N/M на СГП: {n, m}.",
    )
    shipped_progress: dict[str, int] | None = Field(
        default=None,
        description="Бейдж отгрузки: {x, m}, x = отгружено плит по done-рейсам, m = ordered_qty.",
    )
    product_type: ProductType = "plates"
    product_types: list[str] = Field(
        default_factory=list,
        description="Типы номенклатуры в КП для бейджей (Q3: N badges; mixed → concrete types).",
    )
    counterparty_id: int | None = None


class ArchivePileItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    concrete_grade: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None
    frost_resistance: str | None = None
    waterproofness: str | None = None
    concrete_aggregate: str | None = None
    concrete_spec_source: str | None = None


class ArchiveStepItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None


class ArchiveMarchItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    concrete_grade: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None
    frost_resistance: str | None = None
    waterproofness: str | None = None
    concrete_aggregate: str | None = None
    concrete_spec_source: str | None = None


class ArchiveBridgePileItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    concrete_grade: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None
    frost_resistance: str | None = None
    waterproofness: str | None = None
    concrete_aggregate: str | None = None
    concrete_spec_source: str | None = None


class ArchiveCompositePileItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    concrete_grade: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None


class ArchiveFbsItem(BaseModel):
    position_number: int | None = None
    mark: str = ""
    concrete_grade: str = ""
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None
    frost_resistance: str | None = None
    waterproofness: str | None = None
    concrete_aggregate: str | None = None
    concrete_spec_source: str | None = None


class ArchivePlateItem(BaseModel):
    id: int | None = None  # kp_plates.id — нужен для графика поставки
    origin_plate_id: int | None = None  # ключ спроса после разреза плана
    position_number: int | None = None
    plate_name: str = ""
    length_m: float | None = None
    width_m: float | None = None
    load_class: int | None = None
    qty: int = 0
    unit_price: float | None = None
    discounted_price: float | None = None
    line_id: str | None = None
    discount_percent: float | None = None
    unit_weight: float | None = None
    total_weight: float | None = None
    status: str | None = None
    frost_resistance: str | None = None
    waterproofness: str | None = None
    concrete_aggregate: str | None = None
    concrete_spec_source: str | None = None


class ArchiveOfferFinance(BaseModel):
    subtotal: float = 0.0
    vat_amount: float = 0.0
    total_amount: float = 0.0
    discount_percent: float = 0.0


class KpReadinessStepState(str, Enum):
    DONE = "done"
    ACTIVE = "active"
    PENDING = "pending"
    DISABLED = "disabled"


class KpReadinessStep(BaseModel):
    id: Literal["kp", "production", "sgp", "release", "closed"]
    label: str
    state: KpReadinessStepState
    hint: str | None = None


class KpReadinessSummary(BaseModel):
    completion_percentage: float | None = None
    sgp_progress: SgpProgress | None = None
    issuable_qty: int = 0
    in_production_qty: int = 0
    summary_text: str = ""
    client_copy_text: str = ""
    steps: list[KpReadinessStep] = Field(default_factory=list)
    release_note: str | None = None
    expected_sgp_date: str | None = Field(
        default=None,
        description="ISO date YYYY-MM-DD; last planned production day",
    )
    expected_sgp_date_label: str | None = Field(
        default=None,
        description="Formatted DD.MM.YYYY for UI",
    )
    fully_scheduled: bool = False


class KpReadinessPositionItem(BaseModel):
    position_number: int | None = None
    plate_name: str
    length_m: float | None = None
    width_m: float | None = None
    load_class: int | None = None
    label: str
    ordered: int
    in_plan: int
    on_sgp: int
    remaining: int


class KpReadinessPositionsResponse(BaseModel):
    items: list[KpReadinessPositionItem]
    count: int


class MarkChangeNote(BaseModel):
    """Последняя замена марки в истории КП."""

    mark_old: str
    mark_new: str
    changed_at: str
    changed_by: str | None = None


class ArchiveOfferDetails(BaseModel):
    """Полная карточка КП для страницы архива."""

    kp_id: int
    creation_date: str | None = None
    customer_name: str | None = None
    customer_inn: str | None = None
    customer_kpp: str | None = None
    counterparty_id: int | None = None
    manager_name: str | None = None
    status: str | None = None
    execution_terms: str | None = None
    promise_label: str | None = None
    delivery_conditions: str | None = None
    payment_conditions: str | None = None
    finance: ArchiveOfferFinance
    logistics_cost: float = Field(default=0.0, description="Стоимость одного рейса (как logistics_cost при создании КП).")
    pile_logistics_cost: float = Field(default=0.0, description="Тариф рейса свай/мостовых.")
    pile_trip_overrides: dict[str, int] = Field(default_factory=dict)
    pile_trips: int = 0
    pile_trip_pending_marks: list[str] = Field(default_factory=list)
    pile_delivery_ready: bool = True
    plate_delivery_total: float = 0.0
    pile_delivery_total: float = 0.0
    fbs_lm_delivery_total: float = 0.0
    fbs_lm_cargo_kg: float = 0.0
    fbs_lm_trips: int = 0
    fbs_lm_delivery_ready: bool = True
    fbs_lm_pending_marks: list[str] = Field(default_factory=list)
    fbs_lm_delivery_enabled: bool = False
    long_pile_delivery_enabled: bool = False
    long_pile_delivery_total: float = 0.0
    delivery_sum_enabled: bool = False
    delivery_sum_rub: float = 0.0
    long_pile_lengths: list[dict] = Field(default_factory=list)
    long_pile_pending_marks: list[str] = Field(default_factory=list)
    total_cargo_weight_kg: float = Field(default=0.0, description="Суммарная масса по строкам через resolve_kp_line_weight_kg (как PDF/XLSX).")
    delivery_service_total_rub: float = Field(
        default=0.0,
        description="Строка «Услуга по доставке грузов»: рейсы × стоимость рейса.",
    )
    product_type: ProductType = "plates"
    plates: list[ArchivePlateItem] = Field(default_factory=list)
    piles: list[ArchivePileItem] = Field(default_factory=list)
    steps: list[ArchiveStepItem] = Field(default_factory=list)
    marches: list[ArchiveMarchItem] = Field(default_factory=list)
    bridge_piles: list[ArchiveBridgePileItem] = Field(default_factory=list)
    composite_piles: list[ArchiveCompositePileItem] = Field(default_factory=list)
    fbs: list[ArchiveFbsItem] = Field(default_factory=list)
    completion_percentage: float | None = None
    readiness: KpReadinessSummary | None = None
    order_number_1c: str | None = None
    paid_at: str | None = None
    correction_pending: bool = False
    invoice_export_block: str | None = None
    invoice_warehouse: str | None = None
    specification_saved: bool = False
    specification_stale_custom: bool = False
    mark_changes: list[MarkChangeNote] = Field(default_factory=list)


class BindCounterpartyRequest(BaseModel):
    counterparty_id: int = Field(ge=1)


class CreateAndBindCounterpartyRequest(BaseModel):
    name: str = Field(min_length=1, max_length=COUNTERPARTY_NAME_MAX_LENGTH)
    code_1c: str | None = Field(default=None, max_length=COUNTERPARTY_CODE_1C_MAX_LENGTH)
    inn: str | None = Field(default=None, max_length=COUNTERPARTY_INN_MAX_LENGTH)
    kpp: str | None = Field(default=None, max_length=COUNTERPARTY_KPP_MAX_LENGTH)

    @field_validator("name", mode="before")
    @classmethod
    def _legal_party_name(cls, value: object) -> object:
        if not isinstance(value, str):
            return value
        stripped = value.strip()
        if is_rejected_legal_name(stripped):
            raise ValueError(MSG_NAME_NOT_LEGAL)
        return stripped


class UpdateDiscountRequest(BaseModel):
    discount: float = Field(ge=-100, le=100)


class UpdateLineDiscountRequest(BaseModel):
    discount: float = Field(ge=-100, le=100)


class UpdateLogisticsCostRequest(BaseModel):
    logistics_cost: float = Field(ge=0, description="Новая стоимость одного рейса плит.")
    pile_logistics_cost: float | None = Field(default=None, ge=0)
    pile_trip_overrides: dict[str, int] | None = None
    long_pile_delivery: dict[str, Any] | None = None
    delivery_sum_enabled: bool | None = None
    delivery_sum_rub: float | None = Field(default=None, ge=0)


class MoveToProductionRequest(BaseModel):
    execution_terms: str = Field(min_length=1, max_length=128)
    kp_ids: list[int] = Field(default_factory=list)


class ProductionCompanion(BaseModel):
    kp_id: int
    customer_name: str
    order_number_1c: str
    tracks: int
    locked: bool


class PourDay(BaseModel):
    """День укладки pack_pour: только take ≥ 1."""

    date: date
    tracks: int = Field(ge=1)


class ProductionCompanyPreview(BaseModel):
    tracks: int
    solo_date: date | None = None
    pour_days: list[PourDay] = Field(default_factory=list)


class ArchivePaymentRequest(BaseModel):
    paid: bool


class SpecificationChoiceIn(BaseModel):
    payment: Literal["prepay_100", "split_50_50", "split_share", "deferral", "custom"]
    term: Literal["by_date", "pile_rhythm", "after_payment"]
    delivery: Literal["pickup", "site"]
    payment_date: str | None = None
    payment_days: int | None = None
    second_share_percent: int | None = None
    second_payment_date: str | None = None
    custom_text: str | None = None
    term_date: str | None = None
    pile_count: int | None = None
    pile_unit: Literal["week", "day"] | None = None
    term_days: int | None = None
    delivery_address: str | None = None


class SpecificationChoiceOut(BaseModel):
    payment: str | None = None
    term: str | None = None
    delivery: str | None = None
    payment_date: str | None = None
    payment_days: int | None = None
    second_share_percent: int | None = None
    second_payment_date: str | None = None
    custom_text: str | None = None
    term_date: str | None = None
    pile_count: int | None = None
    pile_unit: str | None = None
    term_days: int | None = None
    delivery_address: str | None = None


class SpecificationView(BaseModel):
    saved: bool
    stale_custom: bool = False
    has_piles: bool = False
    concrete_grade: str | None = None
    payment_paragraph: str = ""
    term_paragraph: str = ""
    delivery_paragraph: str = ""
    spec_date: str | None = None
    choice: SpecificationChoiceOut | None = None


class InvoiceExportRequest(BaseModel):
    warehouse: str | None = None


class CapacityDayInfo(BaseModel):
    model_config = ConfigDict(populate_by_name=True)

    occupied: float = 0
    max: float = 5  # noqa: A003 — API field matches days_info.max


class CapacitySnapshotResponse(BaseModel):
    """Снимок ёмкости завода для виджета (move / график поставок)."""

    start_date: str
    target_date: str
    tracks_needed: int
    tracks_free_in_window: int
    delta: int
    status: Literal["green", "yellow", "red"]
    hint: str | None = None
    days_info: dict[str, CapacityDayInfo] = Field(default_factory=dict)
    holidays: list[str] = Field(default_factory=list)
    extra_workdays: list[str] = Field(default_factory=list)
    calendar_from_month: str
    calendar_to_month: str


class ArchiveSearchResponse(BaseModel):
    mode: Literal["number", "customer"]
    items: list[ArchiveOfferListItem] = Field(default_factory=list)
    total: int = 0
    truncated: bool = False


class PromiseQuoteWindow(BaseModel):
    from_week: date
    to_week: date
    promised_date: date


class PromiseQuoteWeek(BaseModel):
    week_start: date
    workdays: int
    capacity: int
    planned: int
    promised: int
    held: int
    free: int


class PromisePoolRow(BaseModel):
    """Пул одной даты: дорожки и число КП, без имён."""

    due_date: date
    tracks: int = Field(ge=0)
    kp_count: int = Field(ge=0)


class PromisePoolCell(BaseModel):
    """Кусок пула в ячейке дня. Имени КП нет."""

    due_date: date
    tracks: int = Field(ge=1)


class PromiseQuoteResponse(BaseModel):
    """Котировка недельных корзин для диалога «В производство»."""

    tracks: int
    solo_days: int
    solo_date: date | None = None
    solo_week_end_date: date | None = None
    earliest_start_week: date | None = None
    first_pour_date: date | None = None
    first_pour_free: int = Field(ge=0, default=0)
    window: PromiseQuoteWindow | None = None
    weeks: list[PromiseQuoteWeek] = Field(default_factory=list)
    knob: int
    holidays: list[date] = Field(default_factory=list)
    extra_workdays: list[date] = Field(default_factory=list)
    occupancy: dict[str, int] = Field(default_factory=dict)
    earliest_date: date | None = None
    pool_start: date | None = None
    pools: list[PromisePoolRow] = Field(default_factory=list)
    pool_cells: dict[str, list[PromisePoolCell]] = Field(default_factory=dict)
    far_weeks: int = 4
    closed_days: list[date] = Field(default_factory=list)
    pour_days: list[PourDay] = Field(default_factory=list)


class PromiseWeekOccupant(BaseModel):
    kp_id: int
    customer_name: str
    kind: Literal["hold", "promise"]
    tracks: int = Field(ge=1)
    promised_date: date
    is_current: bool


class PromiseWeekOccupantsResponse(BaseModel):
    week_start: date
    planned: int = Field(ge=0)
    occupants: list[PromiseWeekOccupant] = Field(default_factory=list)


class PromiseHoldAllocation(BaseModel):
    week_start: date
    tracks: int = Field(ge=1)


class PromiseHoldCreateRequest(BaseModel):
    """Дата из поля «Срок выполнения». Без тела холд берёт конец недели."""

    execution_terms: str = Field(min_length=1, max_length=128)


class PromiseHoldResponse(BaseModel):
    """Активный или снятый холд срока. Не статус КП — строка журнала."""

    id: int
    kp_id: int
    kind: Literal["hold"] = "hold"
    status: Literal["active", "consumed", "released", "expired"]
    tracks_total: int
    promised_date: date
    expires_at: datetime
    created_by: str | None = None
    created_at: datetime
    allocations: list[PromiseHoldAllocation] = Field(default_factory=list)


class PromiseTracksPerDayRequest(BaseModel):
    """PUT body: factory knob, 1..TRACKS_PER_DAY_HARD_CAP."""

    tracks_per_day: int = Field(ge=1, le=TRACKS_PER_DAY_HARD_CAP)


class PromiseRescheduleRequest(BaseModel):
    """Поставить ближайшую или другую дату. Срок КП меняется вместе с ней."""

    date: date


class PromiseKeepResponse(BaseModel):
    """Дата осталась. Состояние — «срок под угрозой»."""

    kp_id: int
    promised_date: date
    execution_terms: str
    risk_state: str | None = None


class PromiseFarWeeksRequest(BaseModel):
    """PUT body: сколько недель до предупреждения о дальней дате."""

    far_weeks: int = Field(ge=1, le=26)


class PromiseFarWeeksResponse(BaseModel):
    """Текущий порог дальней даты и кто его менял."""

    far_weeks: int
    updated_by: str | None = None
    updated_at: datetime | None = None


class DirectoryContractRef(BaseModel):
    """Действующий или привязываемый договор в строке справочника."""

    id: int
    number: str


class DirectoryContractLink(BaseModel):
    """Старый номер текстом или id свободной карточки. Пустое тело номер не выдаёт."""

    model_config = ConfigDict(extra="forbid")

    number: str | None = None
    contract_id: int | None = Field(default=None, ge=1)


class DirectoryClientOut(BaseModel):
    """Клиент 1С и пометка договора. Код в поиск не входит, только в ответ."""

    id: int
    name: str
    inn: str | None = None
    kpp: str | None = None
    code: str
    contract: DirectoryContractRef | None = None
    linkable: DirectoryContractRef | None = None
    candidates: list[DirectoryContractRef] = Field(default_factory=list)


class DirectoryListOut(BaseModel):
    items: list[DirectoryClientOut]
    count: int


class PromiseTracksPerDayResponse(BaseModel):
    """Current promise_tracks_per_day with audit (who/when)."""

    tracks_per_day: int
    updated_by: str | None = None
    updated_at: datetime | None = None
    min: int = 1
    max: int = TRACKS_PER_DAY_HARD_CAP


class PromiseNoRoomBody(BaseModel):
    """409: дата не записана, в теле одно мешающее КП или пусто."""

    code: Literal["promise_no_room"]
    requested_date: date
    earliest_date: date | None = None
    blocker: str | None = None
    far_warning: bool
    far_weeks: int

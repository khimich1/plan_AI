export type ArchiveSection = "archived" | "on_approval" | "in_production" | "completed";

/** Раздел экрана архива. `counterparties` нет в бэкендовом ArchiveSection: список КП с ним ответит 422. */
export type ArchivePageSection = ArchiveSection | "counterparties";
export type ArchiveFileKind = "pdf" | "xlsx" | "schema" | "xlsx_delivery_in_unit";
export type ProductType =
  | "plates"
  | "piles"
  | "steps"
  | "marches"
  | "bridge_piles"
  | "composite_piles"
  | "fbs"
  | "mixed";
export type ArchiveProductTypeFilter =
  | "all"
  | "plates"
  | "piles"
  | "steps"
  | "marches"
  | "bridge_piles"
  | "composite_piles"
  | "fbs";

export type ArchiveOfferListItem = {
  kp_id: number;
  creation_date: string | null;
  customer_name: string | null;
  manager_name: string | null;
  discount_percent: number;
  /** Разрешённые проценты строк. Пусто — в списке остаётся процент шапки. */
  line_discount_percents?: number[];
  subtotal: number;
  vat_amount: number;
  total_amount: number;
  execution_terms: string | null;
  status: string | null;
  completion_percentage: number | null;
  sgp_progress?: { n: number; m: number } | null;
  /** Отгружено рейсами «обработано»: x из m (m = ordered_qty КП). */
  shipped_progress?: { x: number; m: number } | null;
  product_type?: ProductType;
  /** Concrete types for multi badges (Q3); preferred over a single mixed product_type. */
  product_types?: ProductType[];
  counterparty_id?: number | null;
  /** Optional: backend may omit — list badge skipped when absent. */
  has_delivery_schedule?: boolean;
};

export type ArchivePlateItem = {
  /** kp_plates.id — нужен для графика поставки; может отсутствовать у агрегатов. */
  id?: number | null;
  /** Ключ спроса после разреза плана; пусто, если строка сама есть ключ. */
  origin_plate_id?: number | null;
  position_number: number | null;
  plate_name: string;
  length_m: number | null;
  width_m: number | null;
  load_class: number | null;
  qty: number;
  unit_price: number | null;
  discounted_price: number | null;
  unit_weight: number | null;
  total_weight: number | null;
  status: string | null;
  frost_resistance?: string | null;
  waterproofness?: string | null;
  concrete_aggregate?: string | null;
  concrete_spec_source?: string | null;
  line_id?: string | null;
  discount_percent?: number | null;
};

export type ArchivePileItem = {
  position_number: number | null;
  mark: string;
  concrete_grade: string;
  qty: number;
  unit_price: number | null;
  discounted_price: number | null;
  frost_resistance?: string | null;
  waterproofness?: string | null;
  concrete_aggregate?: string | null;
  concrete_spec_source?: string | null;
  line_id?: string | null;
  discount_percent?: number | null;
};

export type ArchiveStepItem = {
  position_number: number | null;
  mark: string;
  qty: number;
  unit_price: number | null;
  discounted_price: number | null;
  line_id?: string | null;
  discount_percent?: number | null;
};

export type ArchiveMarchItem = {
  position_number: number | null;
  mark: string;
  concrete_grade: string;
  qty: number;
  unit_price: number | null;
  discounted_price: number | null;
  frost_resistance?: string | null;
  waterproofness?: string | null;
  concrete_aggregate?: string | null;
  concrete_spec_source?: string | null;
  line_id?: string | null;
  discount_percent?: number | null;
};

export type ArchiveBridgePileItem = {
  position_number: number | null;
  mark: string;
  concrete_grade: string;
  qty: number;
  unit_price: number | null;
  discounted_price: number | null;
  frost_resistance?: string | null;
  waterproofness?: string | null;
  concrete_aggregate?: string | null;
  concrete_spec_source?: string | null;
  line_id?: string | null;
  discount_percent?: number | null;
};

export type ArchiveOfferFinance = {
  subtotal: number;
  vat_amount: number;
  total_amount: number;
  discount_percent: number;
};

export type SgpProgress = {
  n: number;
  m: number;
};

export type KpReadinessStepState = "done" | "active" | "pending" | "disabled";

export type KpReadinessStep = {
  id: "kp" | "production" | "sgp" | "release" | "closed";
  label: string;
  state: KpReadinessStepState;
  hint?: string | null;
};

export type KpReadinessSummary = {
  completion_percentage: number | null;
  sgp_progress: SgpProgress | null;
  issuable_qty: number;
  in_production_qty: number;
  summary_text: string;
  client_copy_text: string;
  steps: KpReadinessStep[];
  release_note?: string | null;
  expected_sgp_date?: string | null;
  expected_sgp_date_label?: string | null;
  fully_scheduled?: boolean;
};

export type KpReadinessPositionItem = {
  position_number: number | null;
  plate_name: string;
  length_m: number | null;
  width_m: number | null;
  load_class: number | null;
  label: string;
  ordered: number;
  in_plan: number;
  on_sgp: number;
  remaining: number;
};

export type KpReadinessPositionsResponse = {
  items: KpReadinessPositionItem[];
  count: number;
};

export type ArchiveOfferDetails = {
  kp_id: number;
  creation_date: string | null;
  customer_name: string | null;
  customer_inn?: string | null;
  customer_kpp?: string | null;
  counterparty_id?: number | null;
  manager_name: string | null;
  status: string | null;
  execution_terms: string | null;
  promise_label?: string | null;
  delivery_conditions: string | null;
  payment_conditions: string | null;
  finance: ArchiveOfferFinance;
  /** Стоимость одного рейса — то же поле, что logistics_cost при создании КП. */
  logistics_cost: number;
  pile_logistics_cost?: number;
  pile_trip_overrides?: Record<string, number>;
  pile_trips?: number;
  pile_trip_pending_marks?: string[];
  pile_delivery_ready?: boolean;
  plate_delivery_total?: number;
  pile_delivery_total?: number;
  fbs_lm_delivery_total?: number;
  fbs_lm_cargo_kg?: number;
  fbs_lm_trips?: number;
  fbs_lm_delivery_ready?: boolean;
  fbs_lm_pending_marks?: string[];
  fbs_lm_delivery_enabled?: boolean;
  long_pile_delivery_enabled?: boolean;
  long_pile_delivery_total?: number;
  long_pile_lengths?: Array<{
    length_key: number;
    trips: number;
    trip_cost: number | null;
    pending_marks: string[];
    ready: boolean;
    amount: number;
    qty: number;
  }>;
  long_pile_pending_marks?: string[];
  /** Масса груза (кг) по тем же правилам, что PDF/XLSX (resolve_kp_line_weight_kg на бэкенде). */
  total_cargo_weight_kg: number;
  /** Строка «Услуга по доставке грузов»: сумма котлов или введённая сумма. */
  delivery_service_total_rub: number;
  delivery_sum_enabled?: boolean;
  delivery_sum_rub?: number;
  product_type?: ProductType;
  plates: ArchivePlateItem[];
  piles?: ArchivePileItem[];
  steps?: ArchiveStepItem[];
  marches?: ArchiveMarchItem[];
  bridge_piles?: ArchiveBridgePileItem[];
  composite_piles?: ArchiveBridgePileItem[];
  fbs?: ArchiveBridgePileItem[];
  completion_percentage: number | null;
  readiness?: KpReadinessSummary | null;
  order_number_1c?: string | null;
  uid_order_1c?: string | null;
  uid_kp_1c?: string | null;
  paid_at?: string | null;
  correction_pending?: boolean;
  invoice_export_block?: string | null;
  invoice_warehouse?: string | null;
  specification_saved?: boolean;
  specification_stale_custom?: boolean;
  mark_changes?: MarkChangeNote[];
};

export type MarkChangeNote = {
  mark_old: string;
  mark_new: string;
  changed_at: string;
  changed_by?: string | null;
};

export type SpecificationPaymentKind =
  | "prepay_100"
  | "split_50_50"
  | "split_share"
  | "deferral"
  | "custom";

export type SpecificationTermKind = "by_date" | "pile_rhythm" | "after_payment";

export type SpecificationDeliveryKind = "pickup" | "site";

export type SpecificationChoice = {
  payment: SpecificationPaymentKind | null;
  term: SpecificationTermKind | null;
  delivery: SpecificationDeliveryKind | null;
  payment_date?: string | null;
  payment_days?: number | null;
  second_share_percent?: number | null;
  second_payment_date?: string | null;
  custom_text?: string | null;
  term_date?: string | null;
  pile_count?: number | null;
  pile_unit?: "week" | "day" | null;
  term_days?: number | null;
  delivery_address?: string | null;
};

export type SpecificationChoicePayload = {
  payment: SpecificationPaymentKind;
  term: SpecificationTermKind;
  delivery: SpecificationDeliveryKind;
  payment_date?: string | null;
  payment_days?: number | null;
  second_share_percent?: number | null;
  second_payment_date?: string | null;
  custom_text?: string | null;
  term_date?: string | null;
  pile_count?: number | null;
  pile_unit?: "week" | "day" | null;
  term_days?: number | null;
  delivery_address?: string | null;
};

export type SpecificationView = {
  saved: boolean;
  stale_custom: boolean;
  has_piles: boolean;
  concrete_grade: string | null;
  payment_paragraph: string;
  term_paragraph: string;
  delivery_paragraph: string;
  spec_date: string | null;
  choice: SpecificationChoice | null;
};

export type ArchiveSearchState =
  | { kind: "number"; value: number }
  | { kind: "customer"; value: string }
  | null;

export type ArchiveSearchResponse = {
  mode: "number" | "customer";
  items: ArchiveOfferListItem[];
  total: number;
  truncated: boolean;
};

/** Ответ /archive/search для admin/manager. */
export type ArchiveSearchApiResponse = ArchiveSearchResponse;

export type ProductionEstimate = {
  total_length_m: number;
  estimated_tracks: number;
  estimated_days: number;
};

export type ProductionCompanion = {
  kp_id: number;
  customer_name: string;
  order_number_1c: string;
  tracks: number;
  locked: boolean;
};

export type ProductionCompanyPreview = {
  tracks: number;
  solo_date: string | null;
  pour_days?: { date: string; tracks: number }[];
};

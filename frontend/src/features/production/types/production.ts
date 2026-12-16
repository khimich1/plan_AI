export interface PlanIntegrityItem {
  kind: string;
  message: string;
}

export interface PlanIntegrityReport {
  orphans: number;
  surplus: number;
  no_grade: number;
  items: PlanIntegrityItem[];
}

export interface PlanMetaSummary {
  id: string;
  name: string;
  created_at?: string;
  start_date?: string;
  tracks_count?: number;
  total_days?: number;
  total_tracks?: number;
  completed_days?: number[];
  /** Optimistic-lock version from SQLite production_plans. */
  version?: number;
  integrity?: PlanIntegrityReport;
  [key: string]: unknown;
}

export interface PlansMetadataResponse {
  plans: PlanMetaSummary[];
  active_plan_id: string | null;
}

export interface DayInfo {
  occupied: number;
  max: number;
  completed: boolean;
  day_number: number;
}

export interface GlobalCalendarResponse {
  start_date?: string;
  total_days?: number;
  days_info: Record<string, DayInfo>;
  completed_days: number[];
  plans_count: number;
  tracks_count?: number;
}

export interface DayPlateInfo {
  customer: string;
  plate_name: string;
  kp_date: string;
  kp_id: number | null;
  /** Номер счёта 1С из KP_offers.order_number_1c. Пусто и нет КП — null. */
  order_number_1c: string | null;
  length_m: number;
  width_mm: number;
  qty: number;
  reinforcement: number;
  load_code: number | null;
  /** Позиция из снимка после списания (остаётся в списке дня). */
  write_off_completed?: boolean;
  /** Марка бетона; «—» для legacy-планов без марки. */
  concrete_grade?: string;
}

export interface DayTrackDetail {
  track_number: number;
  /** 0-based индекс дорожки внутри плана (DELETE API). */
  plan_track_index: number;
  length: number | null;
  max_reinforcement: number;
  label: string | null;
  source_plan_id: string | null;
  source_plan_name: string | null;
  plates_info: DayPlateInfo[];
}

export interface DayPlanBlock {
  plan_id: string;
  plan_name: string;
  completed: boolean;
  tracks: DayTrackDetail[];
  from_sgp?: FromSgpItem[];
  from_sgp_qty?: number;
}

export interface FromSgpItem {
  sgp_id: number;
  target_kp_id: number;
  qty: number;
  plate_name?: string;
  length_m?: number | null;
  width_m?: number | null;
  load_class?: number | null;
  source?: string;
}

export interface DayViewResponse {
  date: string;
  plans: DayPlanBlock[];
  plans_count: number;
  total_tracks: number;
}

export interface CompleteDayResponse {
  plan_id: string;
  date: string;
  completed: boolean;
  moved_plates?: number;
  rejected_returned?: number;
  planned_qty_total?: number;
  completed_requested_qty?: number;
  rejected_requested_qty?: number;
  completed_kps?: number[];
  affected_kps?: number[];
  day_number?: number;
  rejected_plates?: number;
  rejected_positions?: number;
  skipped_without_kp_count?: number;
}

export interface RejectedPlateItem {
  track_number: number;
  plate_index: number;
  qty: number;
}

export type DayDocumentKind = "schema" | "breakdown" | "formovka";

export interface DayOccupancyResponse {
  occupancy: Record<string, number>;
  max_per_day: number;
  /** Per-day track cap (overrides); falls back to max_per_day when missing. */
  max_by_day: Record<string, number>;
}

export interface KpCandidatePlateItem {
  id: number;
  plate_name: string;
  length_m: number;
  width_m: number;
  load_class: number | null;
  qty: number;
  bucket?: "awaiting_plan" | "in_plan";
}

export type PromiseAllocStatus = "active" | "overdue";

export interface CandidatePromiseMeta {
  promised_date: string;
  week_start: string;
  status: PromiseAllocStatus;
  tracks: number;
}

export interface PromisedWeekKpItem {
  kp_id: number;
  promised_date: string;
  tracks: number;
  status: PromiseAllocStatus;
}

export interface PromisedWeekSummary {
  week_start: string;
  items: PromisedWeekKpItem[];
}

/** Строка блока «Обещано» — сводка недели + имя клиента из кандидата. */
export interface PromisedBlockItem extends PromisedWeekKpItem {
  week_start: string;
  customer_name?: string;
}

export interface PromiseExclusion {
  kp_id: number;
  week_start: string;
  reason: string;
}

export type PendingPromiseExclusion = {
  kpId: number;
  weekStart: string;
  kind: "whole" | "partial";
  plateId?: number;
};

export interface KpCandidateItem {
  kp_id: number;
  customer_name: string;
  creation_date: string;
  execution_terms: string;
  total_plates: number;
  completed_plates: number;
  completion_pct: number;
  in_plan_pct: number;
  total_length_m: number;
  remaining_qty?: number;
  in_plan_qty?: number;
  on_sgp_qty?: number;
  plates: KpCandidatePlateItem[];
  promise?: CandidatePromiseMeta | null;
  /** Номер счёта 1С, колонка KP_offers.order_number_1c. Пусто — нет счёта. */
  order_number_1c?: string | null;
  /** У КП есть партия графика поставки. Дату колонки не задаёт. */
  has_delivery_batch?: boolean;
}

export interface KpCandidatesResponse {
  items: KpCandidateItem[];
  count: number;
  promised_weeks?: PromisedWeekSummary[];
}

export type FilterMethod = "all" | "kp";

export interface FillTargetItem {
  date: string;
  tracks: number;
}

export type LayoutReinforcementOrder = "asc" | "desc";

export interface BuildPlanRequest {
  start_date: string;
  tracks_count: number;
  filter_method: FilterMethod;
  selected_kp_ids?: number[];
  selected_plate_ids?: Record<number, number[]>;
  /** КП → id строки kp_plates → количество для этого плана (не больше qty в БД). */
  selected_plate_qty?: Record<number, Record<number, number>>;
  active_plan_id?: string | null;
  /** Optimistic-lock version активного плана при дозаписи существующего плана. */
  expected_version?: number;
  plan_name?: string | null;
  fill_targets?: FillTargetItem[];
  /** asc — слабые первыми (по умолчанию); desc — сильные первыми (экспериментальный режим). */
  layout_reinforcement_order?: LayoutReinforcementOrder;
  /** Закрытие потребности со СГП (не уходит в оптимизатор). */
  sgp_reservations?: SgpReservationItem[];
  /** Снятые обещанные КП (причина обязательна). Backend T11 прочитает поле. */
  exclusions?: PromiseExclusion[];
}

export interface SgpReservationItem {
  sgp_id: number;
  target_kp_id: number;
  qty: number;
}

export interface BuildPlanSummary {
  total_tracks: number;
  total_days: number;
  selected_plates_count: number;
  kp_count: number;
  integrity?: PlanIntegrityReport;
}

export interface BuildPlanResponse {
  plan: Record<string, unknown> & { id?: string; name?: string; version?: number };
  stats: Record<string, unknown>;
  summary: BuildPlanSummary;
}

export interface DeletePlanResponse {
  plan_id: string;
  deleted: boolean;
}

/** GET /production/plans/{id} — payload плана + version. */
export type PlanDetailResponse = Record<string, unknown> & {
  id: string;
  version: number;
  integrity?: PlanIntegrityReport;
};

export interface RemoveTrackResponse {
  plan_id: string;
  date: string;
  track_index: number;
  plates_returned: number;
  saved_tracks_count: number;
  warnings?: string[] | null;
}

export interface WorkCalendarPayload {
  extra_holidays: string[];
  extra_workdays: string[];
}

/** Режим сетки месяца: кисть fill_targets vs редактирование max_tracks. */
export type CalendarViewMode = "planning" | "capacity";

export interface DayCapacityMapResponse {
  capacity: Record<string, number>;
}

export interface SaveDayCapacityRequest {
  date: string;
  max_tracks: number;
}

export interface SaveDayCapacityResponse {
  date: string;
  max_tracks: number;
}

export type ProductionTab = "calendar" | "create" | "plans" | "in-work" | "work-calendar" | "sgp";
// `create` — скрытый programmatic route с корзины календаря (не в ProductionTabs).

/** Отмеченные плиты КП для анализа подложек. */
export interface AnalyzeMarkedKp {
  kp_id: number;
  plate_ids: number[];
}

/** POST /production/analyze-substrates */
export interface AnalyzeSubstratesRequest {
  marked_kps: AnalyzeMarkedKp[];
  /** Самая ранняя дата колонки среди отмеченных. Пусто — даты нет. */
  launch_date: string | null;
}

export interface UrgentDeadlineDetail {
  type: string;
  deadline: string;
  qty: number;
  batch_name?: string;
  [key: string]: unknown;
}

export interface UrgentPosition {
  plate_id: number;
  kp_id: number;
  plate_name: string;
  qty_remaining: number;
  deadline: string;
  deadline_source: string;
  deadline_details: UrgentDeadlineDetail[];
  conflict: string | null;
}

export interface SubstrateRecommendation {
  plate_id: number;
  kp_id: number;
  plate_name: string;
  qty_recommended: number;
  under_plate_id: number;
  under_kp_id: number;
  under_plate_name: string;
  needed_by: string;
  storage_days: number;
  saving_mm: number;
  saving_m: number;
}

export interface CapacityOption {
  action: "bump_fill" | "propose_day";
  date: string;
  add_tracks: number;
  free: number;
}

export interface CapacityDeficit {
  tracks_needed: number;
  tracks_available: number;
  tracks_missing: number;
  deficit_until: string;
  options: CapacityOption[];
}

export interface AnalysisMeta {
  orders_count: number;
  analysis_duration_ms: number;
  optimization_status: "ok" | "partial" | "error";
  error_message: string | null;
}

export interface AnalyzeSubstratesResponse {
  urgent_positions: UrgentPosition[];
  substrate_recommendations: SubstrateRecommendation[];
  capacity_deficit: CapacityDeficit | null;
  analysis_meta: AnalysisMeta;
}

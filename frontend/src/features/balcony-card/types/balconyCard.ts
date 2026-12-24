export type BalconyCardStatus = "draft" | "on_review" | "confirmed";

export type BalconyCardListItem = {
  id: number;
  title: string;
  customer_name: string | null;
  amo_deal_id: string | null;
  status: BalconyCardStatus;
  updated_at: string;
  has_drawing: boolean;
};

export type BalconyCardItem = {
  id?: number;
  sort_order?: number;
  mark_name: string;
  qty: number;
  concrete_m3: number;
  qty_by_row: Record<string, number>;
};

export type BalconyCardEmbed = {
  template_row: number;
  name: string | null;
  unit_price: number | null;
};

export type BalconyCardDetail = {
  id: number;
  title: string;
  customer_name: string | null;
  comment: string | null;
  amo_deal_id: string | null;
  status: BalconyCardStatus;
  concrete_class: string | null;
  concrete_label: string | null;
  drawing_filename: string | null;
  has_drawing: boolean;
  created_by: number;
  updated_by: number | null;
  updated_by_name?: string | null;
  created_at: string;
  updated_at: string;
  qty_sum: number;
  items: BalconyCardItem[];
  embeds: BalconyCardEmbed[];
};

export type BalconyCardCreatePayload = {
  title: string;
  customer_name?: string | null;
  comment?: string | null;
  amo_deal_id?: string | null;
};

export type BalconyCardAdminPatch = {
  title?: string;
  customer_name?: string | null;
  comment?: string | null;
  amo_deal_id?: string | null;
  concrete_class?: string | null;
  concrete_label?: string | null;
  items?: BalconyCardItem[];
  embeds?: BalconyCardEmbed[];
};

export const BALCONY_STATUS_LABEL: Record<BalconyCardStatus, string> = {
  draft: "черновик",
  on_review: "на проверке",
  confirmed: "подтверждён",
};

export const CONCRETE_CLASSES = ["15", "20", "22.5", "25", "30Р", "30Г", "40Г"] as const;
export const MAX_MARKS = 50;

export type BalconyCropKind = "spec" | "steel";

export type BalconyCrop = {
  id: number;
  kind: BalconyCropKind;
  mark_hint: string | null;
  filename: string;
  content_type: string;
  created_at: string;
};

export type BalconyPdfPageRole = "spec" | "steel" | "both" | "no_steel" | "skip";

export type BalconyPdfPage = {
  page_number: number;
  role: BalconyPdfPageRole;
  stamp_excluded: boolean;
  crops: { kind: BalconyCropKind }[];
};

export type BalconyPdfLayout = {
  pages: BalconyPdfPage[];
  crops: BalconyCrop[];
  composition_unchanged: boolean;
};

export const PDF_PAGE_ROLE_LABEL: Record<BalconyPdfPageRole, string> = {
  spec: "Спецификация",
  steel: "Ведомость стали",
  both: "Обе таблицы на листе",
  no_steel: "Лист без ведомости",
  skip: "Пропуск",
};

export type BalconyOcrFlag = {
  code: string;
  message: string;
  suggested_value: unknown;
  details: Record<string, unknown>;
};

export type BalconyOcrItem = {
  mark_name: string;
  concrete_m3: number | null;
  qty_by_row: Record<string, number>;
  suggested_qty_by_row: Record<string, number>;
  mass_kg_ocr: number | null;
};

export type BalconyOcrDraft = {
  items: BalconyOcrItem[];
  flags: BalconyOcrFlag[];
  steel_grid: string[][] | null;
  spec_grid: string[][] | null;
  composition_unchanged: boolean;
  crop_ids: number[];
};

export type BalconyOcrApplyItem = {
  mark_name: string;
  qty: number;
  concrete_m3: number | null;
  qty_by_row: Record<string, number>;
};

export type BalconyOcrApply = {
  items: BalconyOcrApplyItem[];
  flags: BalconyOcrFlag[];
  composition_unchanged: boolean;
  status_unchanged: boolean;
};

export const OCR_FLAG_LABEL: Record<string, string> = {
  mass_mismatch: "Масса",
  empty_diameter: "Диаметр",
  header_total: "Итог в шапке",
  source_conflict: "Спецификация и ведомость",
  empty_qty: "Пустое количество",
  steel_sum_mismatch: "Сумма стали",
  no_steel_schedule: "Нет ведомости стали",
  empty_grid: "Пустая сетка",
  concrete_mass_swap: "Бетон и масса",
  mark_mismatch: "Марки таблиц",
  mark_hint_mismatch: "Подсказка марки",
  embed_suggested: "Закладные",
  merged_spec_row: "Склеенные строки спецификации",
  shifted_diameter_header: "Сдвиг шапки диаметра",
  mark_ocr_suspect: "Сомнительная марка",
  unlinked_candidate: "Спецификация без марки",
  mark_link_failed: "Связь по марке не удалась",
  table_mark_missing: "Марка таблицы не прочитана",
};

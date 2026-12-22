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

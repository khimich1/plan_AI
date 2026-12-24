import type { BalconyCardItem, BalconyOcrApplyItem } from "@/features/balcony-card/types/balconyCard";

const qtyByRowAsStrings = (qtyByRow: Record<string, number> | Record<number, number>): Record<string, number> => {
  const next: Record<string, number> = {};
  for (const [row, qty] of Object.entries(qtyByRow)) {
    next[String(row)] = Number(qty);
  }
  return next;
};

/** Fill form fields from OCR apply payload. Kit qty, embeds and prices stay as the human left them. */
export const mergeOcrDraftIntoItems = (
  current: BalconyCardItem[],
  draftItems: BalconyOcrApplyItem[],
): BalconyCardItem[] => {
  if (draftItems.length === 0) {
    return current;
  }
  if (current.length === 1 && draftItems.length === 1) {
    return [mergeOne(current[0], draftItems[0])];
  }
  const unused = [...current];
  const merged: BalconyCardItem[] = [];
  for (const draft of draftItems) {
    const matchIndex = unused.findIndex((item) => item.mark_name.trim() === draft.mark_name.trim());
    const existing = matchIndex >= 0 ? unused.splice(matchIndex, 1)[0] : undefined;
    merged.push(mergeOne(existing, draft));
  }
  return [...merged, ...unused];
};

const mergeOne = (
  existing: BalconyCardItem | undefined,
  draft: BalconyOcrApplyItem,
): BalconyCardItem => ({
  id: existing?.id,
  sort_order: existing?.sort_order,
  mark_name: draft.mark_name,
  qty: existing?.qty ?? 0,
  concrete_m3: draft.concrete_m3 ?? existing?.concrete_m3 ?? 0.01,
  qty_by_row: {
    ...(existing?.qty_by_row ?? {}),
    ...qtyByRowAsStrings(draft.qty_by_row),
  },
});

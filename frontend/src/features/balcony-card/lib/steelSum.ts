import { STEEL_SUM_ROWS } from "@/features/balcony-card/lib/templateRows";

const asNumber = (value: unknown): number => {
  const parsed = typeof value === "number" ? value : Number(value);
  return Number.isFinite(parsed) ? parsed : 0;
};

/** Client-side rebar sum for rows 13–22, 24–35, 37–47, 49–50. Does not block save. */
export const steelSumKg = (qtyByRow: Record<string, number> | Record<number, number>): number => {
  let total = 0;
  for (const row of STEEL_SUM_ROWS) {
    const value =
      (qtyByRow as Record<string, number>)[String(row)] ??
      (qtyByRow as Record<number, number>)[row];
    total += asNumber(value);
  }
  return Math.round(total * 1000) / 1000;
};

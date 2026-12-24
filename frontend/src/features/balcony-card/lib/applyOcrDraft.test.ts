import { describe, expect, it } from "vitest";
import { mergeOcrDraftIntoItems } from "@/features/balcony-card/lib/applyOcrDraft";

describe("mergeOcrDraftIntoItems", () => {
  it("keeps kit qty and fills draft steel without inventing quantity", () => {
    const merged = mergeOcrDraftIntoItems(
      [
        {
          mark_name: "БП-1-1",
          qty: 6,
          concrete_m3: 0.58,
          qty_by_row: { "15": 1 },
        },
      ],
      [
        {
          mark_name: "БП-1-1",
          qty: 0,
          concrete_m3: 0.58,
          qty_by_row: { "15": 2.36, "26": 11.8 },
        },
      ],
    );
    expect(merged[0].qty).toBe(6);
    expect(merged[0].qty_by_row["15"]).toBe(2.36);
    expect(merged[0].qty_by_row["26"]).toBe(11.8);
    expect(merged[0].qty_by_row["25"]).toBeUndefined();
  });
});

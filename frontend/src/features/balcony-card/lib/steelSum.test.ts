import { describe, expect, it } from "vitest";
import { steelSumKg } from "./steelSum";

describe("steelSumKg", () => {
  it("sums only rebar rows and ignores rolled steel, embeds and prices", () => {
    const sum = steelSumKg({
      15: 2.36,
      25: 6.94,
      26: 11.8,
      27: 93.44,
      30: 18.4,
      51: 10,
      52: 5,
      85: 3,
      103: 8,
    });
    expect(sum).toBeCloseTo(132.94, 3);
  });

  it("treats empty values as zero", () => {
    expect(steelSumKg({})).toBe(0);
  });
});

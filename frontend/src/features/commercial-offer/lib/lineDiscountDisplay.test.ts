import { describe, expect, it } from "vitest";
import {
  discountPercentsLabel,
  discountedUnitPrice,
  lineDiscountedSum,
  resolvedLineDiscount,
} from "@/features/commercial-offer/lib/lineDiscountDisplay";

describe("discountedUnitPrice", () => {
  it("applies 10% discount", () => {
    expect(discountedUnitPrice(42508, 10)).toBeCloseTo(38257.2, 5);
  });

  it("returns list price at 0%", () => {
    expect(discountedUnitPrice(42508, 0)).toBe(42508);
  });

  it("returns zero at 100%", () => {
    expect(discountedUnitPrice(42508, 100)).toBe(0);
  });

  it("raises the price when the percent is negative", () => {
    expect(discountedUnitPrice(23734, -5)).toBeCloseTo(24920.7, 5);
  });

  it("returns null for invalid price", () => {
    expect(discountedUnitPrice("not-a-price", 10)).toBeNull();
  });
});

describe("line discount display", () => {
  it("lets an empty column follow the header and keeps an explicit zero", () => {
    expect(resolvedLineDiscount(undefined, 12)).toBe(12);
    expect(resolvedLineDiscount(null, 12)).toBe(12);
    expect(resolvedLineDiscount("", 12)).toBe(12);
    expect(resolvedLineDiscount(0, 12)).toBe(0);
    expect(resolvedLineDiscount(-5, 12)).toBe(-5);
  });

  it("quantizes the line sum from list price, factor and quantity", () => {
    expect(lineDiscountedSum(31517, 2, 10)).toBe(56730.6);
    expect(lineDiscountedSum(25851, 3, 0)).toBe(77553);
    expect(lineDiscountedSum(23734, 4, -5)).toBe(99682.8);
  });

  it("prints one percent or «разная»", () => {
    expect(discountPercentsLabel([5, 5, 5, 5, 5])).toBe("5%");
    expect(discountPercentsLabel([-5, -5])).toBe("−5%");
    expect(discountPercentsLabel([10, 0])).toBe("разная");
  });
});

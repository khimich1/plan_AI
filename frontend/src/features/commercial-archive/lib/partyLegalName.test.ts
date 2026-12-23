import { describe, expect, it } from "vitest";
import { isBrokenDirectoryName, isRejectedLegalName } from "./partyLegalName";

describe("isRejectedLegalName", () => {
  it.each([
    "",
    "   ",
    "2926011099",
    "００１２３",
    "00-00003532",
    "Б00000077",
    "БП0000193",
    "0Б-000001",
    "0В-000389",
    "0B-000001",
    "0V-000389",
    "TU-000014",
    "UZ-000028",
    "SU-000001",
    "УТ-00000001",
    "UT-00000001",
    "TEST-14c593bc94",
  ])("rejects %s", (name) => {
    expect(isRejectedLegalName(name)).toBe(true);
  });

  it.each(["АЗК212", "21 ВЕК ООО", "ДОРОЖНЫЙ АРСЕНАЛ ООО"])("accepts %s", (name) => {
    expect(isRejectedLegalName(name)).toBe(false);
  });
});

describe("isBrokenDirectoryName", () => {
  it("treats АЗК212 as a legal directory name", () => {
    expect(isBrokenDirectoryName("АЗК212", null, "БП0000193")).toBe(false);
  });

  it("treats a leaked 1C code stored as the row name as broken", () => {
    expect(isBrokenDirectoryName("0Б-000001", null, "0Б-000001")).toBe(true);
  });

  it("treats another row's 1C code stored as the name as broken", () => {
    expect(isBrokenDirectoryName("0Б-000001", null, "00-00009999")).toBe(true);
  });
});

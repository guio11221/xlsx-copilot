import { describe, expect, it } from "vitest";
import { columnLetter, formatAddress, parseAddress } from "../src/excel/address.ts";
import { dateToSerial, serialToDate } from "../src/excel/dates.ts";

describe("endereços", () => {
  it.each([[1, "A"], [26, "Z"], [27, "AA"], [702, "ZZ"], [703, "AAA"], [16_384, "XFD"]])("coluna %i é %s", (col, letter) => {
    expect(columnLetter(col)).toBe(letter);
    expect(parseAddress(`${letter}1`)).toEqual({ row: 1, col });
  });

  it("vai e volta sem mudar", () => {
    expect(formatAddress(parseAddress("xfd1048576")!)).toBe("XFD1048576");
  });

  it.each(["", "A0", "1A", "A", "XFE1", "A1048577", "A1:B2", " A1", "$A$1"])("recusa %j", (address) => {
    expect(parseAddress(address)).toBeNull();
  });
});

describe("datas", () => {
  it.each([["1900-01-01", 1], ["1900-02-28", 59], ["1900-03-01", 61], ["2025-01-01", 45_658], ["2024-02-29", 45_351]])(
    "%s é o número %i",
    (date, serial) => {
      expect(dateToSerial(date)).toBe(serial);
      expect(serialToDate(serial)).toBe(date);
    },
  );

  it.each(["2025-02-29", "2025-13-01", "1899-12-31", "01/02/2025", "2025-1-1"])("recusa %s", (date) => {
    expect(dateToSerial(date)).toBeNull();
  });
});

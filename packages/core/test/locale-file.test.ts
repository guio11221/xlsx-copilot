import { expect, it } from "vitest";
import { fromFileFormula } from "../src/index.ts";

it("aceita TRUE() e FALSE() do LibreOffice, sem mexer em textos nem em outros nomes", () => {
  expect(fromFileFormula('IF(A1=TRUE(),FALSE(),"TRUE()")')).toBe('IF(A1=TRUE,FALSE,"TRUE()")');
  expect(fromFileFormula("_xlfn.XLOOKUP(A1,B:B,C:C)")).toBe("XLOOKUP(A1,B:B,C:C)");
});

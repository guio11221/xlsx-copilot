import { FUNCTIONS, type NumericFormat } from "@xlsx-copilot/core";
import { expect, it } from "vitest";
import { FUNCTION_GROUPS } from "../src/editing/function-groups.ts";
import { inferFormat } from "../src/editing/infer-format.ts";

it("mostra todas as funções nos menus, cada uma uma vez", () => {
  expect(Object.values(FUNCTION_GROUPS).flat().sort()).toEqual(Object.keys(FUNCTIONS).sort());
});

it.each<[string, string | undefined]>([
  ["TODAY()", "date"],
  ["TODAY()+30", "date"],
  ["A1+30", "date"],
  ["A1-TODAY()", undefined],
  ["YEAR(A1)", undefined],
  ["SUMIFS(B1:B9,A1:A9,1)", "currency"],
  ["SUMIFS(C1:C9,B1:B9,1)", undefined],
  ["SUMIF(B1:B9,1,C1:C9)", undefined],
  ["B1*10%", "currency"],
  ["IF(A1>0,B1,0)", "currency"],
  ["B1/B2", undefined],
])("formato de %s", (formula, expected) => {
  const formats: Record<number, NumericFormat> = { 1: { type: "date" }, 2: { type: "currency", currency: "BRL" } };
  expect(inferFormat(formula, ({ col }) => formats[col])?.type).toBe(expected);
});

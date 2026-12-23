import { describe, expect, it } from "vitest";
import {
  adjustFormula,
  compileWorkbook,
  fromPortuguese,
  isError,
  previewWorkbook,
  qualifyFormula,
  renameSheetInFormula,
  toPortuguese,
  type CellValue,
  type FreeCell,
  type WorkbookSpec,
} from "../src/index.ts";

const book = (sheets: Record<string, Record<string, FreeCell>>): WorkbookSpec => ({
  version: 1,
  sheets: Object.entries(sheets).map(([name, cells]) => ({ name, blocks: [], cells })),
});

/** Calcula uma fórmula na primeira aba, ao lado de duas com valores. */
function calc(formula: string): CellValue {
  const spec = book({
    Resumo: { A1: { value: 1000 }, C1: { formula } },
    Taxas: { A1: { value: "luz" }, B1: { value: 2 }, A2: { value: "gás" }, B2: { value: 3 } },
    "Vendas d'água": { B1: { value: 5 }, B2: { value: 7 } },
  });
  const value = previewWorkbook(spec).sheets[0]!.cells.find(({ col }) => col === 3)!.value;
  return isError(value) ? value.error : value;
}

describe("cálculo entre abas", () => {
  it.each<[string, CellValue]>([
    ["Taxas!B1*A1", 2000],
    ["taxas!$B$1+1", 3],
    ["'Taxas'!B2", 3],
    ["SUM('Vendas d''água'!B1:B2,Taxas!B1:B2)", 17],
    ["Taxas!Z9", 0],
    ['VLOOKUP("gás",Taxas!A1:B2,2,FALSE)', 3],
    ['SUMIF(Taxas!A1:A2,"luz",\'Vendas d\'\'água\'!B1:B2)', 5],
    ["COUNTIF(Taxas!B1:B2,\">2\")", 1],
    ["Resumo!A1", 1000],
    ["Nada!A1", "#REF!"],
    ["SUM(Nada!A1:A2)", "#REF!"],
    ["VLOOKUP(1,Nada!A1:B2,2,FALSE)", "#REF!"],
    ["Taxas!#REF!", "#REF!"],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));

  it("calcula na ordem certa, mesmo com idas e voltas entre as abas", () => {
    const spec = book({ A: { A1: { formula: "B!A1+1" }, A2: { value: 1 } }, B: { A1: { formula: "A!B1*2" } } });
    spec.sheets[0]!.cells!.B1 = { formula: "A2+4" };
    const { sheets, problems } = previewWorkbook(spec);
    expect(problems).toEqual([]);
    expect(sheets[0]!.cells.find(({ row, col }) => row === 1 && col === 1)!.value).toBe(11);
  });

  it("lê tabelas e totais de outra aba", () => {
    const spec = book({ Resumo: { A1: { formula: "SUM(Dados!A2:A3)" } }, Dados: {} });
    spec.sheets[1]!.blocks = [{ type: "table", id: "t", at: "A1", columns: [{ key: "v", header: "V", type: "number" }], rows: [{ v: 4 }, { v: 6 }] }];
    expect(previewWorkbook(spec).sheets[0]!.cells[0]!.value).toBe(10);
  });

  it("aponta ciclos e abas que não existem", () => {
    const { problems } = previewWorkbook(book({ A: { A1: { formula: "B!A1" }, A2: { formula: "Nada!A1" } }, B: { A1: { formula: "A!A1" } } }));
    expect(problems.map(({ code, message }) => [code, message])).toEqual([
      ["FORMULA_UNKNOWN_SHEET", 'Não existe uma aba chamada "Nada".'],
      ["FORMULA_CIRCULAR_REFERENCE", "Referência circular: A!A1 → B!A1 → A!A1."],
    ]);
  });

  it("grava o nome entre aspas quando o Excel exige", () => {
    const names = ["Vendas", "Vendas de maio", "2024", "ABC1", "R1C1", "Ação", "D'água"];
    const spec = book(Object.fromEntries(names.map((name) => [name, {}])));
    spec.sheets[0]!.cells = Object.fromEntries(names.map((name, index) => [`A${index + 1}`, { formula: `'${name.replace("'", "''")}'!Z9` }]));
    const result = compileWorkbook(spec);
    expect(result.ok && result.workbook.sheets[0]!.cells.map(({ formula }) => formula)).toEqual(
      ["Vendas!Z9", "'Vendas de maio'!Z9", "'2024'!Z9", "'ABC1'!Z9", "'R1C1'!Z9", "Ação!Z9", "'D''água'!Z9"],
    );
  });

  it.each([
    ["Taxas!", /Faltou o endereço/],
    ["Taxas!SUM(A1)", /Faltou o endereço/],
    ["SUM(Jan:Mar!A1)", /não é reconhecido/],
    ["'Minha aba'", /ponto de exclamação/],
    ["Taxas!A1:B2", /intervalo/],
  ])("explica o erro em %s", (formula, message) => {
    const { problems } = previewWorkbook(book({ Resumo: { A1: { formula } }, Taxas: {} }));
    expect(problems[0]!.message).toMatch(message);
  });
});

describe("mudanças nos endereços", () => {
  const place = { changedSheet: "Taxas", formulaSheet: "Resumo" };
  it.each<[string, () => string, string]>([
    ["copiar desloca e mantém a aba", () => adjustFormula("Taxas!A1+'O x'!$B$2:C3", { kind: "copy", rows: 1, cols: 1 }), "Taxas!B2+'O x'!$B$2:D4"],
    ["inserir só afeta a aba que mudou", () => adjustFormula("A5+taxas!A5+Outra!A5", { kind: "insert", axis: "row", at: 1, count: 2 }, place), "A5+taxas!A7+Outra!A5"],
    ["excluir", () => adjustFormula("SUM(Taxas!A1:A5)+Taxas!A2", { kind: "delete", axis: "row", at: 2, count: 1 }, place), "SUM(Taxas!A1:A4)+#REF!"],
    ["textos e nomes ficam", () => adjustFormula("\"Taxas!A5\"&'A5 b'!A1", { kind: "insert", axis: "row", at: 1, count: 1 }, { changedSheet: "x", formulaSheet: "x" }), "\"Taxas!A5\"&'A5 b'!A1"],
    ["qualificar", () => qualifyFormula("A1+Taxas!B1+SUM(C1:C2)", "O x"), "'O x'!A1+Taxas!B1+SUM('O x'!C1:C2)"],
    ["renomear", () => renameSheetInFormula("taxas!A1&\"Taxas!A1\"&Taxas2!A1", "Taxas", "Minhas taxas"), "'Minhas taxas'!A1&\"Taxas!A1\"&Taxas2!A1"],
    ["excluir a aba", () => renameSheetInFormula("SUM('Taxas'!A1:B2)+A1", "Taxas", null), "SUM(#REF!)+A1"],
    ["traduzir mantém o nome", () => fromPortuguese("SOMA('Soma; 1,5'!A1;Verdadeiro!B1;1,5)"), "SUM('Soma; 1,5'!A1,Verdadeiro!B1,1.5)"],
    ["traduzir de volta", () => toPortuguese("SUM('a, 1.5'!A1,#REF!)"), "SOMA('a, 1.5'!A1;#REF!)"],
  ])("%s", (_name, run, expected) => expect(run()).toBe(expected));
});

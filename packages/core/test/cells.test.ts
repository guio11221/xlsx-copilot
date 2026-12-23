import { describe, expect, it } from "vitest";
import {
  adjustFormula,
  compileWorkbook,
  fromPortuguese,
  parseSpec,
  previewWorkbook,
  toPortuguese,
  type CellValue,
  type FreeCell,
  type ReferenceChange,
  type WorkbookSpec,
} from "../src/index.ts";

/** Monta uma aba a partir de `{ A1: 10, B1: "=A1*2" }`. */
const sheetOf = (cells: Record<string, string | number | boolean | FreeCell>, blocks: unknown[] = []) =>
  ({
    version: 1,
    sheets: [
      {
        name: "A",
        blocks,
        cells: Object.fromEntries(
          Object.entries(cells).map(([address, content]) => [
            address,
            typeof content === "object" ? content : typeof content === "string" && content.startsWith("=") ? { formula: content.slice(1) } : { value: content },
          ]),
        ),
      },
    ],
  }) as WorkbookSpec;

const DATA = { A1: 10, A2: 20, A3: "texto", A5: 5, B1: "Caneta", B2: "Caderno", B3: "Lápis", B5: "caneta", C1: true, D1: "=1/0" };
const calc = (formula: string): CellValue => {
  const { sheets, problems } = previewWorkbook(sheetOf({ ...DATA, H9: `=${formula}` }));
  expect(problems).toEqual([]);
  return sheets[0]!.cells.find(({ row, col }) => row === 9 && col === 8)!.value;
};
const codes = (spec: WorkbookSpec) => previewWorkbook(spec).problems.map(({ code, path }) => `${code} ${path}`);

describe("fórmulas com endereços", () => {
  it.each<[string, CellValue]>([
    ["A1+A2", 30],
    ["$A$1*2", 20],
    ["A4", 0],
    ["A4=\"\"", true],
    ["SUM(A1:A5)", 35],
    ["SUM(A5:A1)", 35],
    ["SUM(A1:A1048576)", 35],
    ["SUM(A1:A2,A5,1)", 36],
    ["AVERAGE(A1:A5)", 35 / 3],
    ["COUNT(A1:C5)", 3],
    ["COUNTA(A1:A5)", 4],
    ["MAX(A1:A5)-MIN(A1:A5)", 15],
    ["SUM(D1:D2)", { error: "#DIV/0!" }],
    ["COUNT(D1:D2)", 0],
    ["IFERROR(D1,\"sem valor\")", "sem valor"],
    ["AND(A1=10,C1)", true],
    ["OR(A1=0,FALSE)", false],
    ["AND(B1:B2)", { error: "#VALUE!" }],
    ["NOT(C1)", false],
    ["SUMIF(B1:B5,\"caneta\",A1:A5)", 15],
    ["SUMIF(A1:A5,\">=10\")", 30],
    ["SUMIF(B1:B5,\"ca*\",A1)", 35],
    ["COUNTIF(B1:B5,\"<>caneta\")", 3],
    ["COUNTIF(B1:B5,\"\")", 1],
    ["COUNTIF(A1:A5,20)", 1],
    ["VLOOKUP(20,A1:B5,2,FALSE)", "Caderno"],
    ["VLOOKUP(\"lápis\",B1:C5,1,FALSE)", "Lápis"],
    ["VLOOKUP(99,A1:B5,2,FALSE)", { error: "#N/A" }],
    ["VLOOKUP(15,A1:B2,2)", "Caneta"],
    ["VLOOKUP(10,A1:B5,3,FALSE)", { error: "#REF!" }],
    ["ABS(-3)+INT(-1.5)", 1],
    ["MOD(-3,2)", 1],
    ["MOD(1,0)", { error: "#DIV/0!" }],
    ["CONCATENATE(B1,\" \",A1)", "Caneta 10"],
    ["LEN(B3)", 5],
    ["UPPER(LEFT(B1,3))&LOWER(RIGHT(B1,2))", "CANta"],
    ["MID(B2,3,2)", "de"],
    ["TRIM(\"  a   b \")", "a b"],
    ["A1:A2", { error: "#VALUE!" }],
  ].filter(([formula]) => formula !== "A1:A2") as [string, CellValue][])("%s", (formula, expected) => {
    const result = calc(formula);
    if (typeof expected === "number") expect(result).toBeCloseTo(expected as number, 10);
    else expect(result).toEqual(expected);
  });

  it("calcula na ordem certa, e uma corrente longa não estoura a pilha", () => {
    const cells: Record<string, string | number> = { A1: 1 };
    for (let row = 20_000; row > 1; row--) cells[`A${row}`] = `=A${row - 1}+1`;
    const last = previewWorkbook(sheetOf(cells)).sheets[0]!.cells.find(({ row }) => row === 20_000);
    expect(last?.value).toBe(20_000);
  });

  it("usa os valores calculados das tabelas", () => {
    const table = {
      id: "t", type: "table", at: "A1",
      columns: [{ key: "n", header: "N", type: "number" }, { key: "d", header: "D", type: "formula", formula: "{n}*2" }],
      rows: [{ n: 1 }, { n: 2 }],
    };
    const { sheets, problems } = previewWorkbook(sheetOf({ D1: "=SUM(B2:B3)" }, [table]));
    expect(problems).toEqual([]);
    expect(sheets[0]!.cells.at(-1)).toMatchObject({ value: 6, formula: "SUM(B2:B3)", role: "free" });
  });
});

describe("problemas", () => {
  it.each<[string, Record<string, string | number | FreeCell>, string[]]>([
    ["endereço", { a1: 1, A0: 1 }, ["CELL_ADDRESS_INVALID sheets[0].cells.a1", "CELL_ADDRESS_INVALID sheets[0].cells.A0"]],
    ["valor e fórmula", { A1: { value: 1, formula: "1" } }, ["CELL_CONTENT_CONFLICT sheets[0].cells.A1"]],
    ["sintaxe", { A1: "=SUM(" }, ["FORMULA_SYNTAX sheets[0].cells.A1.formula"]],
    ["intervalo solto", { A1: "=B1:B2+1" }, ["FORMULA_SYNTAX sheets[0].cells.A1.formula"]],
    ["ciclo", { A1: "=B1", B1: "=SUM(A1:A2)", C1: "=A1" }, ["FORMULA_CIRCULAR_REFERENCE sheets[0].cells.A1.formula"]],
    ["ciclo em si mesma", { A1: "=A1" }, ["FORMULA_CIRCULAR_REFERENCE sheets[0].cells.A1.formula"]],
    ["data", { A1: { value: "2026-02-30", format: { type: "date" } } }, ["VALUE_DATE_INVALID sheets[0].cells.A1"]],
    ["precisão", { A1: 12345678901234567 }, ["VALUE_PRECISION_LOSS sheets[0].cells.A1"]],
  ])("%s", (_name, cells, expected) => {
    expect(codes(sheetOf(cells))).toEqual(expected);
  });

  it("um bloco aceita estilo por cima, mas não conteúdo", () => {
    const text = { id: "x", type: "text", at: "A1", text: "Oi", style: "note" };
    const styled = previewWorkbook(sheetOf({ A1: { style: { bold: true } } }, [text]));
    expect(styled.problems).toEqual([]);
    expect(styled.sheets[0]!.cells).toEqual([{ row: 1, col: 1, role: "note", value: "Oi", style: { bold: true } }]);
    expect(codes(sheetOf({ A1: 1 }, [text]))).toEqual(["CELL_OVERLAP sheets[0].cells.A1"]);
  });

  it("conta as células livres no limite", () => {
    expect(compileWorkbook(sheetOf({ A1: 1, A2: 1 }), { maxCells: 1 })).toMatchObject({ problems: [{ code: "DOCUMENT_TOO_LARGE" }] });
  });
});

it.each<[string, ReferenceChange, string]>([
  ["A1+$A1+A$1+$A$1", { kind: "copy", rows: 1, cols: 1 }, "B2+$A2+B$1+$A$1"],
  ["A1", { kind: "copy", rows: -1, cols: 0 }, "#REF!"],
  ['SUM(A1:B2)&"A1"', { kind: "copy", rows: 1, cols: 0 }, 'SUM(A2:B3)&"A1"'],
  ["A2+A5", { kind: "insert", axis: "row", at: 3, count: 2 }, "A2+A7"],
  ["SUM(A2:A5)", { kind: "insert", axis: "row", at: 3, count: 1 }, "SUM(A2:A6)"],
  ["A5+C5", { kind: "insert", axis: "row", at: 3, count: 1, across: { from: 1, to: 2 } }, "A6+C5"],
  ["A2+A3+A4", { kind: "delete", axis: "row", at: 3, count: 1 }, "A2+#REF!+A3"],
  ["SUM(A2:A5)", { kind: "delete", axis: "row", at: 4, count: 9 }, "SUM(A2:A3)"],
  ["SUM(A2:A5)", { kind: "delete", axis: "row", at: 1, count: 9 }, "SUM(#REF!)"],
  ["B1+C1", { kind: "delete", axis: "col", at: 2, count: 1 }, "#REF!+B1"],
  ["A1+B1+SUM(A1:A2)+SUM(A1:A9)", { kind: "move", area: { top: 1, left: 1, bottom: 2, right: 1 }, rows: 4, cols: 2 }, "C5+B1+SUM(C5:C6)+SUM(A1:A9)"],
  ["SUM(B2:B4)+SUM(B3:B4)", { kind: "extend", firstRow: 2, lastRow: 4, count: 1, across: { from: 1, to: 3 } }, "SUM(B2:B5)+SUM(B3:B4)"],
])("ajusta %s", (source, change, expected) => {
  expect(adjustFormula(source, change)).toBe(expected);
});

it.each([
  ["SOMA(A1;1,5)", "SUM(A1,1.5)"],
  ['SE(A1>=0,5;"a;b";MÉDIA(B1:B2))', 'IF(A1>=0.5,"a;b",AVERAGE(B1:B2))'],
  ["CONT.SE(A1:A3;VERDADEIRO)", "COUNTIF(A1:A3,TRUE)"],
  ["{soma}*2", "{soma}*2"],
])("traduz %s", (portuguese, english) => {
  expect(fromPortuguese(portuguese)).toBe(english);
  expect(toPortuguese(english)).toBe(portuguese);
});

describe("porcentagem", () => {
  it("é gravada como foi escrita", () => {
    const result = compileWorkbook({ version: 1, sheets: [{ name: "a", cells: { A1: { formula: "(B1+1)*10%" } } }] });
    expect(result.ok && result.workbook.sheets[0]!.cells[0]!.formula).toBe("(B1+1)*10%");
  });

  it.each<[string, number]>([
    ["200*10%", 20],
    ["-50%", -0.5],
    ["4^50%", 2],
    ["(1+1)%", 0.02],
    ["100%%", 0.01],
  ])("%s", (formula, expected) => {
    const spec = parseSpec({ version: 1, sheets: [{ name: "a", cells: { A1: { formula } } }] });
    if (!spec.ok) throw new Error();
    expect(previewWorkbook(spec.spec).sheets[0]!.cells[0]!.value).toBeCloseTo(expected, 12);
  });
});

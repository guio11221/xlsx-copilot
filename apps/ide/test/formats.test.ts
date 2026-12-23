import { previewWorkbook, type FreeCell, type NumericFormat, type SheetSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { toClip } from "../src/document/clip.ts";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { fillCells } from "../src/document/fill.ts";
import { parseFreeInput, parseInput, toEditText, toFreeEditText } from "../src/document/input.ts";
import { inferFormat } from "../src/editing/infer-format.ts";
import { FORMAT_CODES, QUICK_FORMATS, quickFormatOf } from "../src/editing/number-formats.ts";
import { displayCell, displayValue } from "../src/grid/display.ts";

const custom = (code: string) => ({ type: "custom", code }) as const;
const HOUR = custom("hh:mm");
const A1 = { top: 1, left: 1, bottom: 1, right: 1 };
const run = (sheet: Partial<SheetSpec>, ...commands: Command[]): SheetSpec =>
  commands.reduce<WorkbookSpec>(applyCommand, { version: 1, sheets: [{ name: "A", blocks: [], ...sheet }] }).sheets[0]!;
const format = (wanted: NumericFormat | null, area = A1): Command => ({ type: "formatCells", sheet: 0, area, format: wanted });

describe("digitar horas", () => {
  it.each<[string, FreeCell]>([
    ["14:30", { value: 14.5 / 24, format: HOUR }],
    ["8:05", { value: (8 * 60 + 5) / 1440, format: HOUR }],
    ["14:30:15", { value: (14 * 3600 + 30 * 60 + 15) / 86_400, format: custom("hh:mm:ss") }],
    ["0:01:02,5", { value: 62.5 / 86_400, format: custom("hh:mm:ss.0") }],
    ["2:30 PM", { value: 14.5 / 24, format: custom("h:mm AM/PM") }],
    ["12:00 am", { value: 0, format: custom("h:mm AM/PM") }],
    ["36:00", { value: 1.5, format: custom("[h]:mm") }],
    ["23/12/2026 18:00", { value: 46_379.75, format: custom("dd/mm/yyyy hh:mm") }],
    ["12:75", { value: "12:75" }],
    ["13:00 PM", { value: "13:00 PM" }],
    ["31/02/2026 10:00", { value: "31/02/2026 10:00" }],
    ["10:30:15:20", { value: "10:30:15:20" }],
    ["Obs: 10:30", { value: "Obs: 10:30" }],
    ["'14:30", { value: "14:30" }],
  ])("%s", (text, cell) => {
    expect(parseFreeInput(text, undefined)).toEqual(cell);
    expect(parseFreeInput(toFreeEditText(cell), cell)).toEqual(cell);
  });

  it("mantém o formato da célula quando ele serve", () => {
    const at = (code: string, text: string) => parseFreeInput(text, { value: 0.5, format: custom(code) });
    expect(at("h:mm AM/PM", "15:00")).toEqual({ value: 0.625, format: custom("h:mm AM/PM") });
    expect(at("mmm/yy", "23/12/2026")).toEqual({ value: 46_379, format: custom("mmm/yy") });
    expect(at("mmm/yy", "15:00")).toEqual({ value: 0.625, format: HOUR });
    expect(at("hh:mm", "7")).toEqual({ value: 7 });
    expect(at('0.0" kg"', "7")).toEqual({ value: 7, format: custom('0.0" kg"') });
    expect(at("0.0%", "7")).toEqual({ value: 0.07, format: custom("0.0%") });
  });

  it("mostra para editar o que foi digitado", () => {
    expect(toFreeEditText({ value: 46_379.75, format: custom("mmm/yy") })).toBe("23/12/2026 18:00");
    expect(toFreeEditText({ value: 46_379.75, format: HOUR })).toBe("23/12/2026 18:00");
    expect(toFreeEditText({ value: 46_379, format: custom("mmm/yy") })).toBe("23/12/2026");
    expect(toFreeEditText({ value: "08:15", format: HOUR })).toBe("08:15");
    expect(toFreeEditText({ value: 1.5, format: custom("[h]:mm") })).toBe("36:00");
    expect(toFreeEditText({ value: -1, format: HOUR })).toBe("-1");
    expect(toFreeEditText({ value: 0.125, format: custom("0.0%") })).toBe("12,5%");
    expect(toEditText(0.5, HOUR)).toBe("12:00");
    expect(parseInput("8h", HOUR)).toBe("8h");
  });
});

describe("mudar o formato", () => {
  it("não perde a hora ao pedir só a data", () => {
    const sheet = run({ cells: { A1: { value: 46_379.75, format: custom("dd/mm/yyyy hh:mm") } } }, format({ type: "date" }));
    expect(sheet.cells!.A1).toEqual({ value: 46_379.75, format: custom("dd/mm/yyyy") });
    expect(run({ cells: { A1: { value: 46_379, format: custom("mmm/yy") } } }, format({ type: "date" })).cells!.A1).toEqual({ value: "2026-12-23", format: { type: "date" } });
    expect(run({ cells: { A1: { value: "2026-12-23", format: { type: "date" } } } }, format(custom("mmm/yy"))).cells!.A1).toEqual({ value: 46_379, format: custom("mmm/yy") });
    expect(run({ cells: { A1: { value: "12:00", format: HOUR } } }, format(null)).cells!.A1).toEqual({ value: 0.5 });
  });

  it("uma coluna de tabela guarda os valores ao trocar de tipo", () => {
    const table = (column: object, ...values: (number | string)[]): Partial<SheetSpec> => ({
      blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "a", ...column } as never], rows: values.map((a) => ({ a })) }],
    });
    const cell = { ...A1, top: 2, bottom: 2 };
    const after = (sheet: Partial<SheetSpec>, wanted: NumericFormat | null) => {
      const [block] = run(sheet, format(wanted, cell)).blocks;
      if (block?.type !== "table") throw new Error("sem tabela");
      return [block.columns[0]!.type, ...block.rows.map(({ a }) => a)];
    };
    expect(after(table({ type: "number" }, 0.5, 2), HOUR)).toEqual(["custom", 0.5, 2]);
    expect(after(table({ type: "custom", code: "hh:mm" }, "12:00", 0.25), null)).toEqual(["number", 0.5, 0.25]);
    expect(after(table({ type: "date" }, "2026-12-23"), custom("mmm/yy"))).toEqual(["custom", 46_379]);
    expect(after(table({ type: "custom", code: "mmm/yy" }, 46_379), { type: "date" })).toEqual(["date", "2026-12-23"]);
    expect(() => after(table({ type: "custom", code: "dd/mm hh:mm" }, 46_379.5), { type: "date" })).toThrow("não combinam");
  });

  it("digitar uma hora em uma coluna nova dá o formato a ela", () => {
    const sheet = run(
      { blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "a", type: "text" }], rows: [{}, {}] }] },
      { type: "writeTexts", sheet: 0, at: { row: 2, col: 1 }, texts: [["08:00"], ["17:30"]] },
    );
    expect(sheet.blocks[0]).toMatchObject({ columns: [{ type: "custom", code: "hh:mm" }], rows: [{ a: 8 / 24 }, { a: 17.5 / 24 }] });
  });
});

it("a linha de total soma as durações, e não os horários", () => {
  const time = { type: "custom", code: "hh:mm" } as const;
  const columns = [{ key: "a", header: "Entrada", ...time }, { key: "b", header: "Saída", ...time }, { key: "c", header: "Total", type: "formula" as const, formula: "{b}-{a}", format: custom("[h]:mm") }];
  const sheet = run({ blocks: [{ id: "t", type: "table", at: "A1", columns, rows: [{ a: "08:00", b: "17:00" }] }] }, { type: "toggleTotals", sheet: 0, block: 0 });
  expect(sheet.blocks.slice(1)).toEqual([expect.objectContaining({ column: "c", fn: "sum" })]);
});

it("a alça continua de hora em hora e de dia em dia", () => {
  const next = (cell: FreeCell, count = 1) => {
    const { cells } = previewWorkbook({ version: 1, sheets: [{ name: "A", blocks: [], cells: { A1: cell } }] }).sheets[0]!;
    return fillCells([[toClip(cells[0])]], A1, { top: 1 + count, bottom: 1 + count, left: 1, right: 1 })[0]![0]!;
  };
  expect(next({ value: "08:00", format: HOUR }, 3).text).toBe("11:00");
  expect(next({ value: 46_379.25, format: custom("dd/mm/yyyy hh:mm") }).text).toBe("24/12/2026 06:00");
  expect(next({ value: 5, format: custom('0" kg"') }).cell.value).toBe(5);
});

it.each<[string, string | null]>([
  ["B1-A1", "[h]:mm"],
  ["SUM(A1:A9)", "[h]:mm"],
  ["MAX(A1:A9)", "hh:mm"],
  ["A1", "hh:mm"],
  ["A1*24", null],
  ["C1-C2", "[h]:mm"],
  ["D1-D2", null],
  ["NOW()", "dd/mm/yyyy hh:mm"],
  ["TIME(1,2,3)", "hh:mm"],
  ["HOUR(A1)", null],
])("o formato de =%s é %s", (formula, code) => {
  const formats = [HOUR, HOUR, custom("dd/mm/yyyy hh:mm"), custom("mmm/yy")];
  const inferred = inferFormat(formula, ({ col }) => formats[col - 1]);
  expect(inferred?.type === "custom" ? inferred.code : inferred).toBe(code);
});

describe("na tela", () => {
  it("todo formato pronto é válido e reconhecido na lista", () => {
    for (const code of FORMAT_CODES.flatMap(({ codes }) => codes)) expect(displayValue(1, custom(code))).not.toBe("");
    for (const [id, { format }] of Object.entries(QUICK_FORMATS)) expect(quickFormatOf(format ?? undefined)).toBe(id);
    expect(quickFormatOf(custom("0.0"))).toBe("custom");
  });
  it("leva a cor e o preenchimento até a célula", () => {
    expect(displayCell(-5, custom("0;[Red]-0"))).toEqual({ text: "-5", color: "#FF0000" });
    expect(displayCell(5, QUICK_FORMATS.accounting!.format!)).toEqual({ text: " R$5,00 ", fill: { at: 3, char: " " } });
    expect(displayValue(true, HOUR)).toBe("VERDADEIRO");
  });
});

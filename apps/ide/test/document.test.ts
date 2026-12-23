import { previewWorkbook, type TableBlock, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { displayValue } from "../src/grid/display.ts";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { createHistory, historyReducer } from "../src/document/history.ts";
import { parseInput, toEditText } from "../src/document/input.ts";
import { keyFromHeader } from "../src/document/keys.ts";
import { locateProblem } from "../src/problems/locate.ts";
import { SAMPLE } from "./sample.ts";

const ref = { sheet: 0, block: 0 };
const tableOf = (spec: WorkbookSpec) => spec.sheets[0]!.blocks[0] as TableBlock;
const run = (...commands: Command[]) => tableOf(commands.reduce(applyCommand, SAMPLE));

describe("comandos", () => {
  it("o documento inicial não tem problemas", () => {
    expect(previewWorkbook(SAMPLE).problems).toEqual([]);
  });

  it("não altera o documento original", () => {
    const before = structuredClone(SAMPLE);
    run({ type: "setCell", ...ref, row: 0, column: 0, value: "X" }, { type: "removeColumn", ...ref, column: 1 });
    expect(SAMPLE).toEqual(before);
  });

  it("mudar o título atualiza a chave, as linhas e as fórmulas", () => {
    const table = run({ type: "setHeader", ...ref, column: 2, header: "Preço unitário" });
    expect(table.columns[2]).toMatchObject({ header: "Preço unitário", key: "preco_unitario" });
    expect(table.columns[3]).toMatchObject({ formula: "{quantidade} * {preco_unitario}" });
    expect(table.rows[0]).toEqual({ produto: "Caneta", quantidade: 10, preco_unitario: 2.5 });
  });

  it("mudar o título mantém a chave escolhida pelo usuário", () => {
    const table = run({ type: "renameKey", ...ref, column: 2, key: "valor" }, { type: "setHeader", ...ref, column: 2, header: "Custo" });
    expect(table.columns[2]).toMatchObject({ header: "Custo", key: "valor" });
  });

  it("trocar o tipo converte os valores", () => {
    const toText = run({ type: "setColumnType", ...ref, column: 2, columnType: "text" });
    expect(toText.rows[0]?.preco).toBe("2,5");
    expect(toText.columns[2]).toEqual({ key: "preco", header: "Preço", type: "text" });
    const back = run(
      { type: "setColumnType", ...ref, column: 2, columnType: "text" },
      { type: "setColumnType", ...ref, column: 2, columnType: "number" },
    );
    expect(back.rows[0]?.preco).toBe(2.5);
    expect(run({ type: "setColumnType", ...ref, column: 2, columnType: "formula" }).rows[0]).toEqual({ produto: "Caneta", quantidade: 10 });
  });

  it("não remove a última coluna", () => {
    const remove: Command = { type: "removeColumn", ...ref, column: 0 };
    expect(run(remove, remove, remove, remove, remove).columns).toHaveLength(1);
  });
});

describe("desfazer", () => {
  const rename = (name: string, mergeKey?: string) =>
    ({ type: "edit", spec: applyCommand(SAMPLE, { type: "renameSheet", sheet: 0, name }), ...(mergeKey && { mergeKey }) }) as const;
  const nameOf = (history: ReturnType<typeof createHistory>) => history.present.sheets[0]?.name;

  it("volta e refaz", () => {
    let history = historyReducer(createHistory(SAMPLE), rename("A"));
    history = historyReducer(history, { type: "undo" });
    expect(history.present).toBe(SAMPLE);
    expect(nameOf(historyReducer(history, { type: "redo" }))).toBe("A");
  });

  it("junta a digitação contínua em um passo só", () => {
    const history = [rename("V", "k"), rename("Ve", "k"), rename("Ven", "k")].reduce(historyReducer, createHistory(SAMPLE));
    expect(historyReducer(history, { type: "undo" }).present).toBe(SAMPLE);
  });
});

describe("leitura do que foi digitado", () => {
  it.each([
    ["1.234,56", "number", 1234.56],
    ["1.234", "number", 1234],
    ["1.5", "number", 1.5],
    ["-R$ 10,5", "currency", -10.5],
    ["abc", "number", "abc"],
    ["1,2,3", "number", "1,2,3"],
    ["7", "percent", 0.07],
    ["7,5%", "percent", 0.075],
    ["1/2/26", "date", "2026-02-01"],
    ["31/02/2026", "date", "2026-02-31"],
    ["sim", "boolean", true],
    ["Não", "boolean", false],
    ["00123", "text", "00123"],
    [" ", "number", null],
  ] as const)("%s em %s", (text, type, expected) => {
    expect(parseInput(text, type === "currency" ? { type, currency: "BRL" } : { type })).toBe(expected);
  });

  it.each([[0.07, "percent"], [1234.56, "number"], ["2026-12-23", "date"], [true, "boolean"]] as const)("%s vai e volta", (value, type) => {
    expect(parseInput(toEditText(value, { type }), { type })).toBe(value);
  });
});

it.each([["Preço", [], "preco"], ["2ª via", [], "via"], ["", [], "coluna"], ["Qtd.", ["qtd", "qtd2"], "qtd3"]])("chave de %j", (header, taken, key) => {
  expect(keyFromHeader(header, taken)).toBe(key);
});

it.each([
  [1234.5, { type: "currency", currency: "BRL" }, "R$ 1.234,50"],
  [-2, { type: "currency", currency: "EUR" }, "-2,00 €"],
  [0.075, { type: "percent", decimals: 1 }, "7,5%"],
  [46_379, { type: "date" }, "23/12/2026"],
  [-1, { type: "date" }, "########"],
  [0.1 + 0.2, undefined, "0,3"],
  [1234567, undefined, "1234567"],
  [{ error: "#DIV/0!" }, undefined, "#DIV/0!"],
] as const)("mostra %j como o Excel", (value, format, text) => {
  expect(displayValue(value, format)).toBe(text);
});

it("aponta a célula de cada problema", () => {
  const spec = applyCommand(SAMPLE, { type: "setCell", ...ref, row: 1, column: 1, value: "x" });
  const { sheets, problems } = previewWorkbook(spec);
  expect(locateProblem(problems[0]!.path, spec, sheets)).toEqual({ sheet: 0, block: 0, cell: { row: 3, col: 2 } });
  expect(locateProblem("sheets[0].cells.C9.formula", spec, sheets)).toEqual({ sheet: 0, block: null, cell: { row: 9, col: 3 } });
});

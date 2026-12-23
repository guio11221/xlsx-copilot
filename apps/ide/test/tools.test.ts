import type { SheetSpec, WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { looksLikeHeader, sortOrder, splitDuplicates } from "../src/document/rows.ts";
import { changeText, guessSeparator, numberText, splitTexts } from "../src/document/text-tools.ts";
import { matches, replaceIn } from "../src/document/search.ts";

const LOOSE = { matchCase: false, wholeCell: false };
const run = (sheet: Partial<SheetSpec>, command: Command): SheetSpec => {
  const spec: WorkbookSpec = { version: 1, sheets: [{ name: "A", blocks: [], ...sheet }] };
  return applyCommand(spec, command).sheets[0]!;
};

describe("textos", () => {
  it.each([
    ["upper", "ação", "AÇÃO"],
    ["title", "MARIA DA SILVA e filhos", "Maria da Silva e Filhos"],
    ["title", "a casa d'água", "A Casa D'água"],
    ["trim", "  a\u00a0 b  \n c ", "a b\nc"],
  ] as const)("%s", (change, before, after) => expect(changeText(before, change)).toBe(after));
  it("acha o número dentro de um texto", () => {
    expect(["00123", " 1.234,50 ", "R$ 5", "23/12/2026", "0,5", "abc", "12 a"].map(numberText)).toEqual(["123", "1.234,50", "R$ 5", "23/12/2026", "0,5", null, null]);
  });
  it("divide pelo separador, respeitando as aspas", () => {
    expect(splitTexts(["a; b", 'x;"1;2";""""'], ";")).toEqual([["a", "b", ""], ["x", "1;2", '"']]);
    expect(splitTexts(["João   da Silva"], " ")).toEqual([["João", "da", "Silva"]]);
    expect([guessSeparator(["a;b", "c;d,e"]), guessSeparator(["a, b", "c"]), guessSeparator(["João Silva"])]).toEqual([";", ",", " "]);
  });
});

describe("busca", () => {
  it("trata o texto como texto, e não como padrão", () => {
    expect(matches("R$ 1.5 (a+b)", { text: "1.5 (A+", ...LOOSE })).toBe(true);
    expect(matches("125", { text: "1.5", ...LOOSE })).toBe(false);
    expect(replaceIn("a.b.c", { text: ".", ...LOOSE }, "$&")).toBe("a$&b$&c");
    expect(replaceIn("a-b", { text: "-", ...LOOSE }, "")).toBe("ab");
  });
  it("respeita maiúsculas e célula inteira", () => {
    expect(matches("Total", { text: "total", matchCase: true, wholeCell: false })).toBe(false);
    expect(matches("TOTAL", { text: "total", matchCase: false, wholeCell: true })).toBe(true);
    expect(matches("Total geral", { text: "total", matchCase: false, wholeCell: true })).toBe(false);
    expect(matches("qualquer", { text: "", ...LOOSE })).toBe(false);
  });
});

describe("linhas", () => {
  it("ordena com as vazias sempre no fim e sem trocar as iguais", () => {
    const rows = [["b", 1], [null, 2], [10, 3], ["Á", 4], ["b", 5], [true, 6], [2, 7]];
    expect(sortOrder(rows, [{ column: 0, descending: false }])).toEqual([6, 2, 3, 0, 4, 5, 1]);
    expect(sortOrder(rows, [{ column: 0, descending: true }])).toEqual([5, 0, 4, 3, 2, 6, 1]);
  });
  it("um segundo critério decide entre as iguais", () => {
    const rows = [["b", 1], ["a", 1], ["b", 3], ["a", 2]];
    expect(sortOrder(rows, [{ column: 0, descending: false }, { column: 1, descending: true }])).toEqual([3, 1, 2, 0]);
  });
  it("separa as repetidas sem confundir número com texto", () => {
    expect(splitDuplicates([["a", 1], ["A", 1], ["a", "1"], ["a", 1]])).toEqual({ unique: [0, 2], repeated: [1, 3] });
  });
  it("reconhece a linha de títulos", () => {
    expect(looksLikeHeader(["Nome", "Valor"], ["Ana", 3], false, false)).toBe(true);
    expect(looksLikeHeader(["Ana", "Rio"], ["Bia", "Sul"], false, false)).toBe(false);
    expect(looksLikeHeader(["Nome", "Cidade"], ["Ana", "Rio"], true, false)).toBe(true);
    expect(looksLikeHeader([2024, "x"], ["Ana", 3], true, false)).toBe(false);
  });
});

describe("comandos", () => {
  it("o pincel troca a aparência toda e guarda o conteúdo", () => {
    const sheet = run(
      { cells: { A1: { value: 5, style: { italic: true, font: "Arial" } }, B1: { formula: "A1*2" } } },
      { type: "paintLooks", sheet: 0, area: { top: 1, left: 1, bottom: 2, right: 2 }, looks: [[{ style: { bold: true }, format: { type: "percent" } }]] },
    );
    const look = { style: { bold: true }, format: { type: "percent" } };
    expect(sheet.cells).toEqual({ A1: { value: 5, ...look }, B1: { formula: "A1*2", ...look }, A2: look, B2: look });
  });
  it("o pincel repete um trecho e limpa com uma aparência vazia", () => {
    const sheet = run(
      { cells: { A2: { value: "x", style: { bold: true } } } },
      { type: "paintLooks", sheet: 0, area: { top: 1, left: 1, bottom: 3, right: 1 }, looks: [[{ style: { strike: true } }], [{}]] },
    );
    expect(sheet.cells).toEqual({ A1: { style: { strike: true } }, A2: { value: "x" }, A3: { style: { strike: true } } });
  });
  it("substitui em um passo, mantendo textos com cara de número", () => {
    const sheet = run(
      { cells: { A1: { value: "00123" }, B2: { formula: "SUM(A1:A9)" } } },
      { type: "replaceTexts", sheet: 0, entries: [{ at: { row: 1, col: 1 }, text: "'00923" }, { at: { row: 2, col: 2 }, text: "=SOMA(A1:A5)" }] },
    );
    expect(sheet.cells).toEqual({ A1: { value: "00923" }, B2: { formula: "SUM(A1:A5)" } });
  });
});

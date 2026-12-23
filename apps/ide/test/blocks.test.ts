import { placeBlocks, previewWorkbook, type Block, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { findTarget } from "../src/grid/target.ts";
import { dependsOn } from "../src/document/blocks.ts";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { INITIAL_DOCUMENT } from "../src/document/initial.ts";
import { locateProblem } from "../src/problems/locate.ts";
import { SAMPLE } from "./sample.ts";

const blocksOf = (spec: WorkbookSpec) => spec.sheets[0]!.blocks;
const run = (spec: WorkbookSpec, ...commands: Command[]) => commands.reduce(applyCommand, spec);
const chain = (spec: WorkbookSpec) => blocksOf(spec).map(({ id, at, below }) => `${id}@${at ?? below}`);
const problems = (spec: WorkbookSpec) => previewWorkbook(spec).problems.map(({ code }) => code);

const total = (id: string, column: string, below: string): Block => ({ id, type: "summary", table: "tabela", column, fn: "sum", label: "Total", below });
/** Tabela, dois resumos abaixo dela e uma nota abaixo de todos. */
const full: WorkbookSpec = {
  ...SAMPLE,
  sheets: [
    {
      ...SAMPLE.sheets[0]!,
      blocks: [
        ...blocksOf(SAMPLE),
        { id: "texto1", type: "text", text: "Nota", style: "note", below: "resumo2", gap: 1 },
        total("resumo1", "quantidade", "tabela"),
        total("resumo2", "total", "resumo1"),
      ],
    },
  ],
};

describe("blocos", () => {
  it("religa os de baixo ao excluir um do meio", () => {
    const spec = run(full, { type: "removeBlock", sheet: 0, block: 2 });
    expect(chain(spec)).toEqual(["tabela@A1", "texto1@resumo2", "resumo2@tabela"]);
    expect(problems(spec)).toEqual([]);
  });

  it("excluir a tabela leva os resumos, e a nota assume o lugar", () => {
    expect(chain(run(full, { type: "removeBlock", sheet: 0, block: 0 }))).toEqual(["texto1@A1"]);
  });

  it("os resumos acompanham o nome da coluna", () => {
    const renamed = run(full, { type: "setHeader", sheet: 0, block: 0, column: 1, header: "Qtd" });
    expect(blocksOf(renamed)[2]).toMatchObject({ column: "qtd" });
    const removed = run(full, { type: "removeColumn", sheet: 0, block: 0, column: 1 });
    expect(blocksOf(removed).map(({ id }) => id)).toEqual(["tabela", "texto1", "resumo2"]);
  });

  it("mudar a posição mantém a tabela que estava implícita", () => {
    const spec = structuredClone(SAMPLE);
    blocksOf(spec).push({ id: "s", type: "summary", below: "tabela", column: "total", fn: "sum" });
    const moved = blocksOf(run(spec, { type: "setPosition", sheet: 0, block: 1, position: { at: "H1" } }))[1];
    expect(moved).toEqual({ id: "s", type: "summary", table: "tabela", at: "H1", column: "total", fn: "sum" });
  });

  it("rótulo vazio remove o rótulo", () => {
    const spec = run(full, { type: "setSummary", sheet: 0, block: 2, change: { label: "" } });
    expect(blocksOf(spec)[2]).not.toHaveProperty("label");
  });

  it("sabe quem depende de quem", () => {
    expect(dependsOn(blocksOf(full), "texto1", "tabela")).toBe(true);
    expect(dependsOn(blocksOf(full), "tabela", "texto1")).toBe(false);
  });

  it("encontra cada parte na grade", () => {
    const at = (row: number, col: number) => findTarget(blocksOf(full), placeBlocks(full.sheets[0]!), { row, col });
    expect(at(1, 2)).toEqual({ kind: "header", block: 0, column: 1 });
    expect(at(4, 1)).toEqual({ kind: "summary", block: 2, part: "label" });
    expect(at(4, 2)).toEqual({ kind: "summary", block: 2, part: "value" });
    expect(at(4, 3)).toBeNull();
    expect(at(7, 1)).toEqual({ kind: "text", block: 1 });
  });

  it("localiza o problema de um bloco que não aparece na grade", () => {
    const spec = run(full, { type: "setPosition", sheet: 0, block: 1, position: { at: "ZZZZ1" } });
    const { sheets, problems: found } = previewWorkbook(spec);
    expect(locateProblem(found[0]!.path, spec, sheets)).toEqual({ sheet: 0, block: 1, cell: null });
  });
});

describe("abas", () => {
  it("cria com nome livre, move e exclui, mas nunca a última", () => {
    let spec = run(INITIAL_DOCUMENT, { type: "renameSheet", sheet: 0, name: "PLANILHA2" }, { type: "addSheet" });
    expect(spec.sheets.map(({ name }) => name)).toEqual(["PLANILHA2", "Planilha3"]);
    spec = run(spec, { type: "moveSheet", sheet: 1, to: 0 });
    expect(spec.sheets.map(({ name }) => name)).toEqual(["Planilha3", "PLANILHA2"]);
    spec = run(spec, { type: "removeSheet", sheet: 0 }, { type: "removeSheet", sheet: 0 });
    expect(spec.sheets.map(({ name }) => name)).toEqual(["PLANILHA2"]);
  });

  it("duplica com outro nome", () => {
    const spec = run(SAMPLE, { type: "duplicateSheet", sheet: 0 }, { type: "duplicateSheet", sheet: 0 });
    expect(spec.sheets.map(({ name }) => name)).toEqual(["Planilha1", "Planilha1 (3)", "Planilha1 (2)"]);
  });
});

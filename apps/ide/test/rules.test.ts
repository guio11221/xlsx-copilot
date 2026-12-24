import { previewWorkbook, type ConditionalFormat, type SheetSpec, type Validation, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { seekGoal } from "../src/document/goal-seek.ts";
import { clearRules, fromRuleFormula, readRange, toRuleFormula } from "../src/document/rules.ts";
import { withLooks } from "../src/grid/looks.ts";
import { locateProblem } from "../src/problems/locate.ts";
import { buildCondition, buildValidation, describeCondition, describeValidation, editCondition, editValidation, newCondition, newValidation, showRange } from "../src/rules/drafts.ts";
import { parseArea, SAMPLE } from "./sample.ts";

const style = { fill: "#FF0000" };
const formulaRule = (range: string, formula: string): ConditionalFormat => ({ range, type: "formula", formula, style });
const book = (rules: ConditionalFormat[], ...others: Partial<SheetSpec>[]): WorkbookSpec => ({
  version: 1,
  sheets: [{ name: "A", blocks: [], conditionalFormats: rules }, ...others.map((sheet, index): SheetSpec => ({ name: `B${index || ""}`, blocks: [], ...sheet }))],
});
const after = (rules: ConditionalFormat[], command: Command) =>
  (applyCommand(book(rules), command).sheets[0]!.conditionalFormats ?? []).map((rule) => [rule.range, rule.type === "formula" ? rule.formula : ""]);
const lines = (type: "insertLines" | "deleteLines", axis: "row" | "col", at: number, count: number) => ({ type, sheet: 0, axis, at, count }) as unknown as Command;

describe("regras quando a planilha muda", () => {
  it.each<[string, string, string, Command, [string, string][]]>([
    ["linhas acima", "B5:B9", "B5>$A$1", lines("insertLines", "row", 2, 2), [["B7:B11", "B7>$A$1"]]],
    ["linhas no meio", "B5:B9", "B5>1", lines("insertLines", "row", 7, 1), [["B5:B10", "B5>1"]]],
    ["excluir o começo", "B5:B9", "B5>1", lines("deleteLines", "row", 4, 3), [["B4:B6", "B4>1"]]],
    ["excluir o fim", "B5:B9", "B5>1", lines("deleteLines", "row", 8, 5), [["B5:B7", "B5>1"]]],
    ["excluir tudo", "B5:B9", "B5>1", lines("deleteLines", "row", 1, 20), []],
    ["excluir uma coluna antes", "C1:D9", "$C1>1", lines("deleteLines", "col", 1, 1), [["B1:C9", "$B1>1"]]],
    ["coluna inteira continua inteira", "B1:B1048576", "B1>1", lines("deleteLines", "row", 3, 2), [["B1:B1048576", "B1>1"]]],
  ])("%s", (_, range, formula, command, expected) => expect(after([formulaRule(range, formula)], command)).toEqual(expected));

  it("acompanham a aba que muda de nome, e as linhas de outra aba", () => {
    const spec = book([formulaRule("A1", "A1>B!$A$5")], {});
    const renamed = applyCommand(spec, { type: "renameSheet", sheet: 1, name: "Dados 2" });
    expect(renamed.sheets[0]!.conditionalFormats).toEqual([formulaRule("A1", "A1>'Dados 2'!$A$5")]);
    const inserted = applyCommand(spec, { ...lines("insertLines", "row", 1, 1), sheet: 1 } as Command);
    expect(inserted.sheets[0]!.conditionalFormats).toEqual([formulaRule("A1", "A1>B!$A$6")]);
  });

  it("valem para as linhas novas de uma tabela", () => {
    const sheet = { ...SAMPLE.sheets[0]!, conditionalFormats: [formulaRule("B2:B3", "B2>11")] };
    const next = applyCommand({ ...SAMPLE, sheets: [sheet] }, { type: "insertTableRows", sheet: 0, block: 0, row: 2, count: 1 });
    expect(next.sheets[0]!.conditionalFormats).toEqual([formulaRule("B2:B4", "B2>11")]);
  });

  it("perdem só a parte limpa, com a fórmula certa em cada pedaço", () => {
    const left = clearRules([formulaRule("A1:C5", "A1>$E1")], parseArea("B2:B3"));
    expect(left).toEqual([formulaRule("A1:C1", "A1>$E1"), formulaRule("A2:A3", "A2>$E2"), formulaRule("C2:C3", "C2>$E2"), formulaRule("A4:C5", "A4>$E4")]);
  });

  it("uma validação toma o lugar da outra só onde é aplicada", () => {
    const list = (range: string, value: string): Validation => ({ range, type: "list", values: [value] });
    const spec: WorkbookSpec = { version: 1, sheets: [{ name: "A", blocks: [], validations: [list("A1:A9", "x")] }] };
    const next = applyCommand(spec, { type: "setValidation", sheet: 0, area: parseArea("A4:A5"), rule: list("A4:A5", "y") });
    expect(next.sheets[0]!.validations).toEqual([list("A1:A3", "x"), list("A6:A9", "x"), list("A4:A5", "y")]);
    expect(previewWorkbook(next).problems).toEqual([]);
  });

  it("um problema leva à primeira célula da regra", () => {
    const spec = book([formulaRule("C4:C9", "1+")]);
    const { problems, sheets } = previewWorkbook(spec);
    expect(locateProblem(problems[0]!.path, spec, sheets)).toMatchObject({ sheet: 0, cell: { row: 4, col: 3 } });
  });
});

describe("textos das regras", () => {
  it.each([
    ["10", "10"], ["1,5", "1.5"], ["-3", "-3"], ["10%", "0.1"], ["Sul", '"Sul"'], ['a"b', '"a""b"'], ["31/12/2026", "DATE(2026,12,31)"], ["14:30", "TIME(14,30,0)"],
    ["verdadeiro", "TRUE"], ["=SOMA(A1;2)", "SUM(A1,2)"], ["00123", '"00123"'],
  ])("%s", (typed, formula) => {
    expect(toRuleFormula(typed)).toBe(formula);
    expect(toRuleFormula(fromRuleFormula(formula))).toBe(formula);
  });
  it("mostra um número de data como data", () => {
    expect([fromRuleFormula("46379", "date"), fromRuleFormula("0.5", "time"), fromRuleFormula("46379")]).toEqual(["23/12/2026", "12:00", "46379"]);
  });
  it("lê intervalos", () => {
    expect(readRange("b:$b")).toEqual({ top: 1, left: 2, bottom: 1048576, right: 2 });
    expect(readRange("C3:A1")).toEqual(parseArea("A1:C3"));
    expect(["", "A", "A1:B2:C3", "1:A", "soma"].map(readRange)).toEqual([null, null, null, null, null]);
    expect(showRange("B1:B1048576")).toBe("B:B");
  });
});

describe("janelas das regras", () => {
  const names = ["A", "Minha Lista"];
  const RULES: ConditionalFormat[] = [
    { range: "A1:A9", type: "compare", operator: "between", value: "1", other: "$B$1", style, stop: true },
    { range: "A1", type: "text", operator: "endsWith", text: "x", style },
    { range: "A1", type: "top", count: 5, percent: true, bottom: true, style },
    { range: "A1", type: "average", below: true, style },
    { range: "A1", type: "duplicate", unique: true, style },
    { range: "A1", type: "blank", filled: true, style },
    { range: "A1", type: "error", style },
    { range: "A1", type: "formula", formula: "A1>'Minha Lista'!$A$1", style },
    { range: "A1", type: "scale", colors: ["#FFFFFF", "#63BE7B"] },
    { range: "A1", type: "bar", color: "#638EC6" },
  ];
  it("editar sem mudar nada devolve a mesma regra", () => {
    for (const rule of RULES) expect(buildCondition(editCondition(rule), "A", names)).toEqual({ rule });
    expect(RULES.map(describeCondition).slice(0, 3)).toEqual(["Valor entre 1 e =$B$1", 'Texto termina com "x"', "5% menores valores"]);
  });
  it("vale também para as validações", () => {
    const rules: Validation[] = [
      { range: "A1:A9", type: "list", values: ["Sim", "Não"], prompt: { title: "a", text: "b" }, error: { text: "c" } },
      { range: "B1:B1048576", type: "list", source: "'Minha Lista'!$A$1:$A$5", level: "warning", required: true },
      { range: "A1", type: "date", operator: "greater", value: "DATE(2026,1,1)" },
      { range: "A1", type: "formula", formula: "COUNTIF(A$1:A$9,A1)=1" },
    ];
    for (const rule of rules) expect(buildValidation(editValidation(rule), "A", names)).toEqual({ rule });
    expect(describeValidation(rules[2]!)).toBe("Esta célula aceita uma data maior que 01/01/2026.");
  });
  it("arruma a origem de uma lista digitada", () => {
    expect(buildValidation({ ...newValidation("a1"), options: "='minha lista'!a2:a9" }, "A", names).rule).toMatchObject({ range: "A1", source: "'Minha Lista'!A2:A9" });
  });
  it.each([
    [{ ...newCondition("compare", "A1") }, "Preencha"],
    [{ ...newCondition("compare", "xx"), value: "1" }, "intervalo"],
    [{ ...newCondition("top", "A1"), count: "0" }, "quantidade"],
    [{ ...newCondition("formula", "A1"), formula: "=SOMA(" }, ""],
    [{ ...newCondition("error", "A1"), style: {} }, "aparência"],
  ])("explica o que falta", (draft, text) => {
    const { error } = buildCondition(draft, "A", names);
    expect(error).toBeTruthy();
    if (text !== "aparência") expect(error).toContain(text);
  });
  it("recusa uma lista de várias colunas ou sem opções", () => {
    expect(buildValidation({ ...newValidation("A1"), options: "=B1:C9" }, "A", names).error).toBeTruthy();
    expect(buildValidation(newValidation("A1"), "A", names).error).toBeTruthy();
  });
});

describe("aparência na grade", () => {
  it("soma a regra ao estilo e cria a célula vazia que ganha fundo", () => {
    const cells = { A1: { value: 5, style: { bold: true } }, A2: { value: -5 } };
    const spec = book([{ range: "A1:A3", type: "compare", operator: "greaterOrEqual", value: "0", style }, { range: "A1:A2", type: "bar", color: "#638EC6" }]);
    const preview = previewWorkbook({ ...spec, sheets: [{ ...spec.sheets[0]!, cells }] }).sheets[0]!;
    expect(withLooks(preview).cells.map(({ row, style: look, bar }) => [row, look, bar])).toEqual([
      [1, { bold: true, fill: "#FF0000" }, { color: "#638EC6", size: 1 }], [2, undefined, undefined], [3, { fill: "#FF0000" }, undefined],
    ]);
  });
});

describe("atingir meta", () => {
  it.each<[string, (x: number) => number | null, number, number, number]>([
    ["proporcional", (x) => x * 1.25 - 100, 0, 900, 800],
    ["parábola", (x) => x * x, 1, 144, 12],
    ["prestação", (x) => x / (1 + x), 0.1, 0.75, 3],
    ["raiz, que dá erro abaixo de zero", (x) => (x < 0 ? null : Math.sqrt(x)), 0, 9, 81],
    ["longe do começo", (x) => x ** 3, 0, 1e9, 1000],
  ])("%s", (_, calculate, start, goal, input) => {
    const found = seekGoal(calculate, start, goal)!;
    expect(found.isExact).toBe(true);
    expect(found.input).toBeCloseTo(input, 4);
  });
  it("diz o mais perto que chegou quando a meta não existe", () => {
    const found = seekGoal((x) => x * x + 1, 3, 0)!;
    expect(found.isExact).toBe(false);
    expect(found.output).toBeLessThan(1.5);
    expect(seekGoal(() => null, 1, 5)).toBeNull();
  });
  it("não passa do limite de tentativas em uma conta com degraus", () => {
    let tries = 0;
    const found = seekGoal((x) => (tries++, Math.floor(x)), 0, 7.5)!;
    expect(found.isExact).toBe(false);
    expect(tries).toBeLessThan(130);
  });
});

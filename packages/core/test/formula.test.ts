import { describe, expect, it } from "vitest";
import { evaluate } from "../src/formula/evaluate.ts";
import { parseFormula } from "../src/formula/parse.ts";
import { printFormula } from "../src/formula/print.ts";
import type { CellValue } from "../src/formula/values.ts";

const ROW: Record<string, CellValue> = { n: 10, zero: 0, texto: "abc", vazio: null, sim: true, erro: { error: "#NUM!" } };
const calc = (source: string) => evaluate(parseFormula(source), (key) => ROW[key]!);
const DIV: CellValue = { error: "#DIV/0!" };
const VALUE: CellValue = { error: "#VALUE!" };

describe("cálculo igual ao do Excel", () => {
  it.each<[string, CellValue]>([
    ["1 + 2 * 3", 7],
    ["(1 + 2) * 3", 9],
    ["10 - 3 - 2", 5],
    ["={n} * 2", 20],
    // Sinal antes da potência, e potência da esquerda para a direita.
    ["-2 ^ 2", 4],
    ["2 ^ 3 ^ 2", 64],
    ["{n} / {zero}", DIV],
    ["0 ^ 0", { error: "#NUM!" }],
    ["{texto} + 1", VALUE],
    ["{vazio} + 1", 1],
    ["{vazio}", 0],
    ["{sim} + 1", 2],
    ['"a" & 1 & TRUE', "a1TRUE"],
    ['"diz ""oi"""', 'diz "oi"'],
    ["0.1 + 0.2 = 0.3", true],
    ['"SIM" = "sim"', true],
    ['1 < "a"', true],
    ['{vazio} = ""', true],
    ["{vazio} = 0", true],
    ["{erro} + 1", { error: "#NUM!" }],
    ["IF({zero} = 0, 0, {n} / {zero})", 0],
    ["IF({n} > 5, \"alto\")", "alto"],
    ["IF({n} > 50, 1)", false],
    ["if({texto}, 1, 2)", VALUE],
    // Texto vindo de célula é ignorado, mas escrito na fórmula dá erro.
    ["SUM({n}, {texto}, {sim}, 5)", 15],
    ["SUM(TRUE, 1)", 2],
    ['SUM("abc")', VALUE],
    ["COUNT({n}, {texto}, {erro}, 1)", 2],
    ["AVERAGE({texto})", DIV],
    ["MAX({texto})", 0],
    ["MIN({n}, 3, {vazio})", 3],
    ["ROUND(1.005, 2)", 1.01],
    ["ROUND(-2.5, 0)", -3],
    ["ROUND(1234.5, -2)", 1200],
    ["ROUND(0.0000001, 2)", 0],
  ])("%s", (source, expected) => {
    expect(calc(source)).toEqual(expected);
  });
});

describe("mensagens de erro", () => {
  it.each([
    ["", /vazia/],
    ["1 +", /incompleta/],
    ["(1", /Faltou "\)"/],
    ["1 2", /operador/],
    ["SOMA(1)", /SUM em vez de SOMA/],
    ["WEBSERVICE(\"http://x\")", /não é permitida/],
    ["IF(1; 2)", /vírgula/],
    ["ROUND(1)", /2 argumento/],
    ["preco * 2", /\{preco\}/],
    ["'Outra aba'!A1", /colunas da própria tabela/],
    ['"aberto', /aspas/],
    ["{aberta", /chave/],
    ["(".repeat(100), /aninhamento/],
    ["-".repeat(100) + "1", /aninhamento/],
    ["1".repeat(9000), /8192/],
  ])("%s", (source, message) => {
    expect(() => parseFormula(source)).toThrow(message);
  });
});

it("escreve na sintaxe do arquivo, mantendo os parênteses", () => {
  const formula = parseFormula('=if(({a} + 1.5) * -{b} >= 2, "x ""y""", true)');
  expect(printFormula(formula, (key) => `${key.toUpperCase()}2`)).toBe('IF((A2+1.5)*-B2>=2,"x ""y""",TRUE)');
});

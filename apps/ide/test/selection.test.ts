import { EXCEL, parseAddress, previewWorkbook, type Area } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { inferFormat } from "../src/editing/infer-format.ts";
import { acceptsReference, checkFormula, cycleReference, describeArea, findReferences, formatArea, functionAt, suggestFunctions } from "../src/editing/references.ts";
import { Axis } from "../src/grid/axis.ts";
import { indexCells } from "../src/grid/cells.ts";
import { currentRegion, jump, selectLines, selectRange, step, stepInside, stepInsideVisible, toShown } from "../src/grid/selection.ts";
import { SAMPLE } from "./sample.ts";

const at = (address: string) => parseAddress(address)!;

describe("eixo da grade", () => {
  const axis = new Axis(1000, 20, new Map([[2, 50], [5, 10]]));
  it("soma os tamanhos fora do padrão", () => {
    expect([axis.startOf(1), axis.startOf(2), axis.startOf(3), axis.endOf(5)]).toEqual([0, 20, 70, 120]);
  });
  it("acha a linha de cada ponto, inclusive nas bordas", () => {
    for (let index = 1; index <= 8; index++) {
      expect(axis.at(axis.startOf(index))).toBe(index);
      expect(axis.at(axis.endOf(index) - 1)).toBe(index);
    }
  });
});

it("o tamanho zero de uma linha oculta não atrapalha os pontos", () => {
  const axis = new Axis(1000, 20, new Map([[2, 0], [3, 0]]));
  expect([axis.at(19), axis.at(20), axis.startOf(4)]).toEqual([1, 4, 20]);
  expect(axis.shown(1, 5)).toEqual([1, 4, 5]);
});

describe("andar com linhas e colunas ocultas", () => {
  const [sheet] = previewWorkbook({ ...SAMPLE, sheets: [{ ...SAMPLE.sheets[0]!, hidden: { rows: ["1:2", "5"], columns: ["B:C"] } }] }).sheets;
  const cells = indexCells(sheet!);
  it("as setas passam por cima, e voltam quando não há nada adiante", () => {
    expect(step(at("A4"), 1, 0, cells)).toEqual(at("A6"));
    expect(step(at("A3"), -1, 0, cells)).toEqual(at("A3"));
    expect(step(at("A4"), 0, 1, cells)).toEqual(at("D4"));
    expect(jump(at("D3"), 0, -1, cells)).toEqual(at("A3"));
    expect(jump(at("A9"), -1, 0, cells)).toEqual(at("A3"));
    expect(toShown(at("B1"), 1, 1, cells)).toEqual(at("D3"));
  });
  it("Enter dentro da seleção também, mesmo com ela toda oculta", () => {
    const { area } = selectRange(at("A3"), at("D6"));
    expect(stepInsideVisible(area, at("A4"), 1, 0, cells)).toEqual(at("A6"));
    expect(stepInsideVisible(area, at("A6"), 1, 0, cells)).toEqual(at("D3"));
    stepInsideVisible(selectRange(at("B1"), at("C2")).area, at("B1"), 1, 0, cells);
  });
});

describe("seleção", () => {
  const cells = indexCells(previewWorkbook(SAMPLE).sheets[0]!);

  it("Ctrl+seta para no fim dos dados e depois no fim da planilha", () => {
    expect(jump(at("A1"), 1, 0, cells)).toEqual(at("A3"));
    expect(jump(at("A3"), 1, 0, cells).row).toBe(EXCEL.maxRows);
    expect(jump(at("H1"), 0, -1, cells)).toEqual(at("D1"));
  });
  it("a região atual é o retângulo de dados em volta", () => {
    expect(formatArea(currentRegion(at("B2"), cells.isFilled))).toBe("A1:D3");
  });
  it("Enter e Tab dão a volta dentro da seleção", () => {
    const { area } = selectRange(at("A1"), at("B2"));
    expect(stepInside(area, at("A2"), 1, 0)).toEqual(at("B1"));
    expect(stepInside(area, at("B1"), 0, 1)).toEqual(at("A2"));
    expect(stepInside(area, at("A1"), -1, 0)).toEqual(at("B2"));
  });
  it("descreve células, intervalos e linhas inteiras", () => {
    expect(describeArea(selectRange(at("C3"), at("A1")).area)).toBe("A1:C3");
    expect(describeArea(selectLines("col", 2, 3).area)).toBe("B:C");
  });
});

describe("ajuda da fórmula", () => {
  const end = (text: string) => [text, text.length] as const;
  it("sabe onde um clique pode inserir um endereço", () => {
    expect(["=", "=SOMA(", "=A1+", "=SE(A1;"].map((text) => acceptsReference(...end(text)))).toEqual([true, true, true, true]);
    expect(["texto", "=A1", '="a', "=SOMA(A1)"].map((text) => acceptsReference(...end(text)))).toEqual([false, false, false, false]);
  });
  it("F4 alterna os cifrões", () => {
    const forms = ["=A1"];
    for (let press = 0; press < 4; press++) forms.push(cycleReference(...end(forms.at(-1)!)).text);
    expect(forms).toEqual(["=A1", "=$A$1", "=A$1", "=$A1", "=A1"]);
  });
  it("sugere funções e mostra o argumento atual", () => {
    expect(suggestFunctions(...end("=1+SOM"))?.names).toContain("SUM");
    expect(suggestFunctions(...end("SOM"))).toBeNull();
    expect(functionAt(...end("=SE(A1>1;"))).toEqual({ name: "IF", argument: 1 });
  });
  it("marca as referências da fórmula, e só dela", () => {
    const found = findReferences("=A1+B2:C3");
    expect(found.map(({ area }: { area: Area }) => formatArea(area))).toEqual(["A1", "B2:C3"]);
    expect(findReferences("texto A1")).toEqual([]);
  });
  it("completa o parêntese que falta e explica o que não dá para entender", () => {
    expect(checkFormula("=SOMA(A1", [])).toEqual({ text: "=SOMA(A1)", error: null });
    expect(checkFormula("=1+*2", []).error).toBeTruthy();
    expect(checkFormula("texto (", []).error).toBeNull();
  });
  it("escolhe o formato pelo que é somado", () => {
    const money = { type: "currency", currency: "BRL" } as const;
    expect(inferFormat("SUM(A1:A3)", () => money)).toMatchObject(money);
    expect(inferFormat("COUNT(A1:A3)", () => money)).toBeFalsy();
  });
});

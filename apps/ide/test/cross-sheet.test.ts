import type { FreeCell, WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { EditError } from "../src/document/edit-error.ts";
import { checkFormula, cycleReference, findReferences, suggestFunctions } from "../src/editing/references.ts";

const SPEC: WorkbookSpec = {
  version: 1,
  sheets: [
    { name: "Contas", blocks: [], cells: { A1: { formula: "Taxas!B2*2" }, A2: { formula: "SUM(Taxas!B1:B3)+B2" }, B2: { value: 1 } } },
    { name: "Taxas", blocks: [], cells: { B2: { value: 3 }, B3: { formula: "B2+C9" }, C1: { formula: "Contas!B2" } } },
  ],
};
const run = (command: Command, spec = SPEC) => applyCommand(spec, command);
const formulas = (spec: WorkbookSpec, sheet: number) =>
  Object.fromEntries(Object.entries(spec.sheets[sheet]!.cells ?? {}).flatMap(([address, { formula }]) => (formula === undefined ? [] : [[address, formula]])));

describe("fórmulas acompanham as outras abas", () => {
  it("ao inserir e excluir linhas", () => {
    expect(formulas(run({ type: "insertLines", sheet: 1, axis: "row", at: 2, count: 1 }), 0)).toEqual({ A1: "Taxas!B3*2", A2: "SUM(Taxas!B1:B4)+B2" });
    expect(formulas(run({ type: "deleteLines", sheet: 1, axis: "row", at: 2, count: 1 }), 0)).toEqual({ A1: "#REF!*2", A2: "SUM(Taxas!B1:B2)+B2" });
  });

  it("mesmo que a linha inserida não mude nada na aba", () => {
    const spec = run({ type: "writeTexts", sheet: 0, at: { row: 5, col: 1 }, texts: [["=Taxas!A50"]] });
    expect(formulas(run({ type: "insertLines", sheet: 1, axis: "row", at: 40, count: 1 }, spec), 0).A5).toBe("Taxas!A51");
  });

  it("ao recortar na mesma aba", () => {
    const area = { top: 2, left: 2, bottom: 2, right: 2 };
    const moved = run({ type: "writeClip", sheet: 1, at: { row: 9, col: 4 }, cells: [[{ cell: { value: 3 }, text: "3" }]], movedFrom: { sheet: 1, area } });
    expect(formulas(moved, 0).A1).toBe("Taxas!D9*2");
    expect(formulas(moved, 1).B3).toBe("D9+C9");
  });

  it("ao recortar para outra aba", () => {
    const cells: { cell: FreeCell; text: string }[][] = [[{ cell: { value: 3 }, text: "3" }], [{ cell: { formula: "B2+C9" }, text: "" }]];
    const moved = run({ type: "writeClip", sheet: 0, at: { row: 5, col: 5 }, cells, movedFrom: { sheet: 1, area: { top: 2, left: 2, bottom: 3, right: 2 } } });
    // B2 veio junto e agora está em E5; C9 ficou para trás.
    expect(formulas(moved, 0)).toEqual({ A1: "E5*2", A2: "SUM(Taxas!B1:B3)+B2", E6: "E5+Taxas!C9" });
    expect(Object.keys(moved.sheets[1]!.cells!)).toEqual(["C1"]);
  });

  it("ao renomear e excluir a aba", () => {
    expect(formulas(run({ type: "renameSheet", sheet: 1, name: "Taxas de maio" }), 0).A1).toBe("'Taxas de maio'!B2*2");
    expect(formulas(run({ type: "removeSheet", sheet: 1 }), 0).A2).toBe("SUM(#REF!)+B2");
  });

  it("quando uma tabela citada cresce", () => {
    let spec = run({ type: "addSheet" });
    spec = run({ type: "writeTexts", sheet: 2, at: { row: 1, col: 1 }, texts: [["Valor"], ["1"], ["2"]] }, spec);
    spec = run({ type: "createTable", sheet: 2, area: { top: 1, left: 1, bottom: 3, right: 1 } }, spec);
    spec = run({ type: "writeTexts", sheet: 0, at: { row: 9, col: 1 }, texts: [["=SOMA(Planilha3!A2:A3)"]] }, spec);
    spec = run({ type: "writeTexts", sheet: 2, at: { row: 4, col: 1 }, texts: [["5"]] }, spec);
    expect(formulas(spec, 0).A9).toBe("SUM(Planilha3!A2:A4)");
  });

  it("não aceita dois nomes iguais nem um nome inválido", () => {
    expect(() => run({ type: "renameSheet", sheet: 1, name: "contas" })).toThrow(EditError);
    expect(() => run({ type: "renameSheet", sheet: 1, name: "a/b" })).toThrow(EditError);
    expect(run({ type: "renameSheet", sheet: 1, name: "TAXAS" }).sheets[1]!.name).toBe("TAXAS");
  });
});

describe("digitação", () => {
  it("confere e corrige o nome da aba", () => {
    expect(checkFormula("=soma(taxas!B1;'minha aba'!A1", ["Taxas", "Minha aba"])).toEqual({ text: "=soma(Taxas!B1;'Minha aba'!A1)", error: null });
    expect(checkFormula("=Nada!A1", ["Taxas"]).error).toBe('Não existe uma aba chamada "Nada".');
  });

  it("entende o cursor em uma referência a outra aba", () => {
    expect(cycleReference("='a b'!B1+1", 9)).toEqual({ text: "='a b'!$B$1+1", caret: 11 });
    expect(findReferences("=A1+Taxas!A1+taxas!A1").map(({ sheet }) => sheet)).toEqual([null, "taxas"]);
    expect(suggestFunctions("='So", 4)).toBeNull();
    expect(suggestFunctions("=Taxas!So", 9)).toBeNull();
  });
});

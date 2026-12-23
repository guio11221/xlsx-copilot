import { describe, expect, it } from "vitest";
import { parseSpec } from "../src/index.ts";

const withBlock = (block: object) => ({ version: 1, sheets: [{ name: "A", blocks: [block] }] });

describe("parseSpec", () => {
  it("preenche os valores padrão", () => {
    const result = parseSpec(withBlock({ id: "t", type: "text", at: "A1", text: "Oi" }));
    expect(result).toMatchObject({ ok: true, spec: { sheets: [{ blocks: [{ style: "title" }] }] } });
  });

  it("aponta o campo desconhecido, e não o objeto que o contém", () => {
    const result = parseSpec(withBlock({ id: "t", type: "text", at: "A1", text: "Oi", cor: "azul" }));
    expect(result).toMatchObject({
      ok: false,
      problems: [{ code: "SHAPE_UNKNOWN_FIELD", path: "sheets[0].blocks[0].cor" }],
    });
  });

  it("reúne todos os erros, em português", () => {
    const result = parseSpec({ version: 1, sheets: [{ name: 1, blocks: [] }, { blocks: [] }] });
    if (result.ok) throw new Error("deveria falhar");
    expect(result.problems.map((p) => p.path)).toEqual(["sheets[0].name", "sheets[1].name"]);
    expect(result.problems[0]?.message).toMatch(/inválid/i);
  });

  it.each([null, undefined, "texto", [], { version: 2, sheets: [] }])("recusa %j sem lançar exceção", (input) => {
    expect(parseSpec(input).ok).toBe(false);
  });

  it("recusa chave de coluna que não caberia em uma fórmula", () => {
    const column = { key: "preço", header: "Preço", type: "number" };
    expect(parseSpec(withBlock({ id: "t", type: "table", at: "A1", columns: [column] })).ok).toBe(false);
  });
});

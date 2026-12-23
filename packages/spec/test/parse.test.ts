import { describe, expect, it } from "vitest";
import { parseSpec, workbookJsonSchema } from "../src/index.ts";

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

  it("explica o que esperava e o que recebeu", () => {
    const result = parseSpec({ version: 2, sheets: [{ name: "A", frozen: { rows: 1.5 }, cells: { A1: { value: null, style: { color: "azul", align: "meio" } } } }] });
    if (result.ok) throw new Error("deveria falhar");
    expect(result.problems.map(({ path, message }) => [path, message])).toEqual([
      ["version", "Valor inválido: esperava 1, recebeu o número 2."],
      ["sheets[0].cells.A1.value", "Valor inválido: esperava um texto, um número, verdadeiro ou falso, recebeu nulo."],
      ["sheets[0].cells.A1.style.color", "Use uma cor como #1F4E78."],
      ["sheets[0].cells.A1.style.align", 'Valor inválido: esperava uma destas opções: "left", "center", "right", recebeu o texto "meio".'],
      ["sheets[0].frozen.rows", "Valor inválido: esperava um número inteiro, recebeu o número 1.5."],
    ]);
  });

  it("em uma lista de tipos, só aponta erros do tipo escolhido", () => {
    const paths = (block: object) => {
      const result = parseSpec(withBlock(block));
      return result.ok ? [] : result.problems.map(({ path }) => path);
    };
    expect(paths({ type: "nada" })).toEqual(["sheets[0].blocks[0].type"]);
    expect(paths({})).toEqual(["sheets[0].blocks[0].type"]);
    expect(paths({ type: "text", id: "a" })).toEqual(["sheets[0].blocks[0].text"]);
  });

  it("não deixa um nome especial alterar o protótipo do resultado", () => {
    for (const text of ['{"version":1,"__proto__":{"x":1},"sheets":[{"name":"A"}]}', '{"version":1,"sheets":[{"name":"A","cells":{"__proto__":{"value":1}}}]}']) {
      expect(parseSpec(JSON.parse(text))).toMatchObject({ ok: false, problems: [{ code: "SHAPE_UNKNOWN_FIELD" }] });
    }
  });

  it("não altera o que recebe nem divide os valores padrão entre documentos", () => {
    const input = Object.freeze({ version: 1, sheets: Object.freeze([Object.freeze({ name: "A" })]) });
    const [first, second] = [parseSpec(input), parseSpec(input)];
    if (!first.ok || !second.ok) throw new Error("deveria aceitar");
    expect(first.spec.sheets[0]!.blocks).toEqual([]);
    expect(first.spec.sheets[0]!.blocks).not.toBe(second.spec.sheets[0]!.blocks);
  });

  it("publica as mesmas regras em JSON Schema", () => {
    expect(workbookJsonSchema()).toMatchObject({
      type: "object",
      required: ["version", "sheets"],
      additionalProperties: false,
      properties: { version: { const: 1 }, sheets: { type: "array", minItems: 1, items: { required: ["name"], properties: { blocks: { default: [], maxItems: 1000 }, frozen: { properties: { rows: { type: "integer", minimum: 0, maximum: 1000 } } } } } } },
    });
  });

  it("recusa chave de coluna que não caberia em uma fórmula", () => {
    const column = { key: "preço", header: "Preço", type: "number" };
    expect(parseSpec(withBlock({ id: "t", type: "table", at: "A1", columns: [column] })).ok).toBe(false);
  });
});

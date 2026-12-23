import { describe, expect, it } from "vitest";
import { searchTools, type Tool } from "../src/shell/tools.ts";

const tool = (label: string, words = "", disabled = false): Tool => ({ label, words, disabled, run: () => undefined });
const PLACES: [string, Record<string, Tool>][] = [
  ["Página Inicial", { bold: tool("Negrito"), merge: tool("Mesclar e centralizar", "juntar unir"), clear: tool("Limpar conteúdo", "apagar") }],
  ["Dados", { filter: tool("Filtrar a lista", "autofiltro"), clearFilter: tool("Limpar o filtro", "", true) }],
];
const found = (text: string) => searchTools(PLACES, text).map(({ id }) => id);

describe("pesquisa de ferramentas", () => {
  it("não liga para acentos, maiúsculas nem para a ordem das palavras", () => {
    expect(found("CONTEUDO limp")).toEqual(["clear"]);
    expect(found("pagina negrito")).toEqual(["bold"]);
  });
  it("acha também por outras palavras", () => expect(found("juntar")).toEqual(["merge"]));
  it("põe antes o que começa pelo texto, e o que dá para usar agora", () => {
    expect(found("filtr")).toEqual(["filter", "clearFilter"]);
    expect(found("limpar")).toEqual(["clear", "clearFilter"]);
  });
  it("sem texto, não mostra nada", () => {
    expect(found("  ")).toEqual([]);
    expect(found("xyz")).toEqual([]);
  });
});

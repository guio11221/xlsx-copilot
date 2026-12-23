import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { compileWorkbook } from "@xlsx-copilot/core";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { RecentFiles } from "../electron/recent.ts";
import { createTemplates } from "../src/start/templates.ts";
import { formatWhen } from "../src/start/when.ts";

describe("modelos", () => {
  const templates = createTemplates(new Date(2026, 11, 23));

  it.each(templates.map(({ name, spec }) => [name, spec] as const))("%s não tem problemas nem fórmulas com erro", (_name, spec) => {
    const compiled = compileWorkbook(spec);
    if (!compiled.ok) throw new Error(JSON.stringify(compiled.problems));
    const broken = compiled.workbook.sheets.flatMap(({ cells }) => cells.filter(({ value }) => typeof value === "object" && value !== null));
    expect(broken).toEqual([]);
  });

  it("calcula os exemplos", () => {
    const valueOf = (name: string, sheet: number, row: number, col: number) => {
      const compiled = compileWorkbook(templates.find((template) => template.name === name)!.spec);
      if (!compiled.ok) throw new Error();
      return compiled.workbook.sheets[sheet]!.cells.find((cell) => cell.row === row && cell.col === col)?.value;
    };
    expect(valueOf("Orçamento mensal", 0, 5, 2)).toBeCloseTo(6200 - 5243.33);
    expect(valueOf("Fluxo de caixa", 0, 18, 5)).toBe(66450);
    expect(valueOf("Controle de vendas", 1, 4, 2)).toBe(50);
    expect(valueOf("Proposta comercial", 0, 15, 5)).toBeCloseTo(10270 * 0.95);
    expect(valueOf("Controle de estoque", 0, 3, 3)).toBe(2);
    expect(valueOf("Contas a pagar", 0, 3, 2)).toBeCloseTo(2882.67);
    expect(valueOf("Cronograma", 0, 3, 2)).toBeCloseTo(11.4 / 27);
  });
});

describe("arquivos recentes", () => {
  let folder: string;
  let store: string;
  beforeEach(async () => {
    folder = await mkdtemp(join(tmpdir(), "xlsx-copilot-"));
    store = join(folder, "recentes.json");
  });
  // O antivírus do Windows pode segurar um arquivo recém-gravado por um instante.
  afterEach(() => rm(folder, { recursive: true, maxRetries: 5 }));
  const names = async (recent: RecentFiles) => (await recent.list()).map(({ name }) => name);

  it("guarda entre uma execução e outra, sem repetir o mesmo arquivo", async () => {
    const recent = new RecentFiles(store);
    await recent.add("C:\\docs\\a.json", 1);
    await recent.add("C:\\docs\\b.xlsx", 2);
    await recent.add("c:\\DOCS\\A.json", 3);
    const reopened = new RecentFiles(store);
    expect(await reopened.list()).toMatchObject([{ name: "A", kind: "project", folder: "c:\\DOCS" }, { name: "b", kind: "xlsx" }]);
  });

  it("mantém os fixados no topo e fora do limite", async () => {
    const recent = new RecentFiles(store);
    await recent.add("C:\\fixo.json", 0);
    await recent.pin((await recent.list())[0]!.id, true);
    for (let index = 1; index <= 35; index++) await recent.add(`C:\\${index}.json`, index);
    const listed = await names(recent);
    expect(listed).toHaveLength(31);
    expect(listed.slice(0, 2)).toEqual(["fixo", "35"]);
  });

  it("remove sem apagar o arquivo e só conhece o que está na lista", async () => {
    const file = join(folder, "x.json");
    await writeFile(file, "{}");
    const recent = new RecentFiles(store);
    await recent.add(file);
    const { id } = (await recent.list())[0]!;
    expect(await recent.pathOf(id)).toBe(file);
    await recent.remove(id);
    expect(await recent.pathOf(id)).toBeNull();
    expect(await readFile(file, "utf8")).toBe("{}");
  });

  it.each(["{", "{}", '[1,null,{"id":2}]'])("começa de novo com a lista estragada: %s", async (content) => {
    await writeFile(store, content);
    expect(await new RecentFiles(store).list()).toEqual([]);
  });
});

it("diz quando de um jeito curto", () => {
  const now = new Date(2026, 11, 23, 0, 30).getTime();
  expect(formatWhen(new Date(2026, 11, 23, 0, 5).getTime(), now)).toBe("Hoje, 00:05");
  expect(formatWhen(new Date(2026, 11, 22, 23, 50).getTime(), now)).toBe("Ontem, 23:50");
  expect(formatWhen(new Date(2026, 2, 4).getTime(), now)).toBe("4 de março");
  expect(formatWhen(new Date(2025, 2, 4).getTime(), now)).toBe("4 de março de 2025");
});

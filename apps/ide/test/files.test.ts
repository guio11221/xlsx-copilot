import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { isSpreadsheet, projectName, readProject, readSpreadsheetFile, writeBeside, writeProject, writeSafely } from "../electron/files.ts";
import { INITIAL_DOCUMENT } from "../src/document/initial.ts";

let folder: string;
beforeEach(async () => {
  folder = await mkdtemp(join(tmpdir(), "xlsx-copilot-"));
});
// O antivírus do Windows pode segurar um arquivo recém-gravado por um instante.
afterEach(() => rm(folder, { recursive: true, maxRetries: 5 }));

it("salva e abre sem perder nada nem deixar sobras", async () => {
  const path = join(folder, "Vendas 2026.json");
  await writeProject(path, INITIAL_DOCUMENT);
  expect(await readProject(path)).toEqual(INITIAL_DOCUMENT);
  expect(await readdir(folder)).toEqual(["Vendas 2026.json"]);
  expect(projectName(path)).toBe("Vendas 2026");
});

it("aceita arquivo com a marca de UTF-8 do Windows", async () => {
  const path = join(folder, "a.json");
  await writeFile(path, `\uFEFF${JSON.stringify(INITIAL_DOCUMENT)}`);
  expect(await readProject(path)).toEqual(INITIAL_DOCUMENT);
});

it.each([
  ["{", /JSON válido/],
  ['{"version":1}', /projeto válido[\s\S]*sheets/],
])("explica por que não abriu %s", async (content, message) => {
  const path = join(folder, "a.json");
  await writeFile(path, content);
  await expect(readProject(path)).rejects.toThrow(message);
});

it("mantém o arquivo anterior quando a gravação falha", async () => {
  const path = join(folder, "a.json");
  await writeFile(path, "original");
  await expect(writeSafely(join(folder, "não existe", "a.json"), "novo")).rejects.toThrow(/não existe mais/);
  expect(await readFile(path, "utf8")).toBe("original");
});

it("entrega a planilha do Excel sem interpretá-la", async () => {
  const path = join(folder, "Contas.XLSX");
  await writeFile(path, new Uint8Array([1, 2, 3]));
  expect([path, "a.xls", "b.XLSB", "c.csv", "a.xlsx.json", "xls"].map(isSpreadsheet)).toEqual([true, true, true, true, false, false]);
  expect(await readSpreadsheetFile(path)).toEqual(new Uint8Array([1, 2, 3]));
  await expect(readSpreadsheetFile(join(folder, "b.xlsx"))).rejects.toThrow(/não existe mais/);
});

it("grava ao lado sem passar por cima de nada", async () => {
  const source = join(folder, "Vendas.2025.xls");
  await writeFile(join(folder, "Vendas.2025.xlsx"), "já existia");
  expect(await writeBeside(source, new Uint8Array([1]))).toBe(join(folder, "Vendas.2025 (2).xlsx"));
  expect(await writeBeside(source, new Uint8Array([2]))).toBe(join(folder, "Vendas.2025 (3).xlsx"));
  expect(await readFile(join(folder, "Vendas.2025.xlsx"), "utf8")).toBe("já existia");
  expect(await readdir(folder)).toHaveLength(3);
});

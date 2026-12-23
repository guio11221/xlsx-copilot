import { readFile } from "node:fs/promises";
import ExcelJS from "exceljs";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";
import { loadConfig } from "../src/config.ts";
import { contentDisposition, createServer } from "../src/server.ts";

// Iniciar uma thread carrega o motor inteiro, o que demora em um computador ocupado.
vi.setConfig({ testTimeout: 30_000 });

const KEY = "chave-de-teste-123456";
const auth = { authorization: `Bearer ${KEY}` };
const app = createServer(loadConfig({ API_KEY: KEY, MAX_BODY_MB: "1", MAX_CELLS: "1000", WORKERS: "1" }));
let example: object;

beforeAll(async () => {
  example = JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8"));
});
afterAll(() => app.close());

const post = (url: string, payload: string | object, headers: Record<string, string> = auth) =>
  app.inject({ method: "POST", url, payload, headers: { "content-type": "application/json", ...headers } });

const textTable = (rows: object[], columns = [{ key: "a", header: "A", type: "text" }]) => ({
  version: 1,
  sheets: [{ name: "A", blocks: [{ id: "t", type: "table", at: "A1", columns, rows }] }],
});

describe("gerar", () => {
  it("devolve o arquivo pronto", async () => {
    const response = await post("/v1/workbooks?filename=Relat%C3%B3rio", example);
    expect(response.statusCode).toBe(200);
    expect(response.headers["content-type"]).toContain("spreadsheetml");
    expect(response.headers["content-disposition"]).toContain("filename*=UTF-8''Relat%C3%B3rio.xlsx");
    const file = new ExcelJS.Workbook();
    await file.xlsx.load(new Uint8Array(response.rawPayload).buffer);
    expect(file.getWorksheet("Vendas")?.getCell("G7").value).toMatchObject({ formula: "SUM(G4:G6)", result: 645.09 });
  });

  it("explica os problemas do documento", async () => {
    const response = await post("/v1/workbooks", textTable([{ a: 1 }]));
    expect(response.statusCode).toBe(422);
    expect(response.json()).toMatchObject({
      error: { code: "INVALID_DOCUMENT" },
      problems: [{ code: "VALUE_TYPE_MISMATCH", path: "sheets[0].blocks[0].rows[0].a" }],
    });
  });

  it("recusa um pedido pequeno que geraria células demais", async () => {
    const response = await post("/v1/workbooks", textTable(Array.from({ length: 2000 }, () => ({}))));
    expect(response.statusCode).toBe(422);
    expect(response.json().problems[0].code).toBe("DOCUMENT_TOO_LARGE");
  });
});

describe("validar", () => {
  it("responde 200 nos dois casos", async () => {
    const valid = await post("/v1/workbooks/validate", example);
    expect([valid.statusCode, valid.json()]).toEqual([200, { valid: true, problems: [], truncated: false }]);
    const invalid = await post("/v1/workbooks/validate", {});
    expect([invalid.statusCode, invalid.json().valid]).toEqual([200, false]);
  });
});

describe("pedidos recusados", () => {
  it.each([
    ["sem chave", {}],
    ["com a chave errada", { authorization: "Bearer errada" }],
    ["com outro esquema", { authorization: KEY }],
  ])("%s", async (_name, headers) => {
    const response = await post("/v1/workbooks", example, headers as Record<string, string>);
    expect([response.statusCode, response.json().error.code]).toEqual([401, "UNAUTHORIZED"]);
  });

  it.each([
    ["JSON quebrado", "{", 400, "INVALID_REQUEST"],
    ["corpo vazio", "", 400, "INVALID_REQUEST"],
    ["tentativa de alterar protótipos", '{"__proto__":{"x":1}}', 400, "INVALID_REQUEST"],
    ["corpo grande demais", `"${"x".repeat(1024 * 1024)}"`, 413, "TOO_LARGE"],
  ])("%s", async (_name, body, status, code) => {
    const response = await post("/v1/workbooks", body);
    expect([response.statusCode, response.json().error.code]).toEqual([status, code]);
  });

  it("outro tipo de conteúdo", async () => {
    expect((await post("/v1/workbooks", "a,b", { ...auth, "content-type": "text/csv" })).statusCode).toBe(415);
  });

  it("endereço inexistente", async () => {
    expect((await app.inject("/nada")).json()).toMatchObject({ error: { code: "NOT_FOUND" } });
  });
});

it("publica o formato e a situação do servidor", async () => {
  expect((await app.inject("/health")).json()).toEqual({ status: "ok" });
  expect((await app.inject({ url: "/v1/schema", headers: auth })).json()).toMatchObject({ type: "object", required: ["version", "sheets"] });
});

it("interrompe o que demora e continua atendendo", async () => {
  // Um milissegundo nunca basta para iniciar uma thread.
  const slow = createServer({ ...loadConfig({}), timeoutMs: 1 });
  const response = await slow.inject({ method: "POST", url: "/v1/workbooks", payload: example });
  expect([response.statusCode, response.json().error.code]).toEqual([503, "TIMEOUT"]);
  expect((await slow.inject("/health")).statusCode).toBe(200);
  await slow.close();
});

it("recusa na hora quando a fila enche, e volta a aceitar", async () => {
  const busy = createServer({ ...loadConfig({}), workers: 1, maxQueue: 1 });
  const send = () => busy.inject({ method: "POST", url: "/v1/workbooks", payload: example });
  const responses = await Promise.all([send(), send(), send()]);
  expect(responses.map(({ statusCode }) => statusCode).sort()).toEqual([200, 200, 503]);
  expect(responses.find(({ statusCode }) => statusCode === 503)?.headers["retry-after"]).toBe("5");
  expect((await send()).statusCode).toBe(200);
  await busy.close();
});

it("não revela detalhes de defeitos internos", async () => {
  const pool = { run: () => Promise.reject(new Error("senha do banco")), close: () => Promise.resolve() };
  const broken = createServer(loadConfig({}), { pool });
  const response = await broken.inject({ method: "POST", url: "/v1/workbooks", payload: {} });
  expect([response.statusCode, response.json()]).toEqual([500, { error: { code: "INTERNAL", message: "Erro interno." } }]);
});

describe("configuração", () => {
  it.each([
    [{ HOST: "0.0.0.0" }, /API_KEY/],
    [{ API_KEY: "curta" }, /16 caracteres/],
    [{ PORT: "abc" }, /PORT/],
    [{ MAX_CELLS: "0" }, /MAX_CELLS/],
  ])("recusa %j", (env, message) => {
    expect(() => loadConfig(env as Record<string, string>)).toThrow(message);
  });

  it("só atende este computador por padrão", () => {
    expect(loadConfig({})).toMatchObject({ host: "127.0.0.1", apiKey: null });
  });
});

it.each([
  ["", 'filename="planilha.xlsx"'],
  ["Preços.xlsx", 'filename="Precos.xlsx"'],
  ['a"\r\nSet-Cookie: x', 'filename="a___Set-Cookie_ x.xlsx"'],
  ["../../etc", 'filename=".._.._etc.xlsx"'],
])("nome de arquivo %j", (requested, expected) => {
  expect(contentDisposition(requested)).toContain(expected);
});

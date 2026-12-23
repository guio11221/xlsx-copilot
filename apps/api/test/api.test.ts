import { readFile } from "node:fs/promises";
import { connect } from "node:net";
import { setTimeout } from "node:timers/promises";
import { openZip } from "@xlsx-copilot/zip";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";
import { loadConfig } from "../src/config.ts";
import type { HttpServer } from "../src/http.ts";
import { contentDisposition, createServer } from "../src/server.ts";
import { TaskTimeoutError, ThreadPool } from "../src/thread-pool.ts";

// Iniciar uma thread carrega o motor inteiro, o que demora em um computador ocupado.
vi.setConfig({ testTimeout: 30_000 });

const KEY = "chave-de-teste-123456";
const auth = { authorization: `Bearer ${KEY}` };
const lines: string[] = [];
const app = createServer(loadConfig({ API_KEY: KEY, MAX_BODY_MB: "1", MAX_CELLS: "1000", WORKERS: "1" }), { log: (line) => lines.push(line) });
let example: object;
let base: string;

/** Abre em uma porta livre. Os pedidos passam pela rede de verdade. */
const open = async (server: HttpServer) => `http://127.0.0.1:${await server.listen({ host: "127.0.0.1", port: 0 })}`;
const send = async (url: string, init?: RequestInit) => {
  const response = await fetch(url, init);
  const bytes = new Uint8Array(await response.arrayBuffer());
  return { status: response.status, headers: response.headers, bytes, json: () => JSON.parse(new TextDecoder().decode(bytes)) };
};
const sendJson = (url: string, body: string | object, headers: Record<string, string> = {}) =>
  send(url, { method: "POST", body: typeof body === "string" ? body : JSON.stringify(body), headers: { "content-type": "application/json", ...headers } });

beforeAll(async () => {
  base = await open(app);
  example = JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8"));
});
afterAll(() => app.close());

const post = (path: string, body: string | object, headers: Record<string, string> = auth) => sendJson(base + path, body, headers);

const textTable = (rows: object[], columns = [{ key: "a", header: "A", type: "text" }]) => ({
  version: 1,
  sheets: [{ name: "A", blocks: [{ id: "t", type: "table", at: "A1", columns, rows }] }],
});

describe("converter", () => {
  const convert = (path: string, body: string | Uint8Array) => send(base + path, { method: "POST", body: body as string, headers: auth });

  it("devolve o .xlsx com o resumo das diferenças", async () => {
    const response = await convert("/v1/convert?filename=Pre%C3%A7os.csv", `código;valor\n00123;1,5\n00124;"${"x".repeat(40_000)}"`);
    expect(response.status).toBe(200);
    expect(response.headers.get("content-disposition")).toContain('filename="Precos.xlsx"');
    expect(response.headers.get("x-conversion-differences")).toBe("textCut=1");
    const files = openZip(response.bytes);
    expect(await files.find(({ path }) => path === "xl/workbook.xml")!.text()).toContain('name="Preços"');
  });

  it("só o relatório, ou os dados em JSON", async () => {
    const report = { sheets: ["Lista"], cells: 4, formulas: 0, differences: [] };
    expect((await convert("/v1/convert/report?filename=Lista.csv", "a;b\n1;2")).json()).toEqual(report);
    const { document, report: same } = (await convert("/v1/convert/document?filename=Lista.csv", "a;b\n1;2")).json();
    expect(same).toEqual(report);
    // O documento lido pode ser enviado de volta para gerar o arquivo.
    expect((await post("/v1/workbooks", document)).status).toBe(200);
  });

  it("converte um .xlsx gerado aqui", async () => {
    const { bytes } = await post("/v1/workbooks", example);
    const response = await convert("/v1/convert/report", bytes);
    expect(response.json()).toMatchObject({ sheets: ["Vendas"], differences: [{ code: "appearance" }] });
  });

  it.each([
    ["vazio", "", 400, "INVALID_REQUEST"],
    ["não é planilha", "%PDF-1.7", 422, "INVALID_FILE"],
    ["células demais", "1;2;3;4;5\n".repeat(300), 422, "INVALID_FILE"],
  ])("recusa: %s", async (_name, body, status, code) => {
    const response = await convert("/v1/convert", body);
    expect([response.status, response.json().error.code]).toEqual([status, code]);
  });

  it("pede a chave", async () => {
    expect((await send(`${base}/v1/convert`, { method: "POST", body: "a" })).status).toBe(401);
  });
});

describe("gerar", () => {
  it("devolve o arquivo pronto", async () => {
    const response = await post("/v1/workbooks?filename=Relat%C3%B3rio", example);
    expect(response.status).toBe(200);
    expect(response.headers.get("content-type")).toContain("spreadsheetml");
    expect(response.headers.get("content-disposition")).toContain("filename*=UTF-8''Relat%C3%B3rio.xlsx");
    const sheet = openZip(response.bytes).find(({ path }) => path === "xl/worksheets/sheet1.xml")!;
    expect(await sheet.text()).toContain("<f>SUM(G4:G6)</f><v>645.09</v>");
  });

  it("explica os problemas do documento", async () => {
    const response = await post("/v1/workbooks", textTable([{ a: 1 }]));
    expect(response.status).toBe(422);
    expect(response.json()).toMatchObject({
      error: { code: "INVALID_DOCUMENT" },
      problems: [{ code: "VALUE_TYPE_MISMATCH", path: "sheets[0].blocks[0].rows[0].a" }],
    });
  });

  it("recusa um pedido pequeno que geraria células demais", async () => {
    const response = await post("/v1/workbooks", textTable(Array.from({ length: 2000 }, () => ({}))));
    expect(response.status).toBe(422);
    expect(response.json().problems[0].code).toBe("DOCUMENT_TOO_LARGE");
  });
});

describe("validar", () => {
  it("responde 200 nos dois casos", async () => {
    const valid = await post("/v1/workbooks/validate", example);
    expect([valid.status, valid.json()]).toEqual([200, { valid: true, problems: [], truncated: false }]);
    const invalid = await post("/v1/workbooks/validate", {});
    expect([invalid.status, invalid.json().valid]).toEqual([200, false]);
  });
});

describe("pedidos recusados", () => {
  it.each([
    ["sem chave", {}],
    ["com a chave errada", { authorization: "Bearer errada" }],
    ["com outro esquema", { authorization: KEY }],
  ])("%s", async (_name, headers) => {
    const response = await post("/v1/workbooks", example, headers as Record<string, string>);
    expect([response.status, response.json().error.code]).toEqual([401, "UNAUTHORIZED"]);
  });

  it.each([
    ["JSON quebrado", "{", 400, "INVALID_REQUEST"],
    ["corpo vazio", "", 400, "INVALID_REQUEST"],
    ["tentativa de alterar protótipos", '{"__proto__":{"x":1}}', 422, "INVALID_DOCUMENT"],
    ["corpo grande demais", `"${"x".repeat(1024 * 1024)}"`, 413, "TOO_LARGE"],
  ])("%s", async (_name, body, status, code) => {
    const response = await post("/v1/workbooks", body);
    expect([response.status, response.json().error.code]).toEqual([status, code]);
  });

  it("outro tipo de conteúdo", async () => {
    expect((await post("/v1/workbooks", "a,b", { ...auth, "content-type": "text/csv" })).status).toBe(415);
  });

  it.each([["/nada"], ["/v1"], ["/v1/schema/"], ["//health"], ["/%"]])("endereço inexistente: %s", async (path) => {
    const response = await send(base + path, { headers: auth });
    expect([response.status, response.json().error.code]).toEqual([404, "NOT_FOUND"]);
  });

  it("um corpo grande sem tamanho anunciado", async () => {
    const chunk = new Uint8Array(64 * 1024).fill(32);
    let sent = 0;
    const body = new ReadableStream({ pull: (controller) => (sent++ < 40 ? controller.enqueue(chunk) : controller.close()) });
    const response = await send(`${base}/v1/workbooks`, { method: "POST", body, duplex: "half", headers: { ...auth, "content-type": "application/json" } } as RequestInit);
    expect([response.status, response.json().error.code]).toEqual([413, "TOO_LARGE"]);
  });

  it("quem desiste no meio do envio não atrapalha os outros", async () => {
    const { hostname, port } = new URL(base);
    const socket = connect(Number(port), hostname);
    socket.write(`POST /v1/workbooks HTTP/1.1\r\nHost: x\r\nAuthorization: Bearer ${KEY}\r\nContent-Type: application/json\r\nContent-Length: 100\r\n\r\n{"ver`);
    await setTimeout(100);
    socket.destroy();
    await vi.waitFor(() => expect(lines).toContainEqual(expect.stringMatching(/^POST \/v1\/workbooks interrompido/)));
    expect(lines.filter((line) => line.startsWith("Defeito"))).toEqual([]);
    expect((await send(`${base}/health`)).status).toBe(200);
  });
});

it("publica o formato e a situação do servidor", async () => {
  expect((await send(`${base}/health?x=1`)).json()).toEqual({ status: "ok" });
  expect((await send(`${base}/v1/schema`, { headers: auth })).json()).toMatchObject({ type: "object", required: ["version", "sheets"] });
  // Só o primeiro "?" separa os parâmetros.
  const named = await post("/v1/workbooks?filename=a?b", example);
  expect(named.headers.get("content-disposition")).toBe(contentDisposition("a?b"));
  const head = await send(`${base}/health`, { method: "HEAD" });
  expect([head.status, head.headers.get("content-length"), head.bytes.length]).toEqual([200, "15", 0]);
});

it("anota cada pedido sem os parâmetros nem a chave", async () => {
  await send(`${base}/v1/schema?filename=segredo`, { headers: auth });
  await vi.waitFor(() => expect(lines.at(-1)).toMatch(/^GET \/v1\/schema 200 \d+ ms$/));
  expect(lines.join()).not.toMatch(/segredo|chave-de-teste/);
});

it("interrompe o que demora e continua atendendo", async () => {
  // Um milissegundo nunca basta para iniciar uma thread.
  const slow = createServer({ ...loadConfig({}), timeoutMs: 1 });
  const url = await open(slow);
  const response = await sendJson(`${url}/v1/workbooks`, example);
  expect([response.status, response.json().error.code]).toEqual([503, "TIMEOUT"]);
  expect((await send(`${url}/health`)).status).toBe(200);
  await slow.close();
});

it("recusa na hora quando a fila enche, e volta a aceitar", async () => {
  const busy = createServer({ ...loadConfig({}), workers: 1, maxQueue: 1 });
  const url = await open(busy);
  const generate = () => sendJson(`${url}/v1/workbooks`, example);
  const responses = await Promise.all([generate(), generate(), generate()]);
  expect(responses.map(({ status }) => status).sort()).toEqual([200, 200, 503]);
  expect(responses.find(({ status }) => status === 503)?.headers.get("retry-after")).toBe("5");
  expect((await generate()).status).toBe(200);
  await busy.close();
});

it("não revela detalhes de defeitos internos", async () => {
  const pool = { run: () => Promise.reject(new Error("senha do banco")), close: () => Promise.resolve() };
  const errors: unknown[] = [];
  const broken = createServer(loadConfig({}), { pool, log: (_line, error) => error && errors.push(error) });
  const response = await sendJson(`${await open(broken)}/v1/workbooks`, {});
  expect([response.status, response.json()]).toEqual([500, { error: { code: "INTERNAL", message: "Erro interno." } }]);
  // No log, sim: é ali que o defeito é investigado.
  expect(errors).toEqual([new Error("senha do banco")]);
  await broken.close();
});

it("ao encerrar, termina o que está em andamento", async () => {
  const server = createServer(loadConfig({}));
  const url = await open(server);
  const response = sendJson(`${url}/v1/workbooks`, example);
  await setTimeout(50);
  await server.close();
  expect((await response).status).toBe(200);
  await expect(fetch(`${url}/health`)).rejects.toThrow();
});

describe("threads", () => {
  /** Uma thread que faz o que a tarefa mandar. */
  const file = new URL(`data:text/javascript,${encodeURIComponent(`
    import { parentPort, threadId } from "node:worker_threads";
    parentPort.on("message", (task) => {
      if (task === "travar") while (true);
      if (task === "sair") process.exit(3);
      if (task === "memória") { const all = []; while (true) all.push(new Array(1e5).fill({})); }
      if (task === "erro") return parentPort.postMessage({ ok: false, error: new Error("defeito") });
      setTimeout(() => parentPort.postMessage({ ok: true, value: { task, threadId } }), 20);
    });`)}`);
  const create = (max: number) => new ThreadPool<string, { task: string; threadId: number }>(file, { max, memory: 32 });

  it("divide as tarefas entre as threads e reaproveita as que ficam livres", async () => {
    const pool = create(2);
    const results = await Promise.all(["a", "b", "c", "d", "e"].map((task) => pool.run(task, 5000)));
    expect(results.map(({ task }) => task)).toEqual(["a", "b", "c", "d", "e"]);
    expect(new Set(results.map(({ threadId }) => threadId)).size).toBe(2);
    await pool.close();
  });

  it.each([
    ["travar", TaskTimeoutError],
    ["sair", /encerrou no meio/],
    ["memória", /memory/],
    ["erro", /defeito/],
  ])("depois de %s, a tarefa seguinte funciona", async (task, error) => {
    const pool = create(1);
    // A segunda já está na fila quando a primeira falha.
    const [first, second] = await Promise.allSettled([pool.run(task, task === "travar" ? 500 : 20_000), pool.run("seguinte", 25_000)]);
    expect(() => {
      throw (first as PromiseRejectedResult).reason;
    }).toThrow(error);
    expect(second).toMatchObject({ status: "fulfilled", value: { task: "seguinte" } });
    await pool.close();
  });

  it("conta o tempo na fila, sem derrubar quem está executando", async () => {
    const pool = create(1);
    await pool.run("aquecer", 5000);
    const running = pool.run("a", 5000);
    await expect(pool.run("b", 1)).rejects.toThrow(TaskTimeoutError);
    expect(await running).toMatchObject({ task: "a" });
    await pool.close();
  });

  it("ao encerrar, responde a quem ainda espera", async () => {
    const pool = create(1);
    const waiting = Promise.allSettled([pool.run("travar", 20_000), pool.run("b", 20_000)]);
    await pool.close();
    expect((await waiting).map(({ status }) => status)).toEqual(["rejected", "rejected"]);
    await expect(pool.run("c", 1000)).rejects.toThrow("encerradas");
  });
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

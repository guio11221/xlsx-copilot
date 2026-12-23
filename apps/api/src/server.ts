import { READABLE_EXTENSIONS } from "@xlsx-copilot/converter";
import { workbookJsonSchema } from "@xlsx-copilot/core";
import { XLSX_MIME } from "@xlsx-copilot/writer";
import { isAuthorized } from "./auth.ts";
import type { Config } from "./config.ts";
import { ApiError } from "./errors.ts";
import { createHttpServer, type HttpOptions, type HttpServer, type Request, type Route } from "./http.ts";
import { createPool, type Pool } from "./pool.ts";
import type { TaskResult, TaskSuccess } from "./worker.ts";

interface ServerOptions {
  log?: HttpOptions["log"];
  /** Substitui as threads nos testes. */
  pool?: Pool;
}

/**
 * Monta o servidor. As rotas só traduzem HTTP: recebem o pedido, chamam o
 * motor e escolhem o status. Nenhuma regra de planilha fica aqui.
 */
export function createServer(config: Config, { log = () => {}, pool = createPool(config) }: ServerOptions = {}): HttpServer {
  const schema = workbookJsonSchema();
  const convert = async ({ bytes, query }: Request, kind: "convert" | "read"): Promise<TaskSuccess> => {
    const source = await bytes();
    if (source.length === 0) throw new ApiError(400, "INVALID_REQUEST", "Envie o arquivo no corpo do pedido.");
    // Em um formato sem abas, o nome do arquivo vira o da aba.
    return finished(await pool.run({ kind, source, name: withoutExtension(query.get("filename") ?? "") }));
  };
  const routes: Route[] = [
    // Sem chave, para servir a quem verifica se o servidor está no ar.
    { method: "GET", path: "/health", handle: () => ({ body: { status: "ok" } }) },
    ...[
      { method: "GET", path: "/v1/schema", handle: () => ({ body: schema }) } satisfies Route,
      {
        method: "POST",
        path: "/v1/workbooks",
        async handle({ json, query }) {
          const result = finished(await pool.run({ kind: "generate", input: await json() }));
          return { headers: fileHeaders(query.get("filename")), body: result.bytes! };
        },
      } satisfies Route,
      {
        // Um documento com problemas é uma resposta normal desta rota, e não um erro.
        method: "POST",
        path: "/v1/workbooks/validate",
        async handle({ json }) {
          const result = await pool.run({ kind: "validate", input: await json() });
          return { body: "problems" in result ? { valid: false, problems: result.problems, truncated: result.truncated } : { valid: true, problems: [], truncated: false } };
        },
      } satisfies Route,
      {
        method: "POST",
        path: "/v1/convert",
        async handle(request) {
          const { bytes, report } = await convert(request, "convert");
          // Um resumo que cabe em um cabeçalho, para notar uma diferença sem converter de novo.
          const differences = report!.differences.map(({ code, count }) => `${code}=${count}`).join(", ");
          return { headers: { ...fileHeaders(request.query.get("filename")), "x-conversion-differences": differences || "none" }, body: bytes! };
        },
      } satisfies Route,
      {
        // Converte de verdade e descarta o arquivo: o relatório é o do resultado, e não uma previsão.
        method: "POST",
        path: "/v1/convert/report",
        handle: async (request) => ({ body: (await convert(request, "convert")).report! }),
      } satisfies Route,
      {
        method: "POST",
        path: "/v1/convert/document",
        async handle(request) {
          const { spec, report } = await convert(request, "read");
          return { body: { document: spec!, report: report! } };
        },
      } satisfies Route,
    ].map((route) => withKey(route, config.apiKey)),
  ];
  const server = createHttpServer({ routes, maxBodyBytes: config.maxBodyBytes, log });
  return {
    listen: server.listen,
    async close() {
      // Nesta ordem: os pedidos em andamento ainda usam as threads.
      await server.close();
      await pool.close();
    },
  };
}

/** Exige a chave antes de ler o corpo: sem ela, nem vale receber o documento. */
function withKey(route: Route, apiKey: string | null): Route {
  return {
    ...route,
    handle(request) {
      if (apiKey && !isAuthorized(request.headers.authorization, apiKey)) {
        throw new ApiError(401, "UNAUTHORIZED", "Envie a chave no cabeçalho Authorization: Bearer <chave>.");
      }
      return route.handle(request);
    },
  };
}

/** Separa o que deu certo. @throws {ApiError} com o que quem chamou precisa corrigir */
function finished(result: TaskResult): TaskSuccess {
  if (result.ok) return result;
  if ("unreadable" in result) throw new ApiError(422, "INVALID_FILE", result.unreadable);
  const { problems, truncated } = result;
  throw new ApiError(422, "INVALID_DOCUMENT", "O documento tem problemas.", { problems, truncated });
}

const fileHeaders = (name: string | null) => ({ "content-type": XLSX_MIME, "content-disposition": contentDisposition(name ?? "") });

const EXTENSION = new RegExp(`\\.(${READABLE_EXTENSIONS.join("|")})$`, "i");
const withoutExtension = (name: string): string => name.replace(EXTENSION, "");

/** Monta o cabeçalho com o nome do arquivo, sem deixar o pedido injetar nada nele. */
export function contentDisposition(requested: string): string {
  const name =
    withoutExtension(requested)
      // Caracteres de controle e os que o Windows recusa em nomes de arquivo.
      .replace(/[\p{Cc}\p{Cs}<>:"/\\|?*]/gu, "_")
      .trim()
      .slice(0, 100) || "planilha";
  // `filename` só aceita ASCII; `filename*` leva os acentos aos programas atuais.
  const ascii = name.normalize("NFD").replace(/\p{M}/gu, "").replace(/[^ -~]/g, "_");
  const encoded = encodeURIComponent(name.toWellFormed()).replace(/['()*]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
  return `attachment; filename="${ascii}.xlsx"; filename*=UTF-8''${encoded}.xlsx`;
}

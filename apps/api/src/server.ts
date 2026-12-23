import { workbookJsonSchema } from "@xlsx-copilot/core";
import { XLSX_MIME } from "@xlsx-copilot/writer";
import { isAuthorized } from "./auth.ts";
import type { Config } from "./config.ts";
import { ApiError } from "./errors.ts";
import { createHttpServer, type HttpOptions, type HttpServer, type Route } from "./http.ts";
import { createPool, type Pool } from "./pool.ts";
import type { TaskResult } from "./worker.ts";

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
  const routes: Route[] = [
    // Sem chave, para servir a quem verifica se o servidor está no ar.
    { method: "GET", path: "/health", handle: () => ({ body: { status: "ok" } }) },
    ...[
      { method: "GET", path: "/v1/schema", handle: () => ({ body: schema }) } satisfies Route,
      {
        method: "POST",
        path: "/v1/workbooks",
        async handle({ json, query }) {
          const result = await pool.run(await json(), { generate: true });
          if (!result.ok) throw invalidDocument(result);
          return { headers: { "content-type": XLSX_MIME, "content-disposition": contentDisposition(query.get("filename") ?? "") }, body: result.bytes! };
        },
      } satisfies Route,
      {
        // Um documento com problemas é uma resposta normal desta rota, e não um erro.
        method: "POST",
        path: "/v1/workbooks/validate",
        async handle({ json }) {
          const result = await pool.run(await json(), { generate: false });
          return { body: result.ok ? { valid: true, problems: [], truncated: false } : { valid: false, problems: result.problems, truncated: result.truncated } };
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

function invalidDocument({ problems, truncated }: Extract<TaskResult, { ok: false }>): ApiError {
  return new ApiError(422, "INVALID_DOCUMENT", "O documento tem problemas.", { problems, truncated });
}

/** Monta o cabeçalho com o nome do arquivo, sem deixar o pedido injetar nada nele. */
export function contentDisposition(requested: string): string {
  const name =
    requested
      .replace(/\.xlsx$/i, "")
      // Caracteres de controle e os que o Windows recusa em nomes de arquivo.
      .replace(/[\p{Cc}\p{Cs}<>:"/\\|?*]/gu, "_")
      .trim()
      .slice(0, 100) || "planilha";
  // `filename` só aceita ASCII; `filename*` leva os acentos aos programas atuais.
  const ascii = name.normalize("NFD").replace(/\p{M}/gu, "").replace(/[^ -~]/g, "_");
  const encoded = encodeURIComponent(name.toWellFormed()).replace(/['()*]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
  return `attachment; filename="${ascii}.xlsx"; filename*=UTF-8''${encoded}.xlsx`;
}

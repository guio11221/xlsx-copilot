import { workbookJsonSchema } from "@xlsx-copilot/core";
import { XLSX_MIME } from "@xlsx-copilot/writer";
import Fastify, { type FastifyError, type FastifyInstance } from "fastify";
import { isAuthorized } from "./auth.ts";
import type { Config } from "./config.ts";
import { ApiError } from "./errors.ts";
import { createPool, type Pool } from "./pool.ts";
import type { TaskResult } from "./worker.ts";

interface ServerOptions {
  logger?: boolean;
  /** Substitui as threads nos testes. */
  pool?: Pool;
}

/**
 * Monta o servidor. As rotas só traduzem HTTP: recebem o pedido, chamam o
 * motor e escolhem o status. Nenhuma regra de planilha fica aqui.
 */
export function createServer(config: Config, { logger = false, pool = createPool(config) }: ServerOptions = {}): FastifyInstance {
  const app = Fastify({ logger, bodyLimit: config.maxBodyBytes });
  app.addHook("onClose", () => pool.close());

  app.setNotFoundHandler(() => {
    throw new ApiError(404, "NOT_FOUND", "Este endereço não existe.");
  });

  app.setErrorHandler((error: FastifyError | ApiError, request, reply) => {
    const known = toApiError(error);
    if (known.status === 500) request.log.error(error);
    if (known.code === "BUSY") void reply.header("retry-after", "5");
    return reply.status(known.status).send(known.toBody());
  });

  // Sem chave, para servir a quem verifica se o servidor está no ar.
  app.get("/health", () => ({ status: "ok" }));

  void app.register(
    async (v1) => {
      // Antes de ler o corpo: sem a chave, nem vale receber o documento.
      v1.addHook("onRequest", async (request) => {
        if (config.apiKey && !isAuthorized(request.headers.authorization, config.apiKey)) {
          throw new ApiError(401, "UNAUTHORIZED", "Envie a chave no cabeçalho Authorization: Bearer <chave>.");
        }
      });

      const schema = workbookJsonSchema();
      v1.get("/schema", () => schema);

      v1.post<{ Querystring: { filename?: string | string[] } }>("/workbooks", async (request, reply) => {
        const result = await pool.run(request.body, { generate: true });
        if (!result.ok) throw invalidDocument(result);
        return reply
          .type(XLSX_MIME)
          .header("content-disposition", contentDisposition([request.query.filename ?? ""].flat()[0]!))
          .send(Buffer.from(result.bytes!));
      });

      // Um documento com problemas é uma resposta normal desta rota, e não um erro.
      v1.post("/workbooks/validate", async (request) => {
        const result = await pool.run(request.body, { generate: false });
        return result.ok
          ? { valid: true, problems: [], truncated: false }
          : { valid: false, problems: result.problems, truncated: result.truncated };
      });
    },
    { prefix: "/v1" },
  );

  return app;
}

function invalidDocument({ problems, truncated }: Extract<TaskResult, { ok: false }>): ApiError {
  return new ApiError(422, "INVALID_DOCUMENT", "O documento tem problemas.", { problems, truncated });
}

function toApiError(error: FastifyError | ApiError): ApiError {
  if (error instanceof ApiError) return error;
  if (error.statusCode === 413) return new ApiError(413, "TOO_LARGE", "O pedido passa do tamanho máximo.");
  if (error.statusCode === 415) return new ApiError(415, "INVALID_REQUEST", "Envie o documento como application/json.");
  if (error.statusCode && error.statusCode < 500) return new ApiError(error.statusCode, "INVALID_REQUEST", "O corpo do pedido não é um JSON válido.");
  // Detalhes de defeitos internos vão para o log, nunca para quem chamou.
  return new ApiError(500, "INTERNAL", "Erro interno.");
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

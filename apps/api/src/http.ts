import { createServer, type IncomingMessage, type ServerResponse } from "node:http";
import type { AddressInfo } from "node:net";
import { ApiError } from "./errors.ts";

export interface Request {
  headers: IncomingMessage["headers"];
  query: URLSearchParams;
  /** Lê o corpo, que precisa ser JSON. @throws {ApiError} */
  json(): Promise<unknown>;
  /** Lê o corpo como ele veio, de qualquer tipo. @throws {ApiError} */
  bytes(): Promise<Uint8Array>;
}

/** O que uma rota devolve. Bytes vão como estão, e o resto vira JSON. */
export interface Response {
  status?: number;
  headers?: Record<string, string>;
  body: object | Uint8Array;
}

export interface Route {
  method: "GET" | "POST";
  path: string;
  handle(request: Request): Response | Promise<Response>;
}

export interface HttpOptions {
  routes: readonly Route[];
  maxBodyBytes: number;
  /** Recebe uma linha por pedido e os defeitos internos. */
  log: (message: string, error?: unknown) => void;
}

export interface HttpServer {
  /** @returns a porta em uso, que com `port: 0` é escolhida pelo sistema */
  listen(address: { host: string; port: number }): Promise<number>;
  /** Para de aceitar pedidos e espera os que estão em andamento. */
  close(): Promise<void>;
}

/** Servidor HTTP com o mínimo de que a API precisa. Não conhece planilhas. */
export function createHttpServer({ routes, maxBodyBytes, log }: HttpOptions): HttpServer {
  let isClosing = false;

  const answer = async (request: IncomingMessage): Promise<Response> => {
    const path = pathOf(request);
    const query = new URLSearchParams(request.url!.slice(path.length));
    // Quem pede HEAD quer só o cabeçalho do GET; o próprio Node deixa de enviar o corpo.
    const method = request.method === "HEAD" ? "GET" : request.method;
    const route = routes.find((candidate) => candidate.method === method && candidate.path === path);
    if (!route) throw new ApiError(404, "NOT_FOUND", "Este endereço não existe.");
    return route.handle({ headers: request.headers, query, json: () => readJson(request, maxBodyBytes), bytes: () => readBody(request, maxBodyBytes) });
  };

  const server = createServer((request, response) => {
    const start = performance.now();
    // Só o caminho: os parâmetros podem ter dados de quem chamou.
    const path = pathOf(request);
    response.on("close", () => log(`${request.method} ${path} ${response.writableFinished ? response.statusCode : "interrompido"} ${Math.round(performance.now() - start)} ms`));
    void answer(request)
      .catch((error: unknown) => {
        // Se quem chamou desistiu, não há defeito nem a quem responder.
        if (!(error instanceof ApiError) && !response.destroyed) log(`Defeito em ${request.method} ${path}`, error);
        return errorResponse(error);
      })
      .then((result) => send(response, result, isClosing));
  });

  return {
    listen: ({ host, port }) =>
      new Promise((resolve, reject) => {
        server.once("error", reject);
        server.listen(port, host, () => {
          server.off("error", reject);
          resolve((server.address() as AddressInfo).port);
        });
      }),
    close: () => {
      isClosing = true;
      return new Promise((resolve) => server.close(() => resolve()));
    },
  };
}

const pathOf = (request: IncomingMessage): string => request.url!.split("?", 1)[0]!;

function send(response: ServerResponse, { status = 200, headers, body }: Response, isLast: boolean): void {
  if (response.destroyed) return;
  const content = body instanceof Uint8Array ? body : Buffer.from(JSON.stringify(body));
  response.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    ...headers,
    "content-length": content.length,
    // Ao encerrar, uma conexão mantida aberta seguraria o servidor.
    ...(isLast && { connection: "close" }),
  });
  // Se o corpo do pedido não foi lido até o fim, o Node descarta o resto, sem guardar.
  response.end(content);
}

function errorResponse(error: unknown): Response {
  // Detalhes de defeitos internos vão para o log, nunca para quem chamou.
  const known = error instanceof ApiError ? error : new ApiError(500, "INTERNAL", "Erro interno.");
  return { status: known.status, body: known.toBody(), ...(known.code === "BUSY" && { headers: { "retry-after": "5" } }) };
}

async function readJson(request: IncomingMessage, maxBytes: number): Promise<unknown> {
  const type = request.headers["content-type"]?.split(";", 1)[0]!.trim().toLowerCase();
  if (type !== "application/json") throw new ApiError(415, "INVALID_REQUEST", "Envie o documento como application/json.");
  const text = new TextDecoder().decode(await readBody(request, maxBytes));
  try {
    return JSON.parse(text);
  } catch {
    throw new ApiError(400, "INVALID_REQUEST", "O corpo do pedido não é um JSON válido.");
  }
}

function readBody(request: IncomingMessage, maxBytes: number): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const refuse = () => {
      request.off("data", receive);
      // Recebe o resto sem guardar, para a resposta chegar a quem ainda está enviando.
      request.resume();
      reject(new ApiError(413, "TOO_LARGE", "O pedido passa do tamanho máximo."));
    };
    const chunks: Buffer[] = [];
    let size = 0;
    const receive = (chunk: Buffer) => {
      size += chunk.length;
      // O tamanho anunciado pode faltar ou ser mentira.
      if (size > maxBytes) refuse();
      else chunks.push(chunk);
    };
    if (Number(request.headers["content-length"]) > maxBytes) return refuse();
    request.on("data", receive);
    request.on("end", () => resolve(Buffer.concat(chunks)));
    request.on("error", reject);
  });
}

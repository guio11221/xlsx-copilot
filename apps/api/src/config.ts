/** Configuração do servidor. Tudo vem de variáveis de ambiente. */
export interface Config {
  host: string;
  port: number;
  /** Chave exigida em cada pedido. `null` libera o acesso, só neste computador. */
  apiKey: string | null;
  maxBodyBytes: number;
  maxCells: number;
  /** Tempo máximo de um pedido, somando a espera na fila. */
  timeoutMs: number;
  /** Gerações ao mesmo tempo. Cada uma ocupa um núcleo do processador. */
  workers: number;
  /** Pedidos esperando uma vaga. Os que passarem disso são recusados na hora. */
  maxQueue: number;
}

const LOCAL_HOSTS = new Set(["127.0.0.1", "::1", "localhost"]);

/**
 * Lê a configuração.
 * @throws se algum valor for inválido ou se a API ficaria aberta na rede sem chave.
 */
export function loadConfig(env: Readonly<Record<string, string | undefined>>): Config {
  const integer = (name: string, fallback: number, min = 1): number => {
    const text = env[name];
    if (text === undefined || text === "") return fallback;
    const value = Number(text);
    if (!Number.isSafeInteger(value) || value < min) throw new Error(`${name} precisa ser um número inteiro a partir de ${min}.`);
    return value;
  };

  const config: Config = {
    host: env.HOST || "127.0.0.1",
    port: integer("PORT", 3000, 0),
    apiKey: env.API_KEY || null,
    maxBodyBytes: integer("MAX_BODY_MB", 10) * 1024 * 1024,
    maxCells: integer("MAX_CELLS", 200_000),
    timeoutMs: integer("TIMEOUT_SECONDS", 30) * 1000,
    workers: integer("WORKERS", 2),
    maxQueue: integer("MAX_QUEUE", 20, 0),
  };
  if (!LOCAL_HOSTS.has(config.host) && !config.apiKey) {
    throw new Error("Defina API_KEY para aceitar pedidos de outros computadores.");
  }
  if (config.apiKey && config.apiKey.length < 16) throw new Error("API_KEY precisa ter pelo menos 16 caracteres.");
  return config;
}

import { loadConfig } from "./config.ts";
import { createServer } from "./server.ts";

/** Uma linha por acontecimento, com a hora na frente. */
function log(message: string, error?: unknown): void {
  const line = `${new Date().toISOString()} ${message}`;
  if (error === undefined) console.log(line);
  else console.error(line, error);
}

/** Inicia a API com a configuração das variáveis de ambiente. */
try {
  const config = loadConfig(process.env);
  const app = createServer(config, { log });
  for (const signal of ["SIGINT", "SIGTERM"] as const) {
    // Termina os pedidos em andamento antes de sair.
    process.once(signal, () => void app.close().then(() => process.exit(0)));
  }
  const port = await app.listen({ host: config.host, port: config.port });
  log(`API em http://${config.host.includes(":") ? `[${config.host}]` : config.host}:${port}`);
} catch (error) {
  console.error((error as Error).message);
  process.exit(1);
}

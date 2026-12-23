import { loadConfig } from "./config.ts";
import { createServer } from "./server.ts";

/** Inicia a API com a configuração das variáveis de ambiente. */
try {
  const config = loadConfig(process.env);
  const app = createServer(config, { logger: true });
  for (const signal of ["SIGINT", "SIGTERM"] as const) {
    // Termina os pedidos em andamento antes de sair.
    process.once(signal, () => void app.close().then(() => process.exit(0)));
  }
  await app.listen({ host: config.host, port: config.port });
} catch (error) {
  console.error((error as Error).message);
  process.exit(1);
}

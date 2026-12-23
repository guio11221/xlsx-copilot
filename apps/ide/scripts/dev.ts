import { spawn } from "node:child_process";
import { resolve } from "node:path";
// Fora do Electron, este pacote exporta o caminho do executável.
import electron from "electron";
import { createServer } from "vite";
import { buildElectron } from "./build.ts";

/** Abre o aplicativo em desenvolvimento: mudanças na tela aparecem na hora. */
const root = resolve(import.meta.dirname, "..");
const server = await createServer({ root, configFile: resolve(root, "vite.config.ts"), server: { host: "127.0.0.1" } });
await Promise.all([server.listen(), buildElectron()]);

const env: NodeJS.ProcessEnv = { ...process.env, IDE_DEV_URL: server.resolvedUrls!.local[0] };
// Terminais dentro de outros aplicativos Electron, como o VS Code, podem
// definir esta variável, e com ela o Electron abriria como um Node comum.
delete env.ELECTRON_RUN_AS_NODE;

spawn(electron as unknown as string, [root], { stdio: "inherit", env }).on("exit", async (code) => {
  await server.close();
  process.exit(code ?? 0);
});

import { resolve } from "node:path";
import { build, type Rolldown } from "vite";

const root = resolve(import.meta.dirname, "..");

/** Junta um arquivo do Electron e o que ele importa em um só, dentro de `dist`. */
async function bundle(entry: string, fileName: string, format: Rolldown.ModuleFormat): Promise<void> {
  await build({
    root,
    configFile: false,
    logLevel: "warn",
    // Sem isto os pacotes do projeto, que são .ts, ficariam de fora.
    ssr: { noExternal: true },
    build: {
      ssr: entry,
      outDir: "dist",
      emptyOutDir: false,
      rolldownOptions: { external: ["electron", /^node:/], output: { format, entryFileNames: fileName } },
    },
  });
}

/** Monta o processo principal e a ponte com a tela. */
export async function buildElectron(): Promise<void> {
  await Promise.all([
    bundle("electron/main.ts", "main.js", "es"),
    // Com sandbox, o Electron só aceita a ponte em CommonJS.
    bundle("electron/preload.ts", "preload.cjs", "cjs"),
  ]);
}

if (import.meta.main) await Promise.all([buildElectron(), build({ root, configFile: resolve(root, "vite.config.ts"), logLevel: "warn" })]);

import react from "@vitejs/plugin-react";
import { resolve } from "node:path";
import { defineConfig } from "vite";
import packageJson from "./package.json" with { type: "json" };

/** A tela do aplicativo. A janela e o acesso ao disco são montados em `scripts/build.ts`. */
export default defineConfig({
  // Endereços relativos: no aplicativo pronto, a página é aberta como arquivo.
  base: "./",
  build: {
    outDir: "dist/renderer",
    emptyOutDir: true,
    // Duas páginas: a do aplicativo e a janela de abertura.
    rolldownOptions: { input: ["index.html", "splash.html"].map((page) => resolve(import.meta.dirname, page)) },
  },
  plugins: [
    react(),
    { name: "versao", transformIndexHtml: (html) => html.replaceAll("%VERSION%", packageJson.version) },
    {
      name: "politica-de-seguranca",
      // Só no aplicativo pronto: o recarregamento automático usa código embutido,
      // que esta regra bloqueia. O Zod também tenta gerar código ao iniciar; o
      // console mostra o bloqueio, e ele segue por um caminho sem isso.
      apply: "build",
      transformIndexHtml: () => [
        {
          tag: "meta",
          injectTo: "head-prepend",
          attrs: { "http-equiv": "Content-Security-Policy", content: "default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'" },
        },
      ],
    },
  ],
});

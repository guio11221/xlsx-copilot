import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";

/** A tela do aplicativo. A janela e o acesso ao disco são montados em `scripts/build.ts`. */
export default defineConfig({
  // Endereços relativos: no aplicativo pronto, a página é aberta como arquivo.
  base: "./",
  build: { outDir: "dist/renderer", emptyOutDir: true },
  plugins: [
    react(),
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

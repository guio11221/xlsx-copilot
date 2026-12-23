import reactHooks from "eslint-plugin-react-hooks";
import tseslint from "typescript-eslint";

/**
 * Garante o sentido único das dependências: apps → writer e reader → core → spec.
 * O npm deixa qualquer pacote importar qualquer outro, então sem esta regra
 * a separação dependeria só de disciplina.
 */
const forbid = (folder, patterns, message) => ({
  files: [`${folder}/src/**/*.{ts,tsx}`],
  rules: { "no-restricted-imports": ["error", { patterns: [{ group: patterns, message }] }] },
});

// Os pacotes também rodam no navegador, onde os módulos do Node não existem.
const node = ["node:*"];

export default tseslint.config(
  { ignores: ["**/node_modules", "**/dist", "**/release", "saida", ".github"] },
  ...tseslint.configs.recommended,
  // `_nome` marca o que é descartado de propósito, como ao separar um campo do resto.
  { rules: { "@typescript-eslint/no-unused-vars": ["error", { varsIgnorePattern: "^_", argsIgnorePattern: "^_" }] } },
  forbid("packages/spec", [...node, "@xlsx-copilot/*", "exceljs"], "spec não depende de nenhum outro pacote do projeto."),
  forbid("packages/core", [...node, "@xlsx-copilot/writer", "exceljs", "zod"], "core só pode depender de spec."),
  forbid("packages/writer", [...node, "@xlsx-copilot/spec", "zod"], "writer só conhece o resultado compilado pelo core."),
  forbid("packages/reader", [...node, "@xlsx-copilot/spec", "@xlsx-copilot/writer", "exceljs", "zod"], "reader só pode depender de core."),
  forbid("apps/ide", [...node, "@xlsx-copilot/spec", "exceljs", "jszip", "zod"], "A IDE usa apenas core, reader e writer."),
  forbid("apps/api", ["@xlsx-copilot/spec", "exceljs", "zod"], "A API usa apenas core e writer."),
  { files: ["apps/ide/src/**/*.{ts,tsx}"], ...reactHooks.configs.flat.recommended },
);

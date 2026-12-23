import reactHooks from "eslint-plugin-react-hooks";
import tseslint from "typescript-eslint";

/**
 * Garante o sentido único das dependências: apps → writer e reader → core → spec. O zip fica ao lado do core, sem conhecê-lo.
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
  forbid("packages/zip", [...node, "@xlsx-copilot/*"], "zip não conhece planilhas nem outros pacotes."),
  forbid("packages/spec", [...node, "@xlsx-copilot/*"], "spec não depende de nenhum outro pacote do projeto."),
  forbid("packages/core", [...node, "@xlsx-copilot/writer", "@xlsx-copilot/reader", "@xlsx-copilot/converter", "@xlsx-copilot/zip"], "core só pode depender de spec."),
  forbid("packages/writer", [...node, "@xlsx-copilot/spec", "@xlsx-copilot/reader", "@xlsx-copilot/converter"], "writer só conhece o resultado compilado pelo core."),
  forbid("packages/reader", [...node, "@xlsx-copilot/spec", "@xlsx-copilot/writer", "@xlsx-copilot/converter"], "reader só pode depender de core e zip."),
  forbid("packages/converter", [...node, "@xlsx-copilot/spec", "@xlsx-copilot/zip"], "converter só junta reader, core e writer."),
  forbid("apps/ide", [...node, "@xlsx-copilot/spec", "@xlsx-copilot/zip"], "A IDE usa apenas core, reader, writer e converter."),
  forbid("apps/api", ["@xlsx-copilot/spec", "@xlsx-copilot/zip", "@xlsx-copilot/reader"], "A API usa apenas core, writer e converter."),
  { files: ["apps/ide/src/**/*.{ts,tsx}"], ...reactHooks.configs.flat.recommended },
);

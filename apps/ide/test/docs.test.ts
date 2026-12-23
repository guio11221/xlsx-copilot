import { readFileSync } from "node:fs";
import { FUNCTIONS, type FunctionName } from "@xlsx-copilot/core";
import { expect, it } from "vitest";
import { FUNCTION_GROUPS } from "../src/editing/function-groups.ts";

it("docs/funcoes.md tem as funções dos menus, com a mesma ajuda", () => {
  const page = readFileSync(new URL("../../../docs/funcoes.md", import.meta.url), "utf8");
  const row = (name: FunctionName) => `| \`${FUNCTIONS[name].portuguese}(${FUNCTIONS[name].usage})\` | \`${name}\` | ${FUNCTIONS[name].description} |`;
  const missing = Object.values(FUNCTION_GROUPS).flat().map(row).filter((line) => !page.includes(line));
  expect(missing).toEqual([]);
});

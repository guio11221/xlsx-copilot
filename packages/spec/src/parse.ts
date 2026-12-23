import type { Problem } from "./problem.ts";
import { workbookSchema, type WorkbookSpec } from "./schema.ts";
import { Checker } from "./shape.ts";

export type ParseResult = { ok: true; spec: WorkbookSpec } | { ok: false; problems: Problem[] };

/**
 * O formato do documento em JSON Schema, para editores e outras linguagens.
 * Descreve o que se pode enviar: campos com valor padrão são opcionais.
 * Cobre só a forma; as regras do `core` não cabem em um schema.
 */
export function workbookJsonSchema(): object {
  return { $schema: "https://json-schema.org/draft/2020-12/schema", ...workbookSchema.json };
}

/**
 * Confere a forma de um documento vindo de fora.
 * Nunca lança exceção: devolve todos os problemas encontrados.
 */
export function parseSpec(input: unknown): ParseResult {
  const checker = new Checker();
  const spec = workbookSchema.check(input, checker);
  return checker.problems.length === 0 ? { ok: true, spec } : { ok: false, problems: checker.problems };
}

import { z } from "zod";
import { formatPath, type PathSegment, type Problem } from "./problem.ts";
import { workbookSchema, type WorkbookSpec } from "./schema.ts";

export type ParseResult = { ok: true; spec: WorkbookSpec } | { ok: false; problems: Problem[] };

/**
 * O formato do documento em JSON Schema, para editores e outras linguagens.
 * Cobre só a forma; as regras do `core` não cabem em um schema.
 */
export function workbookJsonSchema(): object {
  // "input" descreve o que se pode enviar: campos com valor padrão são opcionais.
  return z.toJSONSchema(workbookSchema, { io: "input" });
}

// Passado em cada chamada, em vez de z.config(), para não mudar o idioma
// do Zod em toda a aplicação que usa este pacote.
const portuguese = z.locales.pt().localeError;

/**
 * Confere a forma de um documento vindo de fora.
 * Nunca lança exceção: devolve todos os problemas encontrados.
 */
export function parseSpec(input: unknown): ParseResult {
  const result = workbookSchema.safeParse(input, { error: portuguese });
  if (result.success) return { ok: true, spec: result.data };
  return { ok: false, problems: result.error.issues.flatMap(toProblems) };
}

function toProblems(issue: z.core.$ZodIssue): Problem[] {
  const path = issue.path as PathSegment[];
  // O Zod aponta para o objeto que contém o campo. Apontamos para o próprio
  // campo, para a IDE poder marcar o ponto exato.
  if (issue.code === "unrecognized_keys") {
    return issue.keys.map((name) => ({
      code: "SHAPE_UNKNOWN_FIELD",
      path: formatPath([...path, name]),
      message: `O campo "${name}" não existe aqui.`,
    }));
  }
  return [{ code: "SHAPE_INVALID", path: formatPath(path), message: issue.message }];
}

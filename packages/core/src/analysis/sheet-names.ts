import type { WorkbookSpec } from "@xlsx-copilot/spec";
import { EXCEL } from "../excel/limits.ts";
import { hasInvalidCharacter } from "../excel/text.ts";
import type { ProblemList } from "../problem-list.ts";

/** Confere os nomes das abas, que têm regras próprias no Excel. */
export function checkSheetNames(spec: WorkbookSpec, problems: ProblemList): void {
  const seen = new Set<string>();
  spec.sheets.forEach(({ name }, index) => {
    const path = ["sheets", index, "name"];
    const error = checkSheetName(name);
    if (error) problems.add("SHEET_NAME_INVALID", path, error);

    // Para o Excel, "Vendas" e "vendas" são o mesmo nome.
    const normalized = name.toLowerCase();
    if (seen.has(normalized)) problems.add("SHEET_NAME_DUPLICATED", path, `Já existe uma aba chamada "${name}".`);
    seen.add(normalized);
  });
}

/** Explica por que o Excel não aceita um nome de aba. `null` se aceitar. */
export function checkSheetName(name: string): string | null {
  if (name.trim() === "") return "A aba precisa de um nome.";
  if (name.length > EXCEL.maxSheetName) return `O nome da aba pode ter até ${EXCEL.maxSheetName} caracteres.`;
  if (/[:\\/?*[\]]/.test(name) || hasInvalidCharacter(name)) return "O nome da aba não pode conter : \\ / ? * [ ].";
  if (name.startsWith("'") || name.endsWith("'")) return "O nome da aba não pode começar nem terminar com apóstrofo.";
  // Reservado pelo Excel para o registro de alterações.
  if (name.toLowerCase() === "history") return 'O Excel não permite uma aba chamada "History".';
  return null;
}

/** Erros de cálculo, com os mesmos nomes que o Excel mostra na célula. */
export type ErrorCode = "#DIV/0!" | "#VALUE!" | "#NUM!" | "#NAME?" | "#REF!" | "#N/A";

export interface CellError {
  error: ErrorCode;
}

/** Valor de uma célula. `null` é uma célula vazia. */
export type CellValue = string | number | boolean | null | CellError;

export function isError(value: CellValue): value is CellError {
  return typeof value === "object" && value !== null;
}

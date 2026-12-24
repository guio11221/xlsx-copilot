import { formatPath, type PathSegment, type Problem } from "@xlsx-copilot/spec";

/** Códigos dos problemas de significado. Os de forma (`SHAPE_*`) vêm do pacote spec. */
export type ProblemCode =
  | "DOCUMENT_TOO_LARGE"
  | "SHEET_NAME_INVALID"
  | "SHEET_NAME_DUPLICATED"
  | "BLOCK_ID_DUPLICATED"
  | "BLOCK_POSITION_INVALID"
  | "BLOCK_UNKNOWN_REFERENCE"
  | "BLOCK_CIRCULAR_REFERENCE"
  | "BLOCK_OUT_OF_SHEET"
  | "BLOCK_OVERLAP"
  | "CELL_ADDRESS_INVALID"
  | "CELL_OVERLAP"
  | "CELL_CONTENT_CONFLICT"
  | "COLUMN_INVALID"
  | "ROW_INVALID"
  | "HIDDEN_INVALID"
  | "FILTER_INVALID"
  | "MERGE_INVALID"
  | "MERGE_OVERLAP"
  | "MERGE_HIDES_CONTENT"
  | "CHART_ID_DUPLICATED"
  | "CHART_POSITION_INVALID"
  | "CHART_RANGE_INVALID"
  | "CHART_UNKNOWN_SHEET"
  | "CHART_TOO_LARGE"
  | "RULE_INVALID"
  | "RULE_OVERLAP"
  | "TEXT_INVALID"
  | "COLUMN_KEY_DUPLICATED"
  | "ROW_UNKNOWN_COLUMN"
  | "ROW_FORMULA_COLUMN"
  | "VALUE_TYPE_MISMATCH"
  | "VALUE_DATE_INVALID"
  | "VALUE_PRECISION_LOSS"
  | "FORMAT_INVALID"
  | "FORMULA_SYNTAX"
  | "FORMULA_UNKNOWN_COLUMN"
  | "FORMULA_UNKNOWN_SHEET"
  | "FORMULA_CIRCULAR_REFERENCE"
  | "FORMULA_TOO_LONG"
  | "SUMMARY_TABLE_INVALID"
  | "SUMMARY_UNKNOWN_COLUMN"
  | "SUMMARY_TYPE_MISMATCH"
  | "SUMMARY_LABEL_NO_SPACE";

/**
 * Teto de problemas por documento. Uma coluna com o tipo errado em 100 mil
 * linhas geraria 100 mil erros iguais, inúteis para quem lê.
 */
export const MAX_PROBLEMS = 200;

/** Junta os problemas encontrados, para mostrar todos de uma vez. */
export class ProblemList {
  readonly items: Problem[] = [];
  /** Verdadeiro se houve mais problemas do que o teto. */
  truncated = false;

  add(code: ProblemCode, path: readonly PathSegment[], message: string): void {
    if (this.items.length >= MAX_PROBLEMS) {
      this.truncated = true;
      return;
    }
    this.items.push({ code, path: formatPath(path), message });
  }
}

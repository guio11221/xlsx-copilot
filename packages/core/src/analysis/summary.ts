import type { Block, PathSegment, SummaryBlock, TableBlock } from "@xlsx-copilot/spec";
import { momentParts } from "../excel/format-code.ts";
import { checkCellText } from "../excel/text.ts";
import type { ProblemList } from "../problem-list.ts";

/** Tabela e coluna que um resumo usa. */
export interface SummaryTarget {
  table: TableBlock;
  /** Índice da coluna em `table.columns`. */
  columnIndex: number;
}

/** Encontra o que o resumo calcula e confere se a conta faz sentido. */
export function resolveSummary(
  summary: SummaryBlock,
  blocks: ReadonlyMap<string, Block>,
  path: readonly PathSegment[],
  problems: ProblemList,
): SummaryTarget | null {
  const labelError = summary.label === undefined ? null : checkCellText(summary.label);
  if (labelError) problems.add("TEXT_INVALID", [...path, "label"], labelError);

  const tableId = summary.table ?? summary.below;
  const table = tableId === undefined ? undefined : blocks.get(tableId);
  if (table?.type !== "table") {
    problems.add(
      "SUMMARY_TABLE_INVALID",
      summary.table === undefined ? path : [...path, "table"],
      summary.table === undefined
        ? 'Informe em "table" qual tabela deve ser resumida.'
        : `Não existe uma tabela com o id "${summary.table}" nesta aba.`,
    );
    return null;
  }

  const columnIndex = table.columns.findIndex((column) => column.key === summary.column);
  const column = table.columns[columnIndex];
  if (!column) {
    const message = `A coluna "${summary.column}" não existe na tabela "${table.id}".`;
    problems.add("SUMMARY_UNKNOWN_COLUMN", [...path, "column"], message);
    return null;
  }

  // Fórmulas sem formato podem resultar em qualquer tipo, então são aceitas.
  const format = column.type === "formula" ? (column.format ?? { type: "number" }) : column.type === "text" || column.type === "boolean" ? undefined : column;
  // Horas se somam, mas de datas só há a primeira e a última.
  const hasDates = momentParts(format)?.date ?? false;
  const allowed = summary.fn === "count" || (format && !hasDates) || (hasDates && (summary.fn === "min" || summary.fn === "max"));
  if (!allowed) {
    const message = `"${summary.fn}" não se aplica à coluna "${column.key}", que é do tipo ${hasDates ? "date" : column.type}.`;
    problems.add("SUMMARY_TYPE_MISMATCH", [...path, "fn"], message);
  }
  return { table, columnIndex };
}

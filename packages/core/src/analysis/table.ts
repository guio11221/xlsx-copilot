import type { PathSegment, TableBlock } from "@xlsx-copilot/spec";
import { checkFormatCode } from "../excel/format-code.ts";
import { checkCellText } from "../excel/text.ts";
import { referencedColumns, type Expression } from "../formula/ast.ts";
import { parseFormula } from "../formula/parse.ts";
import { FormulaSyntaxError } from "../formula/tokenize.ts";
import type { ProblemList } from "../problem-list.ts";
import { checkValue } from "./values.ts";

/**
 * Fórmulas de uma tabela, por chave da coluna. A ordem do Map é a de cálculo:
 * cada fórmula vem depois das que ela usa. As que têm erro ficam de fora.
 */
export type TableFormulas = Map<string, Expression>;

/** Confere colunas, fórmulas e linhas de uma tabela. */
export function analyzeTable(table: TableBlock, path: readonly PathSegment[], problems: ProblemList): TableFormulas {
  const indexOf = new Map<string, number>();
  const formulas: TableFormulas = new Map();

  table.columns.forEach((column, index) => {
    const columnPath = [...path, "columns", index];
    if (indexOf.has(column.key)) {
      problems.add("COLUMN_KEY_DUPLICATED", [...columnPath, "key"], `A chave "${column.key}" já é usada por outra coluna.`);
    }
    indexOf.set(column.key, index);

    const headerError = checkCellText(column.header);
    if (headerError) problems.add("TEXT_INVALID", [...columnPath, "header"], headerError);

    const [format, formatPath] = column.type === "formula" ? [column.format, [...columnPath, "format"]] : [column, columnPath];
    const formatError = format?.type === "custom" ? checkFormatCode(format.code) : null;
    if (formatError) problems.add("FORMAT_INVALID", [...formatPath, "code"], formatError);

    if (column.type === "formula") {
      try {
        formulas.set(column.key, parseFormula(column.formula));
      } catch (error) {
        if (!(error instanceof FormulaSyntaxError)) throw error;
        problems.add("FORMULA_SYNTAX", [...columnPath, "formula"], error.message);
      }
    }
  });

  const formulaPath = (key: string) => [...path, "columns", indexOf.get(key) ?? 0, "formula"];
  for (const [key, expression] of formulas) {
    const unknown = [...referencedColumns(expression)].filter((used) => !indexOf.has(used));
    for (const used of unknown) {
      problems.add("FORMULA_UNKNOWN_COLUMN", formulaPath(key), `A coluna "${used}" não existe nesta tabela.`);
    }
    if (unknown.length > 0) formulas.delete(key);
  }

  checkRows(table, indexOf, path, problems);

  const { ordered, cycle } = sortByDependency(formulas);
  if (cycle) {
    const message = `Referência circular: ${[...cycle, cycle[0]].join(" → ")}.`;
    problems.add("FORMULA_CIRCULAR_REFERENCE", formulaPath(cycle[0]!), message);
  }
  return ordered;
}

function checkRows(
  table: TableBlock,
  indexOf: ReadonlyMap<string, number>,
  path: readonly PathSegment[],
  problems: ProblemList,
): void {
  table.rows.forEach((row, rowIndex) => {
    for (const [key, value] of Object.entries(row)) {
      const column = table.columns[indexOf.get(key) ?? -1];
      if (!column) {
        problems.add("ROW_UNKNOWN_COLUMN", [...path, "rows", rowIndex, key], `A coluna "${key}" não existe nesta tabela.`);
        continue;
      }
      const error = checkValue(column, value);
      if (error) problems.add(error.code, [...path, "rows", rowIndex, key], error.message);
    }
  });
}

/**
 * Ordena as fórmulas pela dependência entre elas. Se sobrar alguma que nunca
 * fica pronta para calcular, há um ciclo, e as chaves dele são devolvidas.
 */
function sortByDependency(formulas: TableFormulas): { ordered: TableFormulas; cycle: string[] | null } {
  const waitingFor = new Map<string, Set<string>>();
  const usedBy = new Map<string, string[]>();
  for (const [key, expression] of formulas) {
    // Só importam as dependências que também são fórmulas; o resto já tem valor.
    const dependencies = [...referencedColumns(expression)].filter((used) => formulas.has(used));
    waitingFor.set(key, new Set(dependencies));
    for (const used of dependencies) usedBy.set(used, [...(usedBy.get(used) ?? []), key]);
  }

  const ordered: TableFormulas = new Map();
  const ready = [...formulas.keys()].filter((key) => waitingFor.get(key)!.size === 0);
  for (let key = ready.pop(); key !== undefined; key = ready.pop()) {
    ordered.set(key, formulas.get(key)!);
    waitingFor.delete(key);
    for (const dependent of usedBy.get(key) ?? []) {
      const pending = waitingFor.get(dependent)!;
      pending.delete(key);
      if (pending.size === 0) ready.push(dependent);
    }
  }

  let current = waitingFor.keys().next().value;
  if (current === undefined) return { ordered, cycle: null };
  // Quem sobrou está em um ciclo ou depende de um. Seguindo as dependências,
  // a primeira chave que se repetir com certeza pertence ao ciclo.
  const trail: string[] = [];
  while (!trail.includes(current)) {
    trail.push(current);
    current = waitingFor.get(current)!.values().next().value!;
  }
  return { ordered, cycle: trail.slice(trail.indexOf(current)) };
}

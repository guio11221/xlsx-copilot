import type { Block, FreeCell, PathSegment, SheetSpec, WorkbookSpec } from "@xlsx-copilot/spec";
import { formatAddress, parseAddress, type Area, type Position } from "../excel/address.ts";
import { dateToSerial } from "../excel/dates.ts";
import { checkFormatCode } from "../excel/format-code.ts";
import { checkCellText } from "../excel/text.ts";
import type { Expression } from "../formula/ast.ts";
import { CellIndex } from "../formula/cell-index.ts";
import { parseFormula } from "../formula/parse.ts";
import { referencedRanges } from "../formula/references.ts";
import { printSheetPrefix } from "../formula/sheet-ref.ts";
import { FormulaSyntaxError } from "../formula/tokenize.ts";
import type { ProblemList } from "../problem-list.ts";
import type { Placement } from "./layout.ts";
import { losesPrecision, PRECISION_MESSAGE } from "./values.ts";

/** Uma célula livre entendida. */
export interface AnalyzedCell extends Position {
  /** Posição da aba no documento. */
  sheet: number;
  source: FreeCell;
  /** `null` se a fórmula tiver erro. Ausente em células sem fórmula. */
  expression?: Expression | null;
  /** A fórmula depende dela mesma, e por isso não pode ser calculada. */
  circular?: true;
}

/** Diz se a célula só define aparência. Uma assim pode ficar sobre um bloco. */
export function isStyleOnly({ value, formula, format }: FreeCell): boolean {
  return value === undefined && formula === undefined && format === undefined;
}

/** Encontra a posição de uma aba pelo nome citado em uma fórmula. */
export type SheetFinder = (name: string) => number | undefined;

export function createSheetFinder({ sheets }: WorkbookSpec): SheetFinder {
  const indexes = new Map<string, number>();
  // Com nomes repetidos, que já são um erro, vale a primeira aba.
  sheets.forEach(({ name }, index) => indexes.has(name.toLowerCase()) || indexes.set(name.toLowerCase(), index));
  return (name) => indexes.get(name.toLowerCase());
}

/** Confere as células livres de uma aba. As fórmulas vêm separadas, ainda fora de ordem. */
export function analyzeCells(
  sheet: SheetSpec,
  sheetIndex: number,
  placements: ReadonlyMap<Block, Placement>,
  sheetPath: readonly PathSegment[],
  findSheet: SheetFinder,
  problems: ProblemList,
): { cells: AnalyzedCell[]; formulas: AnalyzedCell[] } {
  const areas = [...placements.values()].flatMap((placement) => placement.areas);
  const ready: AnalyzedCell[] = [];
  const formulas: AnalyzedCell[] = [];

  for (const [address, source] of Object.entries(sheet.cells ?? {})) {
    const path = [...sheetPath, "cells", address];
    const position = parseAddress(address);
    // Só a forma "B2": aceitar "b2" permitiria duas células no mesmo lugar.
    if (!position || formatAddress(position) !== address) {
      problems.add("CELL_ADDRESS_INVALID", path, `"${address}" não é um endereço válido, como A1 ou B3.`);
      continue;
    }
    if (!isStyleOnly(source) && areas.some((area) => contains(area, position))) {
      problems.add("CELL_OVERLAP", path, `A célula ${address} fica por cima de um bloco.`);
      continue;
    }

    const formatError = source.format?.type === "custom" ? checkFormatCode(source.format.code) : null;
    if (formatError) problems.add("FORMAT_INVALID", [...path, "format", "code"], formatError);

    const cell: AnalyzedCell = { ...position, sheet: sheetIndex, source };
    if (source.formula === undefined) {
      checkFreeValue(source, path, problems);
      ready.push(cell);
      continue;
    }
    if (source.value !== undefined) {
      problems.add("CELL_CONTENT_CONFLICT", path, "Informe um valor ou uma fórmula, mas não os dois.");
    }
    try {
      cell.expression = parseFormula(source.formula, { references: "cell" });
      formulas.push(cell);
      const unknown = referencedRanges(cell.expression).find(({ sheet: name }) => name !== undefined && findSheet(name) === undefined);
      if (unknown) problems.add("FORMULA_UNKNOWN_SHEET", [...path, "formula"], `Não existe uma aba chamada "${unknown.sheet}".`);
    } catch (error) {
      if (!(error instanceof FormulaSyntaxError)) throw error;
      cell.expression = null;
      ready.push(cell);
      problems.add("FORMULA_SYNTAX", [...path, "formula"], error.message);
    }
  }
  return { cells: ready, formulas };
}

function checkFreeValue({ value, format }: FreeCell, path: readonly PathSegment[], problems: ProblemList): void {
  if (value === undefined) return;
  if (format?.type === "date" && (typeof value !== "string" || dateToSerial(value) === null)) {
    problems.add("VALUE_DATE_INVALID", path, `"${value}" não é uma data válida. Use AAAA-MM-DD, a partir de 1900.`);
  } else if (typeof value === "string") {
    const error = checkCellText(value);
    if (error) problems.add("TEXT_INVALID", path, error);
  } else if (typeof value === "number" && losesPrecision(value)) {
    problems.add("VALUE_PRECISION_LOSS", path, PRECISION_MESSAGE);
  }
}

/**
 * Ordena as fórmulas do documento para o cálculo: cada uma aparece depois das
 * que ela usa, mesmo em outra aba. As que fazem parte de um ciclo são marcadas.
 */
export function sortFormulas(cells: readonly AnalyzedCell[], spec: WorkbookSpec, findSheet: SheetFinder, problems: ProblemList): AnalyzedCell[] {
  const indexes = spec.sheets.map(() => new CellIndex<AnalyzedCell>());
  for (const cell of cells) indexes[cell.sheet]!.set(cell, cell);
  const indexOf = (sheet: number | undefined) => (sheet === undefined ? undefined : indexes[sheet]);

  const ordered: AnalyzedCell[] = [];
  const done = new Set<AnalyzedCell>();
  // Pilha própria: uma corrente longa, como um saldo acumulado, estouraria a do JavaScript.
  const stack: { cell: AnalyzedCell; uses: Iterator<AnalyzedCell> }[] = [];
  const open = new Set<AnalyzedCell>();
  const push = (cell: AnalyzedCell) => {
    stack.push({ cell, uses: dependencies(cell, (name) => indexOf(name === undefined ? cell.sheet : findSheet(name))) });
    open.add(cell);
  };

  for (const start of cells) {
    if (done.has(start)) continue;
    push(start);
    for (let top = stack.at(-1); top; top = stack.at(-1)) {
      const next = top.uses.next();
      if (next.done) {
        stack.pop();
        open.delete(top.cell);
        done.add(top.cell);
        ordered.push(top.cell);
      } else if (open.has(next.value)) {
        const cycle = stack.slice(stack.findIndex(({ cell }) => cell === next.value)).map(({ cell }) => cell);
        if (cycle.every((cell) => !cell.circular)) {
          const severalSheets = cycle.some(({ sheet }) => sheet !== cycle[0]!.sheet);
          const names = [...cycle, cycle[0]!].map((cell) => (severalSheets ? printSheetPrefix(spec.sheets[cell.sheet]!.name) : "") + formatAddress(cell));
          const shown = names.length > 8 ? [...names.slice(0, 7), "…"] : names;
          const path = ["sheets", cycle[0]!.sheet, "cells", formatAddress(cycle[0]!), "formula"];
          problems.add("FORMULA_CIRCULAR_REFERENCE", path, `Referência circular: ${shown.join(" → ")}.`);
        }
        for (const cell of cycle) cell.circular = true;
      } else if (!done.has(next.value)) {
        push(next.value);
      }
    }
  }
  return ordered;
}

function* dependencies(cell: AnalyzedCell, indexOf: (sheet: string | undefined) => CellIndex<AnalyzedCell> | undefined): Generator<AnalyzedCell, undefined> {
  for (const { from, to, sheet } of referencedRanges(cell.expression!, { onlyRead: true })) {
    for (const { value } of indexOf(sheet)?.within(from, to) ?? []) yield value;
  }
}

function contains(area: Area, { row, col }: Position): boolean {
  return row >= area.top && row <= area.bottom && col >= area.left && col <= area.right;
}

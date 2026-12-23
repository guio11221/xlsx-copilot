import { parseAddress } from "../excel/address.ts";
import { EXCEL } from "../excel/limits.ts";
import type { CellReference } from "./ast.ts";
import { printReference } from "./print.ts";
import { isSameSheet, printSheetPrefix, readSheetPrefix, SHEET_PREFIX } from "./sheet-ref.ts";

/** O que aconteceu com a planilha, do ponto de vista dos endereços. */
export type ReferenceChange =
  /** A fórmula foi copiada para outro lugar. Partes com `$` não mudam. */
  | { kind: "copy"; rows: number; cols: number }
  /** Células foram inseridas antes de `at`. `across` limita a outra direção. */
  | { kind: "insert"; axis: "row" | "col"; at: number; count: number; across?: { from: number; to: number } }
  | { kind: "delete"; axis: "row" | "col"; at: number; count: number; across?: { from: number; to: number } }
  /** Células foram recortadas e coladas, talvez em outra aba (`toSheet`). O que apontava para elas acompanha. */
  | { kind: "move"; area: { top: number; left: number; bottom: number; right: number }; rows: number; cols: number; toSheet?: string }
  /** Uma tabela ganhou linhas no fim. Intervalos com a coluna inteira crescem junto. */
  | { kind: "extend"; firstRow: number; lastRow: number; count: number; across: { from: number; to: number } };

/** Onde a mudança aconteceu e onde está a fórmula. */
export interface ChangePlace {
  changedSheet: string;
  formulaSheet: string;
}

const REFERENCES = new RegExp(
  // Os dois primeiros casos são textos e nomes de abas ainda sem o "!", que não têm endereços.
  String.raw`"(?:[^"]|"")*"|'(?:[^']|'')*'(?![!'])|(${SHEET_PREFIX})?(\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})(?::(\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}))?(?![\p{L}\d_.(!])`,
  "gu",
);

/**
 * Troca cada endereço ou intervalo de uma fórmula. Funciona também com ela incompleta.
 *
 * O texto devolvido por `replace` substitui o endereço junto com o prefixo da
 * aba, que vem em `sheet` como nome e como foi escrito.
 */
export function mapReferences(
  source: string,
  replace: (
    from: CellReference,
    to: CellReference | null,
    position: { start: number; end: number },
    sheet: { name: string; prefix: string } | null,
  ) => string,
): string {
  return source.replace(REFERENCES, (match, prefix: string | undefined, first: string | undefined, second: string | undefined, offset: number) => {
    // "ABC1" no meio de um nome maior não é um endereço.
    if (first === undefined || /[\p{L}\d_.$!\]]/u.test(source[offset - 1] ?? "")) return match;
    const from = read(first);
    const to = second === undefined ? null : read(second);
    if (!from || (second !== undefined && !to)) return match;
    const sheet = prefix === undefined ? null : { name: readSheetPrefix(prefix), prefix };
    return replace(from, to, { start: offset, end: offset + match.length }, sheet);
  });
}

/**
 * Atualiza os endereços de uma fórmula depois de uma mudança na planilha. Um
 * endereço que deixa de existir vira `#REF!`, como no Excel.
 *
 * @param place limita a mudança aos endereços da aba que mudou. Uma cópia não
 *   precisa dele, porque desloca todos.
 * @example adjustFormula("A1*$B$1", { kind: "copy", rows: 1, cols: 0 }) // "A2*$B$1"
 */
export function adjustFormula(source: string, change: ReferenceChange, place?: ChangePlace): string {
  return mapReferences(source, (from, to, { start, end }, sheet) => {
    if (place && !isSameSheet(sheet?.name ?? place.formulaSheet, place.changedSheet)) return source.slice(start, end);
    const range = to ? moveRange(from, to, change) : moveCell(from, change);
    if (!range) return "#REF!";
    const isMoved = range[0] !== from || range[1] !== (to ?? from);
    const prefix = change.kind === "move" && change.toSheet !== undefined && isMoved ? prefixFrom(place?.formulaSheet, change.toSheet) : (sheet?.prefix ?? "");
    return `${prefix}${printReference(range[0])}${to ? `:${printReference(range[1])}` : ""}`;
  });
}

/** Prepara uma fórmula para mudar de aba sem deixar de ler as células de onde estava. */
export function qualifyFormula(source: string, fromSheet: string): string {
  return mapReferences(source, (_from, _to, { start, end }, sheet) => (sheet ? "" : printSheetPrefix(fromSheet)) + source.slice(start, end));
}

/** Acompanha a troca do nome de uma aba. Com `to` nulo, a aba foi excluída, e o que a citava vira `#REF!`. */
export function renameSheetInFormula(source: string, from: string, to: string | null): string {
  return mapReferences(source, (_from, _to, { start, end }, sheet) => {
    if (!sheet || !isSameSheet(sheet.name, from)) return source.slice(start, end);
    return to === null ? "#REF!" : printSheetPrefix(to) + source.slice(start + sheet.prefix.length, end);
  });
}

function prefixFrom(formulaSheet: string | undefined, sheet: string): string {
  return formulaSheet !== undefined && isSameSheet(formulaSheet, sheet) ? "" : printSheetPrefix(sheet);
}

function moveCell(ref: CellReference, change: ReferenceChange): [CellReference, CellReference] | null {
  const moved = moveReference(ref, change);
  return moved && [moved, moved];
}

function read(text: string): CellReference | null {
  const position = parseAddress(text.replaceAll("$", ""));
  return position && { ...position, fixedCol: text.startsWith("$"), fixedRow: text.lastIndexOf("$") > 0 };
}

function moveReference(ref: CellReference, change: ReferenceChange): CellReference | null {
  if (change.kind === "copy") {
    const row = ref.fixedRow ? ref.row : ref.row + change.rows;
    const col = ref.fixedCol ? ref.col : ref.col + change.cols;
    return row < 1 || col < 1 || row > EXCEL.maxRows || col > EXCEL.maxColumns ? null : { ...ref, row, col };
  }
  if (change.kind === "move") {
    const { area, rows, cols } = change;
    const inside = ref.row >= area.top && ref.row <= area.bottom && ref.col >= area.left && ref.col <= area.right;
    return inside ? { ...ref, row: ref.row + rows, col: ref.col + cols } : ref;
  }
  if (change.kind === "extend") return ref;
  const { axis, at, count, across } = change;
  const other = ref[axis === "row" ? "col" : "row"];
  if (ref[axis] < at || (across && (other < across.from || other > across.to))) return ref;
  if (change.kind === "insert") {
    return { ...ref, [axis]: ref[axis] + count };
  }
  return ref[axis] < at + count ? null : { ...ref, [axis]: ref[axis] - count };
}

function moveRange(from: CellReference, to: CellReference, change: ReferenceChange): [CellReference, CellReference] | null {
  if (change.kind === "extend") {
    const { firstRow, lastRow, count, across } = change;
    const whole = from.row <= firstRow && to.row === lastRow && from.col >= across.from && to.col <= across.to;
    return [from, whole ? { ...to, row: to.row + count } : to];
  }
  if (change.kind === "move") {
    // Só acompanha se o intervalo inteiro foi movido, como no Excel.
    const start = moveReference(from, change)!;
    const end = moveReference(to, change)!;
    return start !== from && end !== to ? [start, end] : [from, to];
  }
  if (change.kind !== "delete") {
    const start = moveReference(from, change);
    const end = moveReference(to, change);
    return start && end && [start, end];
  }
  // Ao excluir parte de um intervalo ele encolhe; só some se for excluído inteiro.
  const { axis, at, count, across } = change;
  const side = axis === "row" ? "col" : "row";
  if (across && (from[side] < across.from || to[side] > across.to)) return [from, to];
  const last = at + count - 1;
  const start = from[axis] > last ? from[axis] - count : Math.min(from[axis], at);
  const end = to[axis] > last ? to[axis] - count : Math.min(to[axis], at - 1);
  return end < start ? null : [{ ...from, [axis]: start }, { ...to, [axis]: end }];
}

import { adjustFormula, parseAddress, parseRange, type Area, type Position } from "@xlsx-copilot/core";
import { expandWholeLines } from "./whole-lines.ts";
import { damaged } from "./read-error.ts";
import { decodeText } from "./text.ts";
import { isTrue, readXml } from "./xml.ts";

/** Uma célula como está no arquivo. */
export interface RawCell extends Position {
  /** Posição na lista de estilos. */
  styleIndex: number;
  /** Tipo do valor: `s` texto compartilhado, `str` e `inlineStr` texto, `b` lógico, `e` erro. */
  type: string;
  /** Ausente em uma célula vazia ou em uma fórmula sem resultado gravado. */
  value?: string;
  formula?: string;
  /** Fórmula que preenche várias células de uma vez. */
  isArray?: true;
}

export interface RawSheet {
  cells: RawCell[];
  columns: { from: number; to: number; width: number }[];
  /** Alturas escolhidas à mão, em pontos. As automáticas são refeitas pelo conteúdo. */
  rowHeights: Map<number, number>;
  merges: Area[];
  frozen: { rows: number; cols: number };
  /** Recursos encontrados que não temos, com a quantidade de cada um. */
  features: Map<string, number>;
}

/** Marcas que indicam um recurso. As demais são ignoradas. */
const FEATURES = new Set(["dataValidation", "conditionalFormatting", "autoFilter", "hyperlink"]);

/**
 * Lê o XML de uma aba, sem interpretar valores nem estilos.
 * @throws {ReadError} se a aba estiver cortada.
 */
export function readWorksheet(source: string): RawSheet {
  const sheet: RawSheet = { cells: [], columns: [], rowHeights: new Map(), merges: [], frozen: { rows: 0, cols: 0 }, features: new Map() };
  const shared = new Map<string, { formula: string; origin: Position }>();
  const count = (feature: string) => sheet.features.set(feature, (sheet.features.get(feature) ?? 0) + 1);
  let row = 0;
  let col = 0;
  let cell: RawCell | null = null;
  let formula: { type: string; index: string; ref: string } | null = null;
  /** Texto da marca aberta, ou `null` quando ela não interessa. */
  let text: string | null = null;
  let isComplete = false;
  /** Primeira célula mostrada na aba. O que vem antes dela não conta nos painéis. */
  let viewStart: Position = { row: 1, col: 1 };

  readXml(source, {
    open(name, attributes) {
      switch (name) {
        case "row": {
          const { r, hidden, ht, customHeight } = attributes();
          // O número da linha e o endereço são opcionais: sem eles, é a próxima.
          row = r ? Number(r) : row + 1;
          col = 0;
          if (isTrue(hidden)) count("hiddenLine");
          else if (ht && isTrue(customHeight)) sheet.rowHeights.set(row, Number(ht));
          break;
        }
        case "c": {
          const { r, s = "0", t = "n" } = attributes();
          const position = (r && parseAddress(r)) || { row, col: col + 1 };
          col = position.col;
          cell = { ...position, styleIndex: Number(s), type: t };
          break;
        }
        case "f": {
          const { t = "normal", si = "", ref = "" } = attributes();
          formula = { type: t, index: si, ref };
          text = "";
          break;
        }
        case "v":
        case "t":
          if (cell) text = "";
          break;
        case "col": {
          const { min, max, width, hidden } = attributes();
          if (isTrue(hidden)) count("hiddenLine");
          else if (width) sheet.columns.push({ from: Number(min), to: Number(max), width: Number(width) });
          break;
        }
        case "mergeCell": {
          const area = parseRange(attributes().ref ?? "");
          if (area) sheet.merges.push(area);
          break;
        }
        case "sheetView":
          viewStart = parseAddress(attributes().topLeftCell ?? "") ?? { row: 1, col: 1 };
          break;
        case "pane": {
          const { state, xSplit, ySplit } = attributes();
          // Sem "frozen", os números são a posição de uma divisão em pontos, e não linhas.
          if (!state?.startsWith("frozen")) break;
          const [rows, cols] = [Number(ySplit ?? 0), Number(xSplit ?? 0)];
          sheet.frozen = { rows: rows > 0 ? viewStart.row - 1 + rows : 0, cols: cols > 0 ? viewStart.col - 1 + cols : 0 };
          break;
        }
        default:
          if (FEATURES.has(name)) count(name);
      }
    },
    text(content) {
      if (text !== null) text += content;
    },
    close(name) {
      if (name === "worksheet") isComplete = true;
      if (name === "c" && cell) {
        sheet.cells.push(cell);
        cell = null;
      }
      if (!cell || text === null) return;
      if (name === "v") cell.value = text;
      // Um texto direto na célula pode vir em pedaços com letras diferentes.
      else if (name === "t") cell.value = (cell.value ?? "") + decodeText(text);
      else if (name === "f" && formula) readFormula(cell, text, formula, shared);
      else return;
      text = null;
    },
  });
  if (!isComplete) throw damaged();
  return sheet;
}

function readFormula(
  cell: RawCell,
  text: string,
  { type, index, ref }: { type: string; index: string; ref: string },
  shared: Map<string, { formula: string; origin: Position }>,
): void {
  // Antes de deslocar: "A:A" não tem linhas para o ajuste reconhecer.
  const formula = expandWholeLines(text);
  if (type === "dataTable" || (type === "array" && ref.includes(":"))) cell.isArray = true;
  if (type === "shared") {
    // Só a primeira célula traz a fórmula. As outras a repetem, deslocada.
    const origin = shared.get(index);
    if (text) shared.set(index, { formula, origin: { row: cell.row, col: cell.col } });
    else if (origin) {
      cell.formula = adjustFormula(origin.formula, { kind: "copy", rows: cell.row - origin.origin.row, cols: cell.col - origin.origin.col });
      return;
    }
  }
  if (formula || cell.isArray) cell.formula = formula;
}

import type { Position } from "@xlsx-copilot/core";
import { decodeRk, ERROR_CODES, type ByteReader } from "../binary/byte-reader.ts";
import { decodeFormula, sharedOrigin, type FormulaContext } from "../binary/formula.ts";
import { countFeature, emptySheet } from "../raw.ts";
import { damaged } from "../read-error.ts";
import { cleanText } from "../text.ts";
import type { RawCell, RawSheet } from "../worksheet.ts";
import { formulaParts, readRecords, wideText } from "./records.ts";

/** Registros que só indicam um recurso que ainda não trazemos. */
const FEATURES: Readonly<Record<number, string>> = { 64: "dataValidation", 461: "conditionalFormatting", 161: "autoFilter", 494: "hyperlink" };
const END_OF_SHEET = 130;

const keyOf = ({ row, col }: Position): string => `${row},${col}`;

/** Lê uma aba, sem interpretar valores nem estilos. */
export function readXlsbSheet(bytes: Uint8Array, context: FormulaContext): RawSheet {
  const sheet = emptySheet();
  /** Fórmulas repetidas em várias células, pela célula que as traz. */
  const shared = new Map<string, Uint8Array>();
  const arrays = new Map<string, { tokens: Uint8Array; isSingle: boolean }>();
  const pending: { cell: RawCell; tokens: Uint8Array; extra: ByteReader }[] = [];
  let row = 0;
  let last: RawCell | null = null;
  let viewStart = { row: 0, col: 0 };
  let isComplete = false;

  const add = (reader: ByteReader, type: string, read?: () => string): RawCell => {
    const col = reader.u32() + 1;
    // O byte de cima é uma marca, e não parte do número do estilo.
    const styleIndex = reader.u32() & 0xffffff;
    const cell: RawCell = { row, col, styleIndex, type };
    if (read) cell.value = read();
    sheet.cells.push(cell);
    return cell;
  };
  const addFormula = (reader: ByteReader, type: string, read: () => string): void => {
    last = add(reader, type, read);
    reader.skip(2);
    pending.push({ cell: last, ...formulaParts(reader) });
  };

  for (const { id, reader } of readRecords(bytes)) {
    if (id === END_OF_SHEET) {
      isComplete = true;
      break;
    }
    if (FEATURES[id]) countFeature(sheet, FEATURES[id]);
    const error = () => ERROR_CODES[reader.u8()] ?? "#VALUE!";
    const logical = () => String(reader.u8());
    const text = () => cleanText(wideText(reader));

    switch (id) {
      case 0: {
        row = reader.u32() + 1;
        reader.skip(4);
        const height = reader.u16();
        reader.skip(1);
        const flags = reader.u8();
        if (flags & 0x10) sheet.hiddenRows.add(row);
        if (flags & 0x20) sheet.rowHeights.set(row, height / 20);
        break;
      }
      case 1:
        add(reader, "n");
        break;
      case 2:
        add(reader, "n", () => String(decodeRk(reader.u32())));
        break;
      case 3:
        add(reader, "e", error);
        break;
      case 4:
        add(reader, "b", logical);
        break;
      case 5:
        add(reader, "n", () => String(reader.f64()));
        break;
      case 6:
        add(reader, "str", text);
        break;
      case 7:
        add(reader, "s", () => String(reader.u32()));
        break;
      case 62:
        add(reader, "str", () => {
          reader.skip(1);
          return text();
        });
        break;
      case 8:
        addFormula(reader, "str", text);
        break;
      case 9:
        addFormula(reader, "n", () => String(reader.f64()));
        break;
      case 10:
        addFormula(reader, "b", logical);
        break;
      case 11:
        addFormula(reader, "e", error);
        break;
      case 427:
        if (!last) throw damaged();
        reader.skip(16);
        shared.set(keyOf(last), formulaParts(reader).tokens);
        break;
      case 426: {
        if (!last) throw damaged();
        const isSingle = reader.u32() === reader.u32() && reader.u32() === reader.u32();
        reader.skip(1);
        arrays.set(keyOf(last), { isSingle, tokens: formulaParts(reader).tokens });
        break;
      }
      case 60: {
        const [from, to, width] = [reader.u32(), reader.u32(), reader.u32()];
        reader.skip(4);
        if (reader.u16() & 1) sheet.hiddenColumns.push({ from: from + 1, to: to + 1 });
        if (width > 0) sheet.columns.push({ from: from + 1, to: to + 1, width: width / 256 });
        break;
      }
      case 176: {
        const [top, bottom, left, right] = [reader.u32(), reader.u32(), reader.u32(), reader.u32()];
        sheet.merges.push({ top: top + 1, bottom: bottom + 1, left: left + 1, right: right + 1 });
        break;
      }
      case 137:
        reader.skip(6);
        viewStart = { row: reader.u32(), col: reader.u32() };
        break;
      case 151: {
        const [cols, rows] = [reader.f64(), reader.f64()];
        reader.skip(12);
        // Sem congelar, os números são a posição de uma divisão, e não linhas.
        if (reader.u8() & 1) sheet.frozen = { rows: rows > 0 ? viewStart.row + rows : 0, cols: cols > 0 ? viewStart.col + cols : 0 };
        break;
      }
    }
  }
  if (!isComplete) throw damaged();

  for (const { cell, tokens, extra } of pending) {
    const origin = sharedOrigin(tokens);
    const key = origin ? keyOf({ row: origin.u32() + 1, col: extra.u32() + 1 }) : "";
    const array = arrays.get(key);
    const formula = array && !array.isSingle ? null : decodeFormula(array?.tokens ?? shared.get(key) ?? tokens, cell, context);
    if (formula === null) cell.isArray = true;
    cell.formula = formula ?? "";
  }
  return sheet;
}

import type { Position } from "@xlsx-copilot/core";
import { ByteReader, decodeRk, ERROR_CODES } from "../binary/byte-reader.ts";
import { decodeFormula, sharedOrigin, type FormulaContext } from "../binary/formula.ts";
import { countFeature, emptySheet } from "../raw.ts";
import { damaged } from "../read-error.ts";
import { cleanText } from "../text.ts";
import type { RawCell, RawSheet } from "../worksheet.ts";
import { readRecords, TextReader } from "./records.ts";

/** Registros que só indicam um recurso que ainda não trazemos. */
const FEATURES: Readonly<Record<number, string>> = { 0x01be: "dataValidation", 0x01b0: "conditionalFormatting", 0x9d: "autoFilter", 0x01b8: "hyperlink", 0x1c: "comment" };
const CHART = 0x20;
/** Tipos de objeto que são figuras. Os outros são comentários, gráficos e botões de filtro. */
const PICTURES = new Set([1, 2, 3, 4, 6, 8, 9, 0x1e]);

const keyOf = ({ row, col }: Position): string => `${row},${col}`;

/** Lê uma aba, sem interpretar valores nem estilos. */
export function readXlsSheet(bytes: Uint8Array, start: number, context: FormulaContext): RawSheet {
  const sheet = emptySheet();
  /** Fórmulas repetidas em várias células, pela célula que as traz. */
  const shared = new Map<string, Uint8Array>();
  const arrays = new Map<string, { tokens: Uint8Array; isSingle: boolean }>();
  const pending: { cell: RawCell; tokens: Uint8Array }[] = [];
  let last: RawCell | null = null;
  let isFrozen = false;
  let viewStart = { row: 0, col: 0 };
  /** Um gráfico fica dentro da aba, com começo e fim próprios. */
  let depth = 0;

  const add = (row: number, col: number, styleIndex: number, type = "n", value?: string): RawCell => {
    const cell: RawCell = { row: row + 1, col: col + 1, styleIndex, type, ...(value !== undefined && { value }) };
    sheet.cells.push(cell);
    return cell;
  };

  for (const record of readRecords(bytes, start)) {
    const { id, data } = record;
    const reader = new ByteReader(data);
    if (id === 0x0809) {
      reader.skip(2);
      if (depth > 0 && reader.u16() === CHART) countFeature(sheet, "chartBinary");
      depth++;
      continue;
    }
    if (id === 0x0a) {
      depth--;
      if (depth === 0) break;
    }
    if (depth !== 1) continue;
    if (FEATURES[id]) countFeature(sheet, FEATURES[id]);

    switch (id) {
      case 0x0208: {
        const row = reader.u16();
        reader.skip(4);
        const height = reader.u16();
        reader.skip(4);
        const flags = reader.u16();
        if (flags & 0x20) sheet.hiddenRows.add(row + 1);
        if (flags & 0x40) sheet.rowHeights.set(row + 1, (height & 0x7fff) / 20);
        break;
      }
      case 0x7d: {
        const [from, to, width] = [reader.u16(), reader.u16(), reader.u16()];
        reader.skip(2);
        if (reader.u16() & 1) sheet.hiddenColumns.push({ from: from + 1, to: to + 1 });
        if (width > 0) sheet.columns.push({ from: from + 1, to: to + 1, width: width / 256 });
        break;
      }
      case 0x0201:
        add(reader.u16(), reader.u16(), reader.u16());
        break;
      case 0xbe: {
        const [row, first] = [reader.u16(), reader.u16()];
        for (let col = first; reader.remaining >= 4; col++) add(row, col, reader.u16());
        break;
      }
      case 0x0203:
        add(reader.u16(), reader.u16(), reader.u16(), "n", String(reader.f64()));
        break;
      case 0x027e:
        add(reader.u16(), reader.u16(), reader.u16(), "n", String(decodeRk(reader.u32())));
        break;
      case 0xbd: {
        const [row, first] = [reader.u16(), reader.u16()];
        for (let col = first; reader.remaining >= 8; col++) add(row, col, reader.u16(), "n", String(decodeRk(reader.u32())));
        break;
      }
      case 0xfd:
        add(reader.u16(), reader.u16(), reader.u16(), "s", String(reader.u32()));
        break;
      // Texto na própria célula, gravado por programas mais simples.
      case 0x0204:
      case 0xd6:
        add(reader.u16(), reader.u16(), reader.u16(), "str", cleanText(new TextReader({ ...record, data: data.subarray(6) }).text().text));
        break;
      case 0x0205: {
        const [row, col, style, value] = [reader.u16(), reader.u16(), reader.u16(), reader.u8()];
        if (reader.u8()) add(row, col, style, "e", ERROR_CODES[value] ?? "#VALUE!");
        else add(row, col, style, "b", String(value));
        break;
      }
      case 0x06: {
        last = add(reader.u16(), reader.u16(), reader.u16());
        readResult(reader.bytes(8), last);
        reader.skip(6);
        pending.push({ cell: last, tokens: reader.bytes(reader.u16()) });
        break;
      }
      case 0x0207:
        if (last?.type === "str") last.value = cleanText(new TextReader(record).text().text);
        break;
      case 0x04bc:
        if (!last) throw damaged();
        reader.skip(8);
        shared.set(keyOf(last), reader.bytes(reader.u16()));
        break;
      case 0x0221: {
        if (!last) throw damaged();
        const isSingle = reader.u16() === reader.u16() && reader.u8() === reader.u8();
        reader.skip(6);
        arrays.set(keyOf(last), { isSingle, tokens: reader.bytes(reader.u16()) });
        break;
      }
      case 0xe5: {
        const count = reader.u16();
        for (let index = 0; index < count; index++) {
          const [top, bottom, left, right] = [reader.u16(), reader.u16(), reader.u16(), reader.u16()];
          sheet.merges.push({ top: top + 1, bottom: bottom + 1, left: left + 1, right: right + 1 });
        }
        break;
      }
      case 0x023e:
        isFrozen = (reader.u16() & 8) !== 0;
        viewStart = { row: reader.u16(), col: reader.u16() };
        break;
      case 0x41: {
        // Sem congelar, os números são a posição de uma divisão, e não linhas.
        if (!isFrozen) break;
        const [cols, rows] = [reader.u16(), reader.u16()];
        sheet.frozen = { rows: rows > 0 ? viewStart.row + rows : 0, cols: cols > 0 ? viewStart.col + cols : 0 };
        break;
      }
      case 0xb0:
        countFeature(sheet, "pivot");
        break;
      case 0x5d:
        reader.skip(4);
        if (PICTURES.has(reader.u16())) countFeature(sheet, "image");
        break;
    }
  }
  if (depth !== 0) throw damaged();

  // Só no fim: a célula pode apontar para uma fórmula que vem depois dela.
  for (const { cell, tokens } of pending) {
    const origin = sharedOrigin(tokens);
    const key = origin ? keyOf({ row: origin.u16() + 1, col: origin.u16() + 1 }) : "";
    const array = arrays.get(key);
    const formula = array && !array.isSingle ? null : decodeFormula(array?.tokens ?? shared.get(key) ?? tokens, cell, context);
    if (formula === null) cell.isArray = true;
    cell.formula = formula ?? "";
  }
  return sheet;
}

/** O resultado gravado: um número, ou uma marca para os outros tipos. */
function readResult(result: Uint8Array, cell: RawCell): void {
  if (result[6] !== 0xff || result[7] !== 0xff) {
    cell.value = String(new ByteReader(result).f64());
    return;
  }
  const value = result[2]!;
  switch (result[0]) {
    case 0:
      // O texto vem no registro seguinte.
      cell.type = "str";
      break;
    case 1:
      cell.type = "b";
      cell.value = String(value);
      break;
    case 2:
      cell.type = "e";
      cell.value = ERROR_CODES[value] ?? "#VALUE!";
      break;
    case 3:
      cell.type = "str";
      cell.value = "";
      break;
  }
}

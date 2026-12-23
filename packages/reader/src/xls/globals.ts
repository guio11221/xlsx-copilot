import type { CellStyle } from "@xlsx-copilot/core";
import { ByteReader } from "../binary/byte-reader.ts";
import { toFontStyle } from "../binary/font.ts";
import { decodeFormula, prefixOf, type FormulaContext, type FormulaFormat } from "../binary/formula.ts";
import { readNumberFormat } from "../number-format.ts";
import { toReadStyle, type DefinedName } from "../raw.ts";
import { ReadError } from "../read-error.ts";
import { readColor, readTheme, type ReadStyle } from "../styles.ts";
import { cleanText } from "../text.ts";
import { readRecords, shortText, TextReader, type XlsRecord } from "./records.ts";

/** Fórmulas do .xls: planilhas de 65.536 linhas por 256 colunas. */
export const XLS_FORMULAS: FormulaFormat = { rows: 65_536, columns: 256, row: (reader) => reader.u16(), text: shortText };

interface SheetEntry {
  name: string;
  position: number;
  kind: "cells" | "chart" | "other";
  isHidden: boolean;
}

/** O que vale para todas as abas. */
export interface Globals {
  sheets: SheetEntry[];
  uses1904: boolean;
  styles: ReadStyle[];
  texts: string[];
  formatted: Set<number>;
  names: DefinedName[];
  hasPivot: boolean;
  formulas: FormulaContext;
}

/** Uma origem de dados citada pelas fórmulas: este arquivo, outro ou um suplemento. */
interface Source {
  kind: "own" | "addIn" | "other";
  names: string[];
}

interface RawXf {
  font: number;
  format: number;
  data: Uint8Array;
}

const VERSION_97 = 0x0600;
const FRAMES = ["left", "right", "top", "bottom"] as const;

/** Lê a primeira parte do arquivo, que lista as abas, os estilos e os textos. */
export function readGlobals(bytes: Uint8Array): Globals {
  const sheets: SheetEntry[] = [];
  const fonts: { data: Uint8Array }[] = [];
  const formats = new Map<number, string>();
  const looks: RawXf[] = [];
  const colors = new Map<number, StyleColors>();
  const palette = new Map<number, string>();
  const sources: Source[] = [];
  const links: { source: number; first: number; last: number }[] = [];
  const names: { name: string; tokens: Uint8Array; sheet: number; isBuiltIn: boolean }[] = [];
  const texts: string[] = [];
  const formatted = new Set<number>();
  let uses1904 = false;
  let hasPivot = false;

  let isFirst = true;
  for (const record of readRecords(bytes)) {
    const reader = new ByteReader(record.data);
    if (isFirst) {
      if (record.id !== 0x0809 || reader.u16() !== VERSION_97) throw new ReadError("O arquivo é de uma versão do Excel anterior à 97. Abra-o no Excel e salve uma cópia como .xlsx.");
      isFirst = false;
      continue;
    }
    if (record.id === 0x0a) break;
    switch (record.id) {
      case 0x2f:
        throw new ReadError("O arquivo está protegido por senha. No Excel, salve uma cópia sem senha.");
      case 0x22:
        uses1904 = reader.u16() === 1;
        break;
      case 0x85: {
        const position = reader.u32();
        const isHidden = (reader.u8() & 3) !== 0;
        const type = reader.u8();
        sheets.push({ position, isHidden, kind: type === 0 ? "cells" : type === 2 ? "chart" : "other", name: shortText(reader) });
        break;
      }
      case 0xfc:
        readTexts(record, texts, formatted);
        break;
      case 0x31:
        fonts.push(record);
        break;
      case 0x041e:
        formats.set(reader.u16(), new TextReader({ ...record, data: record.data.subarray(2) }).text().text);
        break;
      case 0xe0:
        looks.push({ font: reader.u16(), format: reader.u16(), data: record.data });
        break;
      case 0x087d:
        readStyleColors(reader, colors);
        break;
      case 0x92: {
        const count = reader.u16();
        for (let index = 0; index < count; index++) palette.set(index + 8, hex(reader.bytes(4)));
        break;
      }
      case 0x01ae: {
        reader.skip(2);
        const mark = reader.u16();
        sources.push({ kind: mark === 0x0401 ? "own" : mark === 0x3a01 ? "addIn" : "other", names: [] });
        break;
      }
      case 0x23:
        reader.skip(6);
        sources.at(-1)?.names.push(shortText(reader));
        break;
      case 0x17: {
        const count = reader.u16();
        for (let index = 0; index < count; index++) links.push({ source: reader.u16(), first: reader.u16(), last: reader.u16() });
        break;
      }
      case 0x18: {
        const flags = reader.u16();
        reader.skip(1);
        const nameLength = reader.u8();
        const formulaLength = reader.u16();
        reader.skip(2);
        const sheet = reader.u16() - 1;
        reader.skip(4);
        const name = reader.text(nameLength, (reader.u8() & 1) !== 0);
        names.push({ name, sheet, isBuiltIn: (flags & 0x20) !== 0, tokens: reader.bytes(formulaLength) });
        break;
      }
      case 0xd5:
        hasPivot = true;
        break;
    }
  }

  const sheetNames = sheets.map(({ name }) => name);
  const formulas: FormulaContext = {
    format: XLS_FORMULAS,
    sheetPrefix(index) {
      const link = links[index];
      return link && sources[link.source]?.kind === "own" ? prefixOf(sheetNames, link.first, link.last) : null;
    },
    name: (index) => names[index - 1]?.name ?? null,
    externalName(link, index) {
      const source = sources[links[link]?.source ?? -1];
      if (source?.kind === "own") return names[index - 1]?.name ?? null;
      return source?.kind === "addIn" ? (source.names[index - 1] ?? null) : null;
    },
  };

  const color = (index: number): string | undefined => palette.get(index) ?? (index < 64 ? readColor({ indexed: String(index) }, []) : undefined);
  const fontOf = (index: number, own: string | undefined): CellStyle | undefined => {
    // O número 4 nunca é usado. Da quinta letra em diante, a contagem pula um.
    const record = fonts[index > 4 ? index - 1 : index];
    return record && readFont(record.data, color, own);
  };
  return {
    sheets,
    uses1904,
    texts,
    formatted,
    hasPivot,
    formulas,
    styles: looks.map((look, index) => readLook(look, colors.get(index), fontOf, color, formats)),
    names: names.flatMap(({ name, tokens, sheet, isBuiltIn }) => {
      const formula = isBuiltIn || tokens.length === 0 ? null : decodeFormula(tokens, { row: 1, col: 1 }, formulas);
      return formula === null ? [] : [{ name, formula, ...(sheet >= 0 && { sheet: sheetNames[sheet] ?? "" }) }];
    }),
  };
}

function readTexts(record: XlsRecord, texts: string[], formatted: Set<number>): void {
  const reader = new TextReader(record);
  reader.u32();
  const count = reader.u32();
  for (let index = 0; index < count; index++) {
    const { text, isFormatted } = reader.text();
    if (isFormatted) formatted.add(index);
    texts.push(cleanText(text));
  }
}

function readFont(data: Uint8Array, color: (index: number) => string | undefined, own: string | undefined): CellStyle {
  const reader = new ByteReader(data);
  const height = reader.u16();
  const flags = reader.u16();
  const colorIndex = reader.u16();
  const weight = reader.u16();
  reader.skip(2);
  const underline = reader.u8();
  reader.skip(3);
  return toFontStyle({ height, flags, weight, underline, name: shortText(reader), color: own ?? color(colorIndex) });
}

function readLook(
  { font, format, data }: RawXf,
  own: StyleColors | undefined,
  fontOf: (index: number, own: string | undefined) => CellStyle | undefined,
  color: (index: number) => string | undefined,
  formats: ReadonlyMap<number, string>,
): ReadStyle {
  const reader = new ByteReader(data);
  reader.skip(6);
  const alignment = reader.u8();
  reader.skip(3);
  const [sides, others, fills] = [reader.u32(), reader.u32(), reader.u16()];
  const isSolid = others >>> 26 === 1;
  const lineColors = [(sides >>> 16) & 0x7f, (sides >>> 23) & 0x7f, others & 0x7f, (others >>> 7) & 0x7f];
  return toReadStyle({
    font: fontOf(font, own?.text),
    fill: isSolid ? (own?.fill ?? color(fills & 0x7f)) : undefined,
    borders: FRAMES.map((side, index) => ({ side, line: (sides >>> (index * 4)) & 0xf, color: color(lineColors[index]!) })),
    horizontal: alignment & 7,
    vertical: (alignment >> 4) & 7,
    wrap: (alignment & 8) !== 0,
    number: readNumberFormat(format, formats),
  });
}

/** Cores exatas, gravadas pelo Excel 2007 em diante ao lado das 56 da paleta antiga. */
interface StyleColors {
  text?: string | undefined;
  fill?: string | undefined;
}

function readStyleColors(reader: ByteReader, colors: Map<number, StyleColors>): void {
  reader.skip(14);
  const index = reader.u16();
  reader.skip(2);
  const count = reader.u16();
  const found: StyleColors = {};
  for (let read = 0; read < count; read++) {
    const type = reader.u16();
    const part = new ByteReader(reader.bytes(reader.u16() - 4));
    if (type === 0x04) found.fill = readFullColor(part);
    if (type === 0x0d) found.text = readFullColor(part);
  }
  colors.set(index, found);
}

function readFullColor(reader: ByteReader): string | undefined {
  const type = reader.u16();
  const tint = String(reader.i16() / 32_767);
  if (type === 2) return hex(reader.bytes(4));
  return type === 3 ? readColor({ theme: String(reader.u32()), tint }, readTheme(null)) : undefined;
}

const hex = (rgb: Uint8Array): string => `#${[...rgb.subarray(0, 3)].map((channel) => channel.toString(16).padStart(2, "0")).join("").toUpperCase()}`;

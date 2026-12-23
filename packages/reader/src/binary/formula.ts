import { columnLetter, EXCEL, printSheetPrefix, type Position } from "@xlsx-copilot/core";
import { ByteReader, ERROR_CODES } from "./byte-reader.ts";
import { FILE_FUNCTIONS, NAMED_FUNCTION } from "./functions.ts";

/** O que muda entre o .xls e o .xlsb. No resto, as fórmulas são iguais. */
export interface FormulaFormat {
  rows: number;
  columns: number;
  /** Lê o número de uma linha. */
  row(reader: ByteReader): number;
  /** Lê um texto entre aspas. */
  text(reader: ByteReader): string;
}

export interface FormulaContext {
  format: FormulaFormat;
  /** Prefixo da aba citada, como `Vendas!`. `null` se for de outro arquivo, de várias abas ou excluída. */
  sheetPrefix(index: number): string | null;
  /** Um nome definido, pela posição no arquivo. */
  name(index: number): string | null;
  /** Um nome de outra pasta de trabalho ou de um suplemento. */
  externalName(sheetIndex: number, index: number): string | null;
}

/** Não há como escrever a fórmula como texto. A célula fica com o resultado gravado. */
class UnsupportedFormula extends Error {}

const BINARY: Readonly<Record<number, string>> = {
  0x03: "+", 0x04: "-", 0x05: "*", 0x06: "/", 0x07: "^", 0x08: "&", 0x09: "<", 0x0a: "<=", 0x0b: "=", 0x0c: ">=", 0x0d: ">", 0x0e: "<>", 0x0f: " ", 0x10: ",", 0x11: ":",
};
const RELATIVE_COLUMN = 0x4000;
const RELATIVE_ROW = 0x8000;

/**
 * Escreve como texto uma fórmula binária. Nela, cada parte vem depois dos seus
 * operandos: `1 2 +`. Os parênteses que alguém digitou também são gravados, então
 * não é preciso descobrir onde colocá-los.
 *
 * @param cell célula da fórmula, de onde se contam os endereços relativos de uma fórmula repetida
 * @returns `null` se a fórmula usar algo sem equivalente em texto
 */
export function decodeFormula(tokens: Uint8Array, cell: Position, context: FormulaContext): string | null {
  try {
    return new Decoder(tokens, cell, context).decode();
  } catch (error) {
    if (error instanceof UnsupportedFormula) return null;
    throw error;
  }
}

/** Célula em que está a fórmula repetida, se esta só apontar para ela. */
export function sharedOrigin(tokens: Uint8Array): ByteReader | null {
  if (tokens[0] !== 0x01) return null;
  const reader = new ByteReader(tokens);
  reader.skip(1);
  return reader;
}

class Decoder {
  readonly #reader: ByteReader;
  readonly #cell: Position;
  readonly #context: FormulaContext;
  readonly #stack: string[] = [];

  constructor(tokens: Uint8Array, cell: Position, context: FormulaContext) {
    this.#reader = new ByteReader(tokens);
    this.#cell = cell;
    this.#context = context;
  }

  decode(): string {
    while (this.#reader.remaining > 0) this.#token(this.#reader.u8());
    const [formula, ...rest] = this.#stack;
    if (formula === undefined || rest.length > 0) throw new UnsupportedFormula();
    return formula;
  }

  #token(code: number): void {
    const reader = this.#reader;
    const symbol = BINARY[code];
    if (symbol !== undefined) {
      const right = this.#pop();
      return void this.#stack.push(`${this.#pop()}${symbol}${right}`);
    }
    // Operandos vêm em três variações, para o Excel saber se quer o endereço ou o valor.
    switch (code < 0x20 ? code : (code & 0x1f) | 0x20) {
      case 0x12: return this.#push(`+${this.#pop()}`);
      case 0x13: return this.#push(`-${this.#pop()}`);
      case 0x14: return this.#push(`${this.#pop()}%`);
      case 0x15: return this.#push(`(${this.#pop()})`);
      case 0x16: return this.#push("");
      case 0x17: return this.#push(`"${this.#context.format.text(reader).replaceAll('"', '""')}"`);
      case 0x19: return this.#attribute();
      case 0x1c: return this.#push(ERROR_CODES[reader.u8()] ?? "#VALUE!");
      case 0x1d: return this.#push(reader.u8() ? "TRUE" : "FALSE");
      case 0x1e: return this.#push(String(reader.u16()));
      case 0x1f: return this.#push(printNumber(reader.f64()));
      case 0x21: {
        const { name, args } = FILE_FUNCTIONS.get(reader.u16()) ?? {};
        if (name === undefined || args === undefined) throw new UnsupportedFormula();
        return this.#call(name, args);
      }
      case 0x22: {
        const count = reader.u8() & 0x7f;
        const id = reader.u16() & 0x7fff;
        if (id !== NAMED_FUNCTION) return this.#call(FILE_FUNCTIONS.get(id)?.name, count);
        const args = this.#popMany(count);
        const name = args.shift();
        return this.#push(`${/^[\p{L}_][\p{L}\d_.]*$/u.test(name ?? "") ? name : this.#fail()}(${args.join(",")})`);
      }
      case 0x23: return this.#push(this.#context.name(reader.u32()) ?? this.#fail());
      case 0x24: return this.#push(this.#reference(false));
      case 0x25: return this.#push(this.#area(false));
      // Resultado guardado de uma união ou interseção. O que interessa são as partes, que vêm em seguida.
      case 0x26: case 0x27: case 0x28: return reader.skip(6);
      case 0x29: return reader.skip(2);
      case 0x2a: this.#reference(false); return this.#push("#REF!");
      case 0x2b: this.#area(false); return this.#push("#REF!");
      case 0x2c: return this.#push(this.#reference(true));
      case 0x2d: return this.#push(this.#area(true));
      case 0x39: {
        const sheet = reader.u16();
        return this.#push(this.#context.externalName(sheet, reader.u32()) ?? this.#fail());
      }
      case 0x3a: return this.#push(`${this.#sheet()}${this.#reference(false)}`);
      case 0x3b: return this.#push(`${this.#sheet()}${this.#area(false)}`);
      case 0x3c: reader.skip(2); this.#reference(false); return this.#push("#REF!");
      case 0x3d: reader.skip(2); this.#area(false); return this.#push("#REF!");
      default: this.#fail();
    }
  }

  /** Marcas para o cálculo e para os espaços digitados. Só a soma rápida é parte da fórmula. */
  #attribute(): void {
    const kind = this.#reader.u8();
    const data = this.#reader.u16();
    if (kind & 0x04) this.#reader.skip((data + 1) * 2);
    if (kind & 0x10) this.#call("SUM", 1);
  }

  #reference(isOffset: boolean): string {
    const row = this.#context.format.row(this.#reader);
    return this.#address(row, this.#reader.u16(), isOffset);
  }

  #area(isOffset: boolean): string {
    const { format } = this.#context;
    const [top, bottom] = [format.row(this.#reader), format.row(this.#reader)];
    const [left, right] = [this.#reader.u16(), this.#reader.u16()];
    // Colunas inteiras vão até o fim da planilha nova, que é maior que a antiga.
    if (!isOffset && top === 0 && bottom === format.rows - 1) return `${this.#column(left, false)}$1:${this.#column(right, false)}$${EXCEL.maxRows}`;
    if (!isOffset && (left & 0x3fff) === 0 && (right & 0x3fff) === format.columns - 1) {
      return `$A${this.#row(top, left, false)}:$${columnLetter(EXCEL.maxColumns)}${this.#row(bottom, right, false)}`;
    }
    return `${this.#address(top, left, isOffset)}:${this.#address(bottom, right, isOffset)}`;
  }

  #address(row: number, column: number, isOffset: boolean): string {
    return `${this.#column(column, isOffset)}${this.#row(row, column, isOffset)}`;
  }

  /** Em uma fórmula repetida, o relativo é a distância até a célula, e dá a volta na borda da planilha. */
  #column(packed: number, isOffset: boolean): string {
    const isRelative = (packed & RELATIVE_COLUMN) !== 0;
    const { columns } = this.#context.format;
    const index = isOffset && isRelative ? (this.#cell.col - 1 + (packed & 0x3fff)) % columns : packed & 0x3fff;
    return `${isRelative ? "" : "$"}${columnLetter(index + 1)}`;
  }

  #row(row: number, packedColumn: number, isOffset: boolean): string {
    const isRelative = (packedColumn & RELATIVE_ROW) !== 0;
    const index = isOffset && isRelative ? (this.#cell.row - 1 + row) % this.#context.format.rows : row;
    return `${isRelative ? "" : "$"}${index + 1}`;
  }

  #sheet(): string {
    return this.#context.sheetPrefix(this.#reader.u16()) ?? this.#fail();
  }

  #call(name: string | undefined, count: number): void {
    const args = this.#popMany(count);
    this.#push(`${name ?? this.#fail()}(${args.join(",")})`);
  }

  #push(text: string): void {
    this.#stack.push(text);
  }

  #pop(): string {
    return this.#stack.pop() ?? this.#fail();
  }

  #popMany(count: number): string[] {
    if (this.#stack.length < count) this.#fail();
    return count === 0 ? [] : this.#stack.splice(-count);
  }

  #fail(): never {
    throw new UnsupportedFormula();
  }
}

/** Sem a letra `e` minúscula nem o ponto solto, que as fórmulas não aceitam. */
const printNumber = (value: number): string => String(value).replace("e", "E");

/** Monta o prefixo de uma aba a partir das posições gravadas, que vêm em par para somar várias de uma vez. */
export function prefixOf(sheetNames: readonly string[], first: number, last: number): string | null {
  const name = first === last ? sheetNames[first] : undefined;
  return name === undefined ? null : printSheetPrefix(name);
}

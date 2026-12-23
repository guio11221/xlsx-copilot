import { ByteReader } from "../binary/byte-reader.ts";
import { damaged } from "../read-error.ts";

const CONTINUE = 0x3c;

/** Um registro do arquivo: um número, que diz o que ele é, e o conteúdo. */
export interface XlsRecord {
  id: number;
  data: Uint8Array;
  /** O resto do conteúdo, quando ele passa do tamanho máximo de um registro. */
  continued: Uint8Array[];
}

/** Percorre os registros a partir de uma posição. Quem chama decide onde parar. */
export function* readRecords(bytes: Uint8Array, start = 0): Generator<XlsRecord> {
  const reader = new ByteReader(bytes);
  reader.skip(start);
  let current: XlsRecord | null = null;
  // O fim do arquivo costuma ser completado com zeros.
  while (reader.remaining >= 4) {
    const id = reader.u16();
    const data = reader.bytes(reader.u16());
    if (id === CONTINUE && current) current.continued.push(data);
    else {
      if (current) yield current;
      current = { id, data, continued: [] };
    }
  }
  if (current) yield current;
}

/** Lê textos que podem atravessar de um registro para o seguinte. */
export class TextReader {
  readonly #parts: Uint8Array[];
  #reader: ByteReader;

  constructor({ data, continued }: XlsRecord) {
    this.#parts = [...continued];
    this.#reader = new ByteReader(data);
  }

  u32(): number {
    return this.#here().u32();
  }

  /** @returns o texto e se só uma parte dele tem formatação própria */
  text(): { text: string; isFormatted: boolean } {
    const length = this.#here().u16();
    const flags = this.#reader.u8();
    const runs = flags & 0x08 ? this.#reader.u16() : 0;
    const extra = flags & 0x04 ? this.#reader.u32() : 0;
    let isWide = (flags & 1) !== 0;
    let text = "";
    while (text.length < length) {
      if (this.#reader.remaining === 0) {
        this.#next();
        // Ao continuar, o texto pode trocar de um para dois bytes por letra.
        isWide = (this.#reader.u8() & 1) !== 0;
      }
      const available = isWide ? this.#reader.remaining >> 1 : this.#reader.remaining;
      if (available === 0) throw damaged();
      text += this.#reader.text(Math.min(available, length - text.length), isWide);
    }
    this.#skip(runs * 4 + extra);
    return { text, isFormatted: runs > 0 };
  }

  #skip(length: number): void {
    let left = length;
    while (left > 0) {
      const step = Math.min(left, this.#here().remaining);
      this.#reader.skip(step);
      left -= step;
    }
  }

  #here(): ByteReader {
    while (this.#reader.remaining === 0) this.#next();
    return this.#reader;
  }

  #next(): void {
    const part = this.#parts.shift();
    if (!part) throw damaged();
    this.#reader = new ByteReader(part);
  }
}

/** Texto curto, com o tamanho em um byte. */
export function shortText(reader: ByteReader): string {
  const length = reader.u8();
  return reader.text(length, (reader.u8() & 1) !== 0);
}

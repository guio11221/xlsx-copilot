import { damaged } from "../read-error.ts";

/**
 * Lê números e textos de um trecho binário, avançando a cada leitura. Passar do
 * fim é sinal de arquivo danificado, e nunca devolve lixo.
 */
export class ByteReader {
  readonly #bytes: Uint8Array;
  readonly #view: DataView;
  position = 0;

  constructor(bytes: Uint8Array) {
    this.#bytes = bytes;
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get remaining(): number {
    return this.#bytes.length - this.position;
  }

  u8(): number {
    return this.#view.getUint8(this.#take(1));
  }
  u16(): number {
    return this.#view.getUint16(this.#take(2), true);
  }
  i16(): number {
    return this.#view.getInt16(this.#take(2), true);
  }
  u32(): number {
    return this.#view.getUint32(this.#take(4), true);
  }
  f64(): number {
    return this.#view.getFloat64(this.#take(8), true);
  }
  bytes(length: number): Uint8Array {
    const start = this.#take(length);
    return this.#bytes.subarray(start, start + length);
  }
  skip(length: number): void {
    this.#take(length);
  }

  /** Texto com um ou dois bytes por letra. Com um, são as primeiras 256 letras do Unicode. */
  text(length: number, isWide: boolean): string {
    const bytes = this.bytes(isWide ? length * 2 : length);
    return (isWide ? UTF16 : LATIN1).decode(bytes);
  }

  #take(length: number): number {
    const start = this.position;
    if (length < 0 || start + length > this.#bytes.length) throw damaged();
    this.position = start + length;
    return start;
  }
}

const UTF16 = new TextDecoder("utf-16le", { ignoreBOM: true });
/** O `latin1` do navegador é o do Windows, que difere entre 0x80 e 0x9F. Letras nessa faixa quase não existem nestes arquivos. */
const LATIN1 = new TextDecoder("latin1");

/** Número em 4 bytes: inteiro ou a metade alta de um decimal, talvez multiplicado por 100. */
export function decodeRk(raw: number): number {
  const isInteger = (raw & 2) !== 0;
  let value: number;
  if (isInteger) value = raw >> 2;
  else {
    const view = new DataView(new ArrayBuffer(8));
    view.setUint32(0, (raw & 0xfffffffc) >>> 0);
    value = view.getFloat64(0);
  }
  return (raw & 1) !== 0 ? value / 100 : value;
}

export const ERROR_CODES: Readonly<Record<number, string>> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A" };

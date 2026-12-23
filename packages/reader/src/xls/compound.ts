import { ByteReader } from "../binary/byte-reader.ts";
import { damaged } from "../read-error.ts";

/*
 * O formato antigo do Office é um pequeno sistema de arquivos: setores
 * encadeados por uma tabela (FAT), com pastas e arquivos dentro.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
/** Daqui para cima, o número marca fim de cadeia, setor livre ou setor da própria tabela. */
const FIRST_SPECIAL = 0xfffffffa;
const NONE = 0xffffffff;
const HEADER_SIZE = 512;
const ENTRY_SIZE = 128;
const FOLDER = 1;
const FILE = 2;

export const isCompoundFile = (bytes: Uint8Array): boolean => SIGNATURE.every((byte, index) => bytes[index] === byte);

interface Entry {
  name: string;
  type: number;
  left: number;
  right: number;
  child: number;
  start: number;
  size: number;
}

export class CompoundFile {
  readonly #bytes: Uint8Array;
  readonly #sectorSize: number;
  readonly #fat: number[];
  readonly #miniFat: number[];
  readonly #miniCutoff: number;
  readonly #miniStream: Uint8Array;
  /** O que há na pasta principal, pelo nome em minúsculas. */
  readonly #root = new Map<string, Entry>();

  /** @throws {ReadError} se o arquivo estiver cortado ou com cadeias em círculo. */
  constructor(bytes: Uint8Array) {
    this.#bytes = bytes;
    const header = new ByteReader(bytes);
    header.skip(30);
    const [sectorShift, miniShift] = [header.u16(), header.u16()];
    // Só existem setores de 512 e de 4096 bytes, com os pequenos de 64.
    if ((sectorShift !== 9 && sectorShift !== 12) || miniShift !== 6) throw damaged();
    this.#sectorSize = 1 << sectorShift;
    header.skip(10);
    const fatCount = header.u32();
    const firstDirectory = header.u32();
    header.skip(4);
    this.#miniCutoff = header.u32();
    const firstMiniFat = header.u32();
    header.skip(4);
    let nextList = header.u32();
    header.skip(4);

    // Os primeiros 109 setores da tabela são citados no cabeçalho, e o resto em setores à parte.
    const fatSectors = Array.from({ length: 109 }, () => header.u32());
    for (let guard = 0; nextList < FIRST_SPECIAL && guard <= fatCount; guard++) {
      const numbers = toNumbers(this.#sector(nextList));
      nextList = numbers.pop()!;
      fatSectors.push(...numbers);
    }
    this.#fat = fatSectors.filter((sector) => sector < FIRST_SPECIAL).flatMap((sector) => toNumbers(this.#sector(sector)));
    this.#miniFat = firstMiniFat < FIRST_SPECIAL ? toNumbers(this.#chain(firstMiniFat)) : [];

    const entries = readEntries(this.#chain(firstDirectory));
    const root = entries[0];
    if (!root) throw damaged();
    this.#miniStream = root.start < FIRST_SPECIAL ? this.#chain(root.start) : new Uint8Array();
    this.#listFolder(entries, root.child);
  }

  /** Conteúdo de um arquivo da pasta principal, ou `null` se ele não existir. */
  file(name: string): Uint8Array | null {
    const entry = this.#root.get(name.toLowerCase());
    if (entry?.type !== FILE) return null;
    const content = entry.size < this.#miniCutoff ? this.#smallChain(entry.start) : this.#chain(entry.start);
    if (content.length < entry.size) throw damaged();
    return content.subarray(0, entry.size);
  }

  hasFolder(name: string): boolean {
    return this.#root.get(name.toLowerCase())?.type === FOLDER;
  }

  /** Os itens de uma pasta formam uma árvore de busca. Outras pastas, como a de um objeto inserido, ficam de fora. */
  #listFolder(entries: readonly Entry[], first: number): void {
    const pending = [first];
    const seen = new Set<number>();
    while (pending.length > 0) {
      const index = pending.pop()!;
      const entry = entries[index];
      if (index === NONE || !entry || seen.has(index)) continue;
      seen.add(index);
      this.#root.set(entry.name.toLowerCase(), entry);
      pending.push(entry.left, entry.right);
    }
  }

  #sector(index: number): Uint8Array {
    const start = Math.max(HEADER_SIZE, this.#sectorSize) + index * this.#sectorSize;
    const sector = this.#bytes.subarray(start, start + this.#sectorSize);
    if (sector.length === 0) throw damaged();
    // Alguns programas não completam o último setor do arquivo.
    if (sector.length === this.#sectorSize) return sector;
    const padded = new Uint8Array(this.#sectorSize);
    padded.set(sector);
    return padded;
  }

  #chain(first: number): Uint8Array {
    return join(follow(first, this.#fat).map((index) => this.#sector(index)));
  }

  #smallChain(first: number): Uint8Array {
    return join(follow(first, this.#miniFat).map((index) => this.#miniStream.subarray(index * 64, index * 64 + 64)));
  }
}

function follow(first: number, table: readonly number[]): number[] {
  const chain: number[] = [];
  for (let index = first; index < FIRST_SPECIAL; index = table[index]!) {
    // Uma cadeia maior que a tabela anda em círculo.
    if (index >= table.length || chain.length > table.length) throw damaged();
    chain.push(index);
  }
  return chain;
}

function readEntries(directory: Uint8Array): Entry[] {
  const entries: Entry[] = [];
  for (let start = 0; start + ENTRY_SIZE <= directory.length; start += ENTRY_SIZE) {
    const reader = new ByteReader(directory.subarray(start, start + ENTRY_SIZE));
    const name = reader.text(32, true);
    const nameLength = Math.min(Math.max(reader.u16() / 2 - 1, 0), 31);
    const type = reader.u8();
    reader.skip(1);
    const [left, right, child] = [reader.u32(), reader.u32(), reader.u32()];
    reader.skip(36);
    entries.push({ name: name.slice(0, nameLength), type, left, right, child, start: reader.u32(), size: reader.u32() });
  }
  return entries;
}

function toNumbers(bytes: Uint8Array): number[] {
  const reader = new ByteReader(bytes);
  return Array.from({ length: bytes.length >> 2 }, () => reader.u32());
}

function join(parts: readonly Uint8Array[]): Uint8Array {
  const whole = new Uint8Array(parts.reduce((total, { length }) => total + length, 0));
  let position = 0;
  for (const part of parts) {
    whole.set(part, position);
    position += part.length;
  }
  return whole;
}

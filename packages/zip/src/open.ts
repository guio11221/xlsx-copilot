import { crc32 } from "./crc32.ts";
import {
  CENTRAL_HEADER, CENTRAL_SIZE, DEFLATED, END, END_64, END_64_LOCATOR, END_64_LOCATOR_SIZE, END_SIZE, LOCAL_HEADER, LOCAL_SIZE, OVERFLOW_16, OVERFLOW_32, STORED,
} from "./format.ts";

/** O arquivo não é um ZIP, ou está danificado. */
export class ZipError extends Error {}

/** Um arquivo guardado no ZIP. Só é descomprimido quando alguém pede. */
export interface ZipEntry {
  path: string;
  /** Tamanho aberto, que o ZIP declara. A leitura para se ele for mentira. */
  size: number;
  /** A soma de conferência do conteúdo, que muda se ele mudar. */
  crc: number;
  /** @throws {ZipError} */
  bytes(): Promise<Uint8Array<ArrayBuffer>>;
  /** O conteúdo em UTF-8. @throws {ZipError} */
  text(): Promise<string>;
}

/**
 * Lista o que há em um ZIP, sem abrir nada ainda.
 *
 * Só o índice, que fica no fim, é confiável: o cabeçalho antes de cada arquivo
 * pode vir sem os tamanhos, quando quem gravou ainda não os sabia.
 *
 * @throws {ZipError}
 */
export function openZip(file: Uint8Array): ZipEntry[] {
  const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
  try {
    const { count, start, shift } = findCentral(view);
    const entries: ZipEntry[] = [];
    let at = start;
    for (let index = 0; index < count; index++) {
      if (view.getUint32(at, true) !== CENTRAL_HEADER) throw new ZipError("O índice do arquivo está danificado.");
      const nameLength = view.getUint16(at + 28, true);
      const extraLength = view.getUint16(at + 30, true);
      const nameStart = at + CENTRAL_SIZE;
      const next = nameStart + nameLength + extraLength + view.getUint16(at + 32, true);
      if (next > view.byteLength) throw new ZipError("O arquivo está cortado.");
      const path = new TextDecoder().decode(file.subarray(nameStart, nameStart + nameLength));
      const place = readPlace(view, at, nameStart + nameLength, extraLength);
      // Uma pasta é só um nome terminado em barra.
      if (!path.endsWith("/")) entries.push(createEntry(file, view, path, { ...place, offset: place.offset + shift }));
      at = next;
    }
    return entries;
  } catch (error) {
    // Um endereço absurdo faz o DataView reclamar de leitura fora do arquivo.
    throw error instanceof RangeError ? new ZipError("O arquivo está danificado.") : error;
  }
}

interface Place {
  flags: number;
  method: number;
  crc: number;
  compressedSize: number;
  size: number;
  offset: number;
}

/** Procura o índice a partir do fim. Depois dele só pode haver um comentário. */
function findCentral(view: DataView): { count: number; start: number; shift: number } {
  const last = view.byteLength - END_SIZE;
  for (let at = last; at >= Math.max(last - OVERFLOW_16, 0); at--) {
    if (view.getUint32(at, true) !== END) continue;
    let count = view.getUint16(at + 10, true);
    let size = view.getUint32(at + 12, true);
    let offset = view.getUint32(at + 16, true);
    let end = at;
    if (count === OVERFLOW_16 || size === OVERFLOW_32 || offset === OVERFLOW_32) {
      const locator = at - END_64_LOCATOR_SIZE;
      if (locator >= 0 && view.getUint32(locator, true) === END_64_LOCATOR) {
        end = readUint64(view, locator + 8);
        if (view.getUint32(end, true) !== END_64) throw new ZipError("O índice do arquivo está danificado.");
        count = readUint64(view, end + 32);
        size = readUint64(view, end + 40);
        offset = readUint64(view, end + 48);
      }
    }
    if (count === 0 || (offset + 4 <= at && view.getUint32(offset, true) === CENTRAL_HEADER)) return { count, start: offset, shift: 0 };
    // Com algo colado antes do ZIP, todos os endereços ficam deslocados.
    const start = end - size;
    if (start < 0 || start < offset) throw new ZipError("O índice do arquivo está danificado.");
    return { count, start, shift: start - offset };
  }
  throw new ZipError("O arquivo não é um ZIP.");
}

function readPlace(view: DataView, at: number, extra: number, extraLength: number): Place {
  const place: Place = {
    flags: view.getUint16(at + 8, true),
    method: view.getUint16(at + 10, true),
    crc: view.getUint32(at + 16, true),
    compressedSize: view.getUint32(at + 20, true),
    size: view.getUint32(at + 24, true),
    offset: view.getUint32(at + 42, true),
  };
  // O campo extra 1 traz, nesta ordem, só os números que não couberam em 32 bits.
  for (let field = extra; field + 4 <= extra + extraLength; field += 4 + view.getUint16(field + 2, true)) {
    if (view.getUint16(field, true) !== 1) continue;
    let value = field + 4;
    for (const name of ["size", "compressedSize", "offset"] as const) {
      if (place[name] !== OVERFLOW_32) continue;
      place[name] = readUint64(view, value);
      value += 8;
    }
  }
  return place;
}

function createEntry(file: Uint8Array, view: DataView, path: string, { flags, method, crc, compressedSize, size, offset }: Place): ZipEntry {
  const bytes = async (): Promise<Uint8Array<ArrayBuffer>> => {
    if (flags & 1) throw new ZipError("O arquivo está protegido por senha.");
    if (offset + LOCAL_SIZE > view.byteLength || view.getUint32(offset, true) !== LOCAL_HEADER) throw new ZipError("O arquivo está danificado.");
    // O campo extra daqui pode ter outro tamanho que o do índice.
    const start = offset + LOCAL_SIZE + view.getUint16(offset + 26, true) + view.getUint16(offset + 28, true);
    if (start + compressedSize > view.byteLength) throw new ZipError("O arquivo está cortado.");
    const data = file.slice(start, start + compressedSize);
    const content = method === STORED ? data : method === DEFLATED ? await inflate(data, size) : null;
    if (!content) throw new ZipError("O arquivo usa uma compressão desconhecida.");
    if (content.length !== size || crc32(content) !== crc) throw new ZipError("O arquivo está danificado.");
    return content;
  };
  return { path, size, crc, bytes, text: async () => new TextDecoder().decode(await bytes()) };
}

/** Descomprime até o tamanho declarado. Parar ali impede que um arquivo pequeno encha a memória. */
async function inflate(data: Uint8Array<ArrayBuffer>, size: number): Promise<Uint8Array<ArrayBuffer>> {
  const chunks: Uint8Array[] = [];
  let length = 0;
  const reader = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
  try {
    for (let read = await reader.read(); !read.done; read = await reader.read()) {
      length += read.value.length;
      if (length > size) {
        void reader.cancel().catch(() => undefined);
        throw new ZipError("O arquivo está danificado.");
      }
      chunks.push(read.value);
    }
  } catch (error) {
    throw error instanceof ZipError ? error : new ZipError("O arquivo está danificado.", { cause: error });
  }
  // Só agora: o tamanho declarado pode ser enorme, e o conteúdo, não.
  const content = new Uint8Array(length);
  let at = 0;
  for (const chunk of chunks) {
    content.set(chunk, at);
    at += chunk.length;
  }
  return content;
}

/** Um número que não caiba com exatidão está muito além do fim de qualquer arquivo. */
function readUint64(view: DataView, at: number): number {
  return view.getUint32(at, true) + view.getUint32(at + 4, true) * 2 ** 32;
}

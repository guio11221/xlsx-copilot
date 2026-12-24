import { crc32 } from "./crc32.ts";
import { CENTRAL_HEADER, CENTRAL_SIZE, DEFLATED, END, END_SIZE, LOCAL_HEADER, LOCAL_SIZE, OVERFLOW_16, OVERFLOW_32 } from "./format.ts";

/** Um arquivo a gravar. */
export interface ZipSource {
  path: string;
  /** Em pedaços, o texto nunca fica inteiro na memória. Uma função recebe o que já foi gravado antes dele. */
  content: string | Iterable<string> | Uint8Array<ArrayBuffer> | ((before: readonly WrittenFile[]) => string);
}

/** Um arquivo que já entrou no ZIP. */
export interface WrittenFile {
  path: string;
  size: number;
  crc: number;
}

/** A versão 2.0 do formato, a primeira com DEFLATE e pastas. */
const VERSION = 20;
/** Marca que o nome está em UTF-8. */
const UTF8 = 0x0800;
/** 1º de janeiro de 1980, a menor data do formato. Fixa, para o mesmo documento gerar sempre o mesmo arquivo. */
const DATE = 0x0021;
/** Juntar os pedaços pequenos antes de comprimir evita milhares de idas e voltas. */
const CHUNK = 128 * 1024;

/** Monta um ZIP na memória, com os arquivos na ordem recebida. */
export async function createZip(files: Iterable<ZipSource>): Promise<Uint8Array<ArrayBuffer>> {
  const parts: Uint8Array<ArrayBuffer>[] = [];
  const central: Uint8Array<ArrayBuffer>[] = [];
  const written: WrittenFile[] = [];
  let offset = 0;

  for (const { path, content } of files) {
    const name = new TextEncoder().encode(path);
    const { data, size, crc, compressedSize } = await compress(typeof content === "function" ? content(written) : content);
    written.push({ path, size, crc });
    // Este trecho é igual no começo do arquivo e no índice.
    const common = record(26, (view) => {
      view.setUint16(0, VERSION, true);
      view.setUint16(2, UTF8, true);
      view.setUint16(4, DEFLATED, true);
      view.setUint16(8, DATE, true);
      view.setUint32(10, crc, true);
      view.setUint32(14, compressedSize, true);
      view.setUint32(18, size, true);
      view.setUint16(22, name.length, true);
    });

    const local = record(LOCAL_SIZE, (view, bytes) => {
      view.setUint32(0, LOCAL_HEADER, true);
      bytes.set(common, 4);
    });
    const entry = record(CENTRAL_SIZE, (view, bytes) => {
      view.setUint32(0, CENTRAL_HEADER, true);
      view.setUint16(4, VERSION, true);
      bytes.set(common, 6);
      view.setUint32(42, offset, true);
    });
    parts.push(local, name, ...data);
    central.push(entry, name);
    offset += LOCAL_SIZE + name.length + compressedSize;
    // Acima disso seria preciso o ZIP64, que nenhuma planilha nossa chega perto de usar.
    if (size >= OVERFLOW_32 || offset >= OVERFLOW_32) throw new RangeError("O arquivo passou de 4 GB.");
  }

  const centralSize = sizeOf(central);
  const count = central.length / 2;
  if (count >= OVERFLOW_16) throw new RangeError("O arquivo tem partes demais.");
  const end = record(END_SIZE, (view) => {
    view.setUint32(0, END, true);
    view.setUint16(8, count, true);
    view.setUint16(10, count, true);
    view.setUint32(12, centralSize, true);
    view.setUint32(16, offset, true);
  });
  return join([...parts, ...central, end]);
}

/** Comprime aos poucos, medindo e conferindo o conteúdo no caminho. */
async function compress(content: Exclude<ZipSource["content"], (...args: never[]) => string>) {
  const chunks = content instanceof Uint8Array ? [content].values() : encode(typeof content === "string" ? [content] : content);
  let size = 0;
  let crc = 0;
  const source = new ReadableStream<Uint8Array<ArrayBuffer>>({
    pull(controller) {
      const { value, done } = chunks.next();
      if (done) return controller.close();
      size += value.length;
      crc = crc32(value, crc);
      controller.enqueue(value);
    },
  });
  const data: Uint8Array<ArrayBuffer>[] = [];
  const reader = source.pipeThrough(new CompressionStream("deflate-raw")).getReader();
  for (let read = await reader.read(); !read.done; read = await reader.read()) data.push(read.value);
  return { data, size, crc, compressedSize: sizeOf(data) };
}

function* encode(texts: Iterable<string>): Generator<Uint8Array<ArrayBuffer>, undefined> {
  const encoder = new TextEncoder();
  let pending = "";
  for (const text of texts) {
    pending += text;
    if (pending.length < CHUNK) continue;
    yield encoder.encode(pending);
    pending = "";
  }
  if (pending) yield encoder.encode(pending);
}

function record(size: number, fill: (view: DataView, bytes: Uint8Array) => void): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(size);
  fill(new DataView(bytes.buffer), bytes);
  return bytes;
}

const sizeOf = (parts: readonly Uint8Array[]): number => parts.reduce((total, { length }) => total + length, 0);

function join(parts: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(sizeOf(parts));
  let at = 0;
  for (const part of parts) {
    bytes.set(part, at);
    at += part.length;
  }
  return bytes;
}

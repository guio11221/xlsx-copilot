import { ByteReader } from "../binary/byte-reader.ts";

/** Um registro de uma parte binária do .xlsb. */
export interface XlsbRecord {
  id: number;
  reader: ByteReader;
}

/** Percorre os registros de uma parte. O número e o tamanho ocupam só os bytes de que precisam. */
export function* readRecords(bytes: Uint8Array): Generator<XlsbRecord> {
  const reader = new ByteReader(bytes);
  while (reader.remaining > 0) {
    const id = variable(reader, 2);
    yield { id, reader: new ByteReader(reader.bytes(variable(reader, 4))) };
  }
}

/** Sete bits por byte. O oitavo diz se há mais um. */
function variable(reader: ByteReader, maxBytes: number): number {
  let value = 0;
  for (let index = 0; index < maxBytes; index++) {
    const byte = reader.u8();
    value |= (byte & 0x7f) << (index * 7);
    if (byte < 0x80) break;
  }
  return value;
}

/** Texto com o tamanho na frente. */
export function wideText(reader: ByteReader): string {
  const length = reader.u32();
  // Este tamanho quer dizer "nenhum texto", que é diferente de um texto vazio.
  return length === 0xffffffff ? "" : reader.text(length, true);
}

/** A parte de uma fórmula que interessa. O que vem depois são valores de listas e o endereço das repetidas. */
export function formulaParts(reader: ByteReader): { tokens: Uint8Array; extra: ByteReader } {
  const tokens = reader.bytes(reader.u32());
  return { tokens, extra: new ByteReader(reader.bytes(reader.u32())) };
}

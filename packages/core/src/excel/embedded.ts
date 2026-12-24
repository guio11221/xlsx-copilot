import { parseSpec, type WorkbookSpec } from "@xlsx-copilot/spec";

/**
 * O documento que vai escondido dentro do .xlsx que o aplicativo salva.
 *
 * O Excel não tem como guardar os nossos blocos, então as tabelas, os totais e
 * os tipos das colunas voltariam como células comuns. Um `customXml` é o lugar
 * que o formato reserva para isto: o Excel o ignora e o conserva.
 */
export const EMBEDDED_PATH = "customXml/item1.xml";

/** Uma parte do .xlsx, com o que basta para saber se ela mudou. */
export interface PartRecord {
  path: string;
  size: number;
  crc: number;
}

const NAMESPACE = "urn:xlsx-copilot:documento:1";
const SHAPE = new RegExp(`<documento xmlns="${NAMESPACE}" partes="([^"]*)">([^<]*)</documento>\\s*$`);

/**
 * Resume o resto do arquivo. Se outro programa mudar qualquer célula, o resumo
 * deixa de bater, e o documento guardado, que ficou velho, não é usado.
 */
const fingerprint = (parts: readonly PartRecord[]): string =>
  parts.map(({ path, size, crc }) => `${path.toLowerCase()}:${size}:${crc.toString(16)}`).sort().join("|").replace(/[&<>"]/g, "_");

/** @param parts todas as outras partes do arquivo */
export function embedDocument(spec: WorkbookSpec, parts: readonly PartRecord[]): string {
  // Dentro de um JSON, estes caracteres só aparecem em textos, e ali `\uXXXX` quer dizer o mesmo.
  // Assim o conteúdo não precisa de escape de XML, que não aceita os dois últimos de jeito nenhum.
  const json = JSON.stringify(spec).replace(/[<>&\ufffe\uffff]/g, (character) => `\\u${character.charCodeAt(0).toString(16).padStart(4, "0")}`);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<documento xmlns="${NAMESPACE}" partes="${fingerprint(parts)}">${json}</documento>`;
}

/** Devolve o documento guardado, ou `null` se ele não for nosso ou se o arquivo mudou depois de salvo. */
export function readEmbeddedDocument(xml: string, parts: readonly PartRecord[]): WorkbookSpec | null {
  const [, saved, json] = SHAPE.exec(xml) ?? [];
  if (saved === undefined || saved !== fingerprint(parts)) return null;
  try {
    const parsed = parseSpec(JSON.parse(json!));
    return parsed.ok ? parsed.spec : null;
  } catch {
    return null;
  }
}

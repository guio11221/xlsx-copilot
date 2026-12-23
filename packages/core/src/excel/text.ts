import { EXCEL } from "./limits.ts";

// Caracteres que o XML 1.0 não aceita, e pares substitutos quebrados.
// Um único deles faz o Excel considerar o arquivo corrompido.
const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Surrogate}/u;

/** Devolve a mensagem de erro de um texto de célula, ou `null` se ele for válido. */
export function checkCellText(text: string): string | null {
  if (text.length > EXCEL.maxCellText) {
    return `O texto tem ${text.length} caracteres; o Excel aceita até ${EXCEL.maxCellText} por célula.`;
  }
  return hasInvalidCharacter(text) ? "O texto contém um caractere de controle que o Excel não aceita." : null;
}

export function hasInvalidCharacter(text: string): boolean {
  return INVALID_XML.test(text);
}

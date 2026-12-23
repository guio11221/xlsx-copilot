import { parseAddress } from "../excel/address.ts";
import { EXCEL } from "../excel/limits.ts";
import { hasInvalidCharacter } from "../excel/text.ts";
import type { CellReference } from "./ast.ts";
import { readSheetPrefix, SHEET_PREFIX } from "./sheet-ref.ts";

export type Token =
  | { type: "number"; value: number }
  | { type: "string"; value: string }
  | { type: "column"; key: string }
  /** O nome da aba antes de um endereço. */
  | { type: "sheet"; name: string }
  | { type: "cell"; ref: CellReference }
  | { type: "refError" }
  | { type: "name"; name: string }
  | { type: "symbol"; symbol: string };

/** Erro de escrita na fórmula. A mensagem é mostrada ao usuário. */
export class FormulaSyntaxError extends Error {}

// A ordem importa: "<=" precisa ser testado antes de "<", e "Vendas!" antes de "Vendas".
const TOKEN = new RegExp(
  String.raw`\s+|(?<refError>(?:${SHEET_PREFIX})?#REF!)|(?<sheet>${SHEET_PREFIX})|(?<number>(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?)|"(?<string>(?:[^"]|"")*)"|\{(?<column>[^{}]*)\}|(?<cell>\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?![\p{L}\d_.(]))|(?<name>\p{L}[\p{L}\d_.]*)|(?<symbol><>|<=|>=|[-+*/^&=<>(),:%])`,
  "uy",
);

/** Divide a fórmula em partes. Lança `FormulaSyntaxError` se algo não for reconhecido. */
export function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  let position = 0;
  while (position < source.length) {
    TOKEN.lastIndex = position;
    const match = TOKEN.exec(source);
    if (!match) throw new FormulaSyntaxError(explainUnknown(source.slice(position)));
    const { number, string, column, sheet, cell, refError, name, symbol } = match.groups ?? {};

    if (number !== undefined) {
      const value = Number(number);
      if (!Number.isFinite(value)) throw new FormulaSyntaxError(`O número ${number} é grande demais.`);
      tokens.push({ type: "number", value });
    } else if (string !== undefined) {
      tokens.push({ type: "string", value: checkString(string.replaceAll('""', '"')) });
    } else if (column !== undefined) {
      tokens.push({ type: "column", key: column.trim() });
    } else if (sheet !== undefined) {
      tokens.push({ type: "sheet", name: readSheetPrefix(sheet) });
    } else if (cell !== undefined) {
      tokens.push({ type: "cell", ref: readReference(cell) });
    } else if (refError !== undefined) {
      tokens.push({ type: "refError" });
    } else if (name !== undefined) {
      tokens.push({ type: "name", name });
    } else if (symbol !== undefined) {
      tokens.push({ type: "symbol", symbol });
    }
    position = TOKEN.lastIndex;
  }
  return tokens;
}

function readReference(text: string): CellReference {
  const position = parseAddress(text.replaceAll("$", ""));
  if (!position) throw new FormulaSyntaxError(`O endereço ${text} fica fora da planilha.`);
  return { ...position, fixedCol: text.startsWith("$"), fixedRow: text.lastIndexOf("$") > 0 };
}

function checkString(text: string): string {
  if (text.length > EXCEL.maxFormulaString) {
    throw new FormulaSyntaxError(`Um texto dentro da fórmula pode ter até ${EXCEL.maxFormulaString} caracteres.`);
  }
  if (hasInvalidCharacter(text)) {
    throw new FormulaSyntaxError("O texto dentro da fórmula contém um caractere que o Excel não aceita.");
  }
  return text;
}

function explainUnknown(rest: string): string {
  if (rest.startsWith('"')) return "Faltou fechar as aspas do texto.";
  if (rest.startsWith("'")) return "Depois do nome da aba, falta o ponto de exclamação, como em 'Minha aba'!A1.";
  if (rest.startsWith("{")) return "Faltou fechar a chave } da coluna.";
  // Quem usa o Excel em português separa os argumentos com ponto e vírgula.
  if (rest.startsWith(";")) return "Separe os argumentos com vírgula, e não com ponto e vírgula.";
  return `O símbolo "${[...rest][0]}" não é aceito em fórmulas.`;
}

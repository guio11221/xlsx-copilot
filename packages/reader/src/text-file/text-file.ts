import { EXCEL, formatAddress, formatRange, type FreeCell, type SheetSpec } from "@xlsx-copilot/core";
import { cutText, type LossList } from "../losses.ts";
import { ReadError } from "../read-error.ts";
import { cleanText } from "../text.ts";
import { readDelimited } from "./delimited.ts";
import { isHtml, readHtmlTables, type HtmlCell } from "./html.ts";
import { detectDialect, isCode, toCell } from "./values.ts";

/** Uma célula ainda como texto, seja qual for o arquivo de origem. */
type TextCell = Pick<HtmlCell, "row" | "col" | "text"> & Partial<HtmlCell>;

/**
 * Lê um arquivo de texto como planilha: CSV, separado por tabulação ou uma página
 * HTML com tabelas.
 */
export function readTextFile(bytes: Uint8Array, name: string, maxCells: number, losses: LossList): SheetSpec {
  const text = decode(bytes);
  if (text.trim() === "") throw new ReadError("O arquivo está vazio.");
  // Nenhum texto tem estes caracteres: é algum outro tipo de arquivo.
  if (/[\u0000-\u0008\u000e-\u001a\u001c-\u001f]/.test(text.slice(0, 100_000))) throw new ReadError("O arquivo não é uma planilha que dê para abrir.");
  if (/^\s*<\?xml[^]*urn:schemas-microsoft-com:office:spreadsheet/.test(text.slice(0, 4096))) {
    throw new ReadError("O arquivo é uma Planilha XML 2003. No Excel, salve uma cópia como .xlsx.");
  }
  if (isHtml(text)) {
    const cells = stackTables(readHtmlTables(text));
    if (cells.length === 0) throw new ReadError("A página não tem nenhuma tabela.");
    return build(cells, ",", name, maxCells, losses);
  }
  if (/^\s*(<|[{[]|%PDF-)/.test(text)) throw new ReadError("O arquivo não é uma planilha que dê para abrir.");
  const { rows, delimiter } = readDelimited(text);
  const cells = rows.flatMap((values, row) => values.map((value, col): TextCell => ({ row: row + 1, col: col + 1, text: value })));
  // Com vírgula entre os valores, ela dificilmente é também a dos decimais.
  return build(cells, delimiter === "," ? "." : ",", name, maxCells, losses);
}

/** Põe todas as tabelas em uma aba, uma embaixo da outra. */
function stackTables(tables: readonly HtmlCell[][]): TextCell[] {
  let offset = 0;
  return tables.flatMap((table) => {
    const start = offset;
    for (const { row, rowSpan } of table) offset = Math.max(offset, start + row + rowSpan);
    return table.map((cell) => ({ ...cell, row: start + cell.row }));
  });
}

function build(source: readonly TextCell[], decimal: "," | ".", name: string, maxCells: number, losses: LossList): SheetSpec {
  const filled = source.filter(({ text }) => text.trim() !== "");
  if (filled.length > maxCells) throw new ReadError(`O arquivo tem mais de ${maxCells.toLocaleString("pt-BR")} células, o máximo que dá para abrir.`);
  if (source.some(({ row, col }) => row > EXCEL.maxRows || col > EXCEL.maxColumns)) throw new ReadError("O arquivo tem mais linhas ou colunas do que cabem em uma planilha.");
  const dialect = detectDialect(filled.map(({ text }) => text), decimal);
  // Se um valor da coluna é um código, como 00123, os outros dígitos dela também são.
  const codes = new Set(filled.filter(({ text }) => isCode(text.trim())).map(({ col }) => col));

  const cells: Record<string, FreeCell> = {};
  const widths = new Map<number, number>();
  const merges: string[] = [];
  for (const { row, col, text, rowSpan = 1, colSpan = 1, isHeader, number, isText } of source) {
    if (rowSpan > 1 || colSpan > 1) merges.push(formatRange({ top: row, left: col, bottom: row + rowSpan - 1, right: col + colSpan - 1 }));
    if (text.trim() === "") continue;
    const plain = cutText(cleanText(text), { sheet: 0, row, col }, losses);
    const isLiteral = isText || (codes.has(col) && /^\d+$/.test(plain.trim()));
    const read = number !== undefined ? { ...toCell(plain, dialect), value: number } : isLiteral ? { value: plain } : toCell(plain, dialect);
    // Uma data com o valor exato ao lado continua sendo a data escrita.
    const cell = read.format?.type === "date" ? toCell(plain, dialect) : read;
    cells[formatAddress({ row, col })] = { ...cell, ...(isHeader && { style: { bold: true } }) };
    if (colSpan === 1) widths.set(col, Math.max(widths.get(col) ?? 0, ...plain.split("\n").map(({ length }) => length)));
  }
  const columnWidths = Object.fromEntries([...widths].map(([col, length]) => [formatAddress({ row: 1, col }).slice(0, -1), Math.min(Math.max(length + 2, 9), 60)]));
  return { name: sheetName(name), blocks: [], cells, columnWidths, ...(merges.length > 0 && merges.length <= 10_000 && { merges }) };
}

/** Um nome de arquivo pode ter o que um nome de aba não aceita. */
function sheetName(name: string): string {
  const plain = cleanText(name).replace(/[\\/?*[\]:]/g, " ").replace(/^'+|'+$/g, "").trim().slice(0, 31).trim();
  return plain === "" || /^(history|histórico)$/i.test(plain) ? "Planilha1" : plain;
}

function decode(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes);
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    // Sistemas antigos gravam na codificação do Windows, em que um acento nunca forma um UTF-8 válido.
    return new TextDecoder("windows-1252").decode(bytes);
  }
}

/** Uma célula de uma tabela HTML. */
export interface HtmlCell {
  row: number;
  col: number;
  text: string;
  rowSpan: number;
  colSpan: number;
  isHeader: boolean;
  /** Valor exato, que o Excel guarda ao salvar como página da Web. */
  number?: number;
  /** O arquivo pede para não interpretar o texto. */
  isText?: true;
}

export const isHtml = (text: string): boolean => /^\s*(?:<\?xml[^>]*>\s*)?(?:<!--[^]*?-->\s*)?<(?:!doctype\s+html|html|head|body|meta|style|table|div)\b/i.test(text.slice(0, 4096));

const PARTS = /<!--[^]*?-->|<(script|style|title)\b[^]*?<\/\1\s*>|<(\/?)([a-z][\w:-]*)((?:"[^"]*"|'[^']*'|[^>"'])*)>|[^<]+|</gi;
/** O máximo de células que uma pode ocupar em cada direção. */
const MAX_SPAN = 1000;

interface Table {
  cells: HtmlCell[];
  row: number;
  col: number;
  /** Lugares já ocupados por uma célula de uma linha de cima. */
  taken: Set<string>;
  open: HtmlCell | null;
}

/**
 * Lê as tabelas de uma página. Muitos bancos e sistemas geram uma página assim e
 * a chamam de `.xls`. Uma tabela dentro de outra, usada para montar o visual, vira
 * uma tabela à parte.
 */
export function readHtmlTables(source: string): HtmlCell[][] {
  const tables: HtmlCell[][] = [];
  const stack: Table[] = [];
  for (const [part, , closing, name, attributes = ""] of source.matchAll(PARTS)) {
    const table = stack.at(-1);
    const cell = table?.open;
    if (name === undefined) {
      if (cell && !part.startsWith("<!") && !/^<(script|style|title)/i.test(part)) cell.text += part.replace(/\s+/g, " ");
      continue;
    }
    const tag = name.toLowerCase();
    if (tag === "table") {
      if (closing) stack.pop();
      else {
        const opened: Table = { cells: [], row: 0, col: 0, taken: new Set(), open: null };
        stack.push(opened);
        tables.push(opened.cells);
      }
    } else if (!table) continue;
    else if (tag === "tr") {
      table.open = null;
      if (closing) continue;
      table.row++;
      table.col = 0;
    } else if (tag === "td" || tag === "th") {
      table.open = null;
      if (closing) continue;
      if (table.row === 0) table.row = 1;
      table.open = openCell(table, attributes, tag === "th");
    } else if (cell && (tag === "br" || (closing && /^(p|div|li)$/.test(tag)))) cell.text += "\n";
  }
  for (const cells of tables) for (const cell of cells) cell.text = decodeEntities(cell.text).replace(/[ \t]*\n[ \t]*/g, "\n").trim();
  return tables.filter((cells) => cells.some(({ text }) => text !== ""));
}

function openCell(table: Table, attributes: string, isHeader: boolean): HtmlCell {
  do table.col++;
  while (table.taken.has(`${table.row},${table.col}`));
  const span = (name: string) => Math.min(Math.max(Number(attribute(attributes, name)) || 1, 1), MAX_SPAN);
  const [rowSpan, colSpan] = [span("rowspan"), span("colspan")];
  const { row, col } = table;
  for (let r = 1; r < rowSpan; r++) for (let c = 0; c < colSpan; c++) table.taken.add(`${row + r},${col + c}`);
  table.col += colSpan - 1;
  const number = attribute(attributes, "x:num");
  const isText = /mso-number-format:[^;]*\\?@/i.test(attributes) || /\sx:str\b/i.test(attributes);
  const cell: HtmlCell = { row, col, text: "", rowSpan, colSpan, isHeader, ...(number && Number.isFinite(Number(number)) && { number: Number(number) }), ...(isText && { isText }) };
  table.cells.push(cell);
  return cell;
}

function attribute(attributes: string, name: string): string | undefined {
  const match = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, "i").exec(attributes);
  return match?.[1] ?? match?.[2] ?? match?.[3];
}

/** Letras escritas pelo nome. Estas são as do português e do espanhol, na ordem dos códigos a partir de 192. */
const LETTERS = (
  "Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig " +
  "agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml yacute thorn yuml"
).split(" ");
const ENTITIES = new Map([
  ...LETTERS.map((name, index): [string, string] => [name, String.fromCharCode(192 + index)]),
  ["nbsp", " "], ["amp", "&"], ["lt", "<"], ["gt", ">"], ["quot", '"'], ["apos", "'"], ["ordm", "º"], ["ordf", "ª"], ["deg", "°"], ["euro", "€"], ["ndash", "–"], ["mdash", "—"], ["sup2", "²"], ["sup3", "³"], ["middot", "·"], ["bull", "•"], ["hellip", "…"], ["reg", "®"], ["copy", "©"],
]);

function decodeEntities(text: string): string {
  return text
    .replace(/&(?:#x([\da-f]{1,6})|#(\d{1,7})|(\w+));/gi, (whole, hex?: string, decimal?: string, name?: string) => {
      if (name !== undefined) return ENTITIES.get(name) ?? whole;
      const code = hex !== undefined ? parseInt(hex, 16) : Number(decimal);
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
    })
    .replace(/\u00a0/g, " ");
}

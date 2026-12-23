/** Prefixo com o nome da aba, como `Vendas!` ou `'Vendas de maio'!`. Dentro das aspas, um apóstrofo aparece dobrado. */
export const SHEET_PREFIX = String.raw`(?:'(?:[^']|'')+'|[\p{L}\d_.]+)!`;

/** @example readSheetPrefix("'Vendas de maio'!") // "Vendas de maio" */
export function readSheetPrefix(prefix: string): string {
  const name = prefix.slice(0, -1);
  return name.startsWith("'") ? name.slice(1, -1).replaceAll("''", "'") : name;
}

/** @example printSheetPrefix("Vendas de maio") // "'Vendas de maio'!" */
export function printSheetPrefix(name: string): string {
  // "2024!A1" e "ABC1!A1" confundem o Excel, e também "RC", do outro estilo de endereços.
  const isPlain = /^[\p{L}_][\p{L}\d_.]*$/u.test(name) && !/^([a-z]{1,3}\d+|r\d*c?\d*|c\d*|true|false)$/i.test(name);
  return `${isPlain ? name : `'${name.replaceAll("'", "''")}'`}!`;
}

/** Para o Excel, "Vendas" e "vendas" são a mesma aba. */
export function isSameSheet(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

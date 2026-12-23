/**
 * Lê o texto que o Excel e outras planilhas colocam na área de transferência:
 * colunas separadas por tabulação, com aspas nas células que têm quebra de linha.
 */
export function parseTsv(text: string): string[][] {
  // As planilhas terminam o texto com uma quebra, que não é outra linha.
  text = text.replace(/\r?\n$/, "");
  const rows: string[][] = [[]];
  const pattern = /(?:"((?:[^"]|"")*)"(?=\t|\r?\n|$)|([^\t\r\n]*))(\t|\r?\n|$)/gy;
  for (let match = pattern.exec(text); match; match = pattern.exec(text)) {
    const [, quoted, plain = "", separator] = match;
    rows.at(-1)!.push(quoted === undefined ? plain : quoted.replaceAll('""', '"'));
    if (separator === "" || pattern.lastIndex >= text.length) {
      // Uma tabulação no fim ainda abre uma última célula, vazia.
      if (separator === "\t") rows.at(-1)!.push("");
      break;
    }
    if (separator !== "\t") rows.push([]);
  }
  return rows;
}

export function toTsv(rows: readonly (readonly string[])[]): string {
  const quote = (text: string) => (/[\t\r\n]/.test(text) || text.startsWith('"') ? `"${text.replaceAll('"', '""')}"` : text);
  return rows.map((row) => row.map(quote).join("\t")).join("\r\n");
}

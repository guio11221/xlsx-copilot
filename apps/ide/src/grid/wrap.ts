/**
 * Divide um texto em linhas que cabem em uma largura. Feito aqui, e não pelo
 * navegador, porque a altura da linha depende da conta antes de desenhar.
 */
export function wrapLines(text: string, width: number, measure: (part: string) => number): string[] {
  const lines: string[] = [];
  for (const paragraph of text.split(/\r\n|\r|\n/)) {
    let line = "";
    let used = 0;
    const next = () => {
      lines.push(line.trimEnd());
      line = "";
      used = 0;
    };
    for (const word of paragraph.match(/\s+|\S+/g) ?? []) {
      const size = measure(word);
      // Um espaço que passa da borda não aparece, e por isso não pula de linha.
      if (used + size > width && !/^\s/.test(word)) {
        if (line.trim() !== "") next();
        if (used + size > width) {
          // Uma palavra maior que a célula é cortada onde a largura acaba.
          for (const char of word) {
            const charSize = measure(char);
            if (used + charSize > width && line !== "") next();
            line += char;
            used += charSize;
          }
          continue;
        }
      }
      line += word;
      used += size;
    }
    next();
  }
  return lines;
}

/** No empate, vale o primeiro. A vírgula é a última porque também separa os decimais. */
const DELIMITERS = [";", "\t", "|", ","] as const;
type Delimiter = (typeof DELIMITERS)[number];

/** Divide um texto separado por ponto e vírgula, vírgula, tabulação ou barra. */
export function readDelimited(source: string): { rows: string[][]; delimiter: Delimiter } {
  // O Excel aceita esta linha no começo, que diz qual é o separador.
  const declared = /^sep=(.)\r?\n/i.exec(source);
  const text = declared ? source.slice(declared[0].length) : source;
  const known = DELIMITERS.find((delimiter) => delimiter === declared?.[1]);
  const delimiter = known ?? detectDelimiter(text);
  return { rows: [...splitRows(text, delimiter)], delimiter };
}

const SAMPLE_ROWS = 50;

/** O separador certo é o que divide mais linhas na mesma quantidade de colunas. */
function detectDelimiter(text: string): Delimiter {
  let best: Delimiter = ";";
  let bestScore = 0;
  for (const delimiter of DELIMITERS) {
    const counts = new Map<number, number>();
    let read = 0;
    for (const row of splitRows(text, delimiter)) {
      if (row.length > 1) counts.set(row.length, (counts.get(row.length) ?? 0) + 1);
      if (++read === SAMPLE_ROWS) break;
    }
    const score = Math.max(0, ...counts.values());
    if (score > bestScore) [best, bestScore] = [delimiter, score];
  }
  return best;
}

/** As aspas permitem o separador e a quebra de linha dentro de um valor. */
function* splitRows(text: string, delimiter: string): Generator<string[]> {
  let row: string[] = [];
  let position = 0;
  while (position < text.length) {
    let value = "";
    if (text[position] === '"') {
      const end = closingQuote(text, position + 1);
      value = text.slice(position + 1, end).replaceAll('""', '"');
      position = end + 1;
    }
    const start = position;
    while (position < text.length && text[position] !== delimiter && text[position] !== "\n" && text[position] !== "\r") position++;
    row.push(value + text.slice(start, position));
    if (text[position] === delimiter) {
      position++;
      // O separador no fim do texto ainda abre um último valor, vazio.
      if (position < text.length) continue;
      row.push("");
    } else if (text[position] === "\r" && text[position + 1] === "\n") position += 2;
    else position++;
    yield row;
    row = [];
  }
}

function closingQuote(text: string, from: number): number {
  for (let position = from; ; position += 2) {
    position = text.indexOf('"', position);
    // Sem fechar, o valor vai até o fim, como no Excel.
    if (position < 0) return text.length;
    if (text[position + 1] !== '"') return position;
  }
}

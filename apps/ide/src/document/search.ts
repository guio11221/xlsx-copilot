export interface SearchQuery {
  text: string;
  matchCase: boolean;
  /** A célula inteira precisa ser igual ao texto. */
  wholeCell: boolean;
}

/** Diz se um conteúdo tem o texto procurado. Uma busca vazia não acha nada. */
export function matches(content: string, query: SearchQuery): boolean {
  return query.text !== "" && patternOf(query).test(content);
}

/** Troca todas as ocorrências. O texto novo entra como está, sem símbolos especiais. */
export function replaceIn(content: string, query: SearchQuery, replacement: string): string {
  return query.text === "" ? content : content.replace(patternOf(query), () => replacement);
}

function patternOf({ text, matchCase, wholeCell }: SearchQuery): RegExp {
  const escaped = text.replace(/[\\^$.*+?()[\]{}|/-]/g, "\\$&");
  // Sem o "u", a barra antes de um símbolo comum, como o hífen, é aceita.
  return new RegExp(wholeCell ? `^${escaped}$` : escaped, matchCase ? "g" : "gi");
}

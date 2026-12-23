/** O arquivo não pôde ser lido. A mensagem é mostrada ao usuário. */
export class ReadError extends Error {}

/** Falta um pedaço do arquivo. Abrir o resto esconderia do usuário que há dados perdidos. */
export const damaged = (): ReadError => new ReadError("O arquivo está danificado: falta uma parte do conteúdo.");

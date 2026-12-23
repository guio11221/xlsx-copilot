/**
 * Troca `{antiga}` por `{nova}` em uma fórmula, sem mexer nos textos entre
 * aspas. Trabalha sobre o texto para funcionar também em fórmulas incompletas,
 * que o usuário ainda está escrevendo.
 */
export function renameInFormula(source: string, from: string, to: string): string {
  return source.replace(/"(?:[^"]|"")*"|\{([^{}]*)\}/g, (match, key: string | undefined) =>
    key?.trim() === from ? `{${to}}` : match,
  );
}

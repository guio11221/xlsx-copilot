/** Um erro no documento, igual para a API e para a IDE. */
export interface Problem {
  /** Identificador estável. Programas devem usar o código, nunca a mensagem. */
  code: string;
  /** Local do erro, como `sheets[0].blocks[1].columns[3].formula`. */
  path: string;
  /** Texto em português para o usuário final. */
  message: string;
}

export type PathSegment = string | number;

/** @example formatPath(["sheets", 0, "name"]) // "sheets[0].name" */
export function formatPath(segments: readonly PathSegment[]): string {
  return segments.reduce<string>((path, segment) => {
    if (typeof segment === "number") return `${path}[${segment}]`;
    return path === "" ? segment : `${path}.${segment}`;
  }, "");
}

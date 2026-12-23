import { createHash, timingSafeEqual } from "node:crypto";

/**
 * Confere o cabeçalho `Authorization: Bearer <chave>`.
 *
 * A comparação leva sempre o mesmo tempo: uma comum para na primeira letra
 * diferente, e medir isso permitiria descobrir a chave aos poucos. O hash
 * deixa os dois lados com o mesmo tamanho, que a função exige.
 */
export function isAuthorized(header: string | undefined, apiKey: string): boolean {
  const given = /^Bearer +(\S+)$/i.exec(header ?? "")?.[1] ?? "";
  const hash = (text: string) => createHash("sha256").update(text).digest();
  return timingSafeEqual(hash(given), hash(apiKey));
}

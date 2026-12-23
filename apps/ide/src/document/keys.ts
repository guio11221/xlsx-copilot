/**
 * Cria a chave de uma coluna a partir do título, sem repetir as existentes.
 * @example keyFromHeader("Preço unitário", ["preco_unitario"]) // "preco_unitario2"
 */
export function keyFromHeader(header: string, taken: readonly string[]): string {
  const base =
    header
      // Separa os acentos das letras, para descartá-los em seguida.
      .normalize("NFD")
      .replace(/\p{M}/gu, "")
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^[_0-9]+|_+$/g, "") || "coluna";
  let key = base;
  for (let suffix = 2; taken.includes(key); suffix++) key = `${base}${suffix}`;
  return key;
}

import { isSameSheet } from "@xlsx-copilot/core";
import { expandWholeLines } from "./whole-lines.ts";
import type { DefinedName } from "./raw.ts";

/**
 * Escolhe os nomes definidos que dá para trocar pelo que eles valem.
 *
 * Um nome com endereço relativo, como `A1` sem `$`, muda de célula para célula,
 * e fica de fora: a fórmula que o usa vira o resultado gravado.
 *
 * @returns o conteúdo de cada um, pelo nome em minúsculas
 */
export function usableNames(names: readonly DefinedName[], sheetName: string): ReadonlyMap<string, string> {
  const found = new Map<string, string>();
  // O nome que vale só nesta aba ganha do que vale em todas.
  const ordered = [...names.filter(({ sheet }) => sheet === undefined), ...names.filter(({ sheet }) => sheet !== undefined && isSameSheet(sheet, sheetName))];
  for (const { name, formula } of ordered) {
    const key = name.toLowerCase();
    found.delete(key);
    const content = expandWholeLines(formula.trim());
    if (content !== "" && isFixed(content)) found.set(key, content);
  }
  return found;
}

/** Diz se todos os endereços têm `$` na coluna e na linha. */
function isFixed(formula: string): boolean {
  const plain = formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, '""');
  const addresses = plain.match(/(?<![\p{L}\d_.$])\$?[A-Za-z]{1,3}\$?\d+(?![\p{L}\d_.(!])/gu) ?? [];
  return !plain.includes("#REF!") && addresses.every((address) => /^\$[A-Za-z]+\$\d+$/.test(address));
}

/** Um nome pode usar outro. O limite existe porque um arquivo malfeito pode ter nomes em círculo. */
const MAX_DEPTH = 5;
/** O tamanho máximo de uma fórmula. Trocar nomes não pode passar dele. */
const MAX_LENGTH = 8192;

/** @example expandNames("Total*Taxa", nomes) // "$B$9*Config!$B$1" */
export function expandNames(formula: string, names: ReadonlyMap<string, string>): string {
  if (names.size === 0) return formula;
  let current = formula;
  for (let depth = 0; depth < MAX_DEPTH; depth++) {
    const next = current.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\d_.!\]$\\])[\p{L}_\\][\p{L}\d_.\\]*(?![\p{L}\d_.(!])/gu, (part) => {
      const content = /^["']/.test(part) ? undefined : names.get(part.toLowerCase());
      if (content === undefined) return part;
      // Uma conta precisa dos parênteses: com `Soma` = `$A$1+1`, `Soma*2` não é `$A$1+1*2`.
      return /^[^()+*/^&=<>,"-]+$/.test(content.replace(/'(?:[^']|'')*'/g, "")) ? content : `(${content})`;
    });
    if (next.length > MAX_LENGTH) return formula;
    if (next === current) break;
    current = next;
  }
  return current;
}

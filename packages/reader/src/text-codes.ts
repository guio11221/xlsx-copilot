import { formatAddress, formatToPortuguese, parseAddress, parseFormula, previewWorkbook, printFormula, walk, type CellValue, type Preview, type WorkbookSpec } from "@xlsx-copilot/core";
import { isSame } from "./check-results.ts";
import type { LossList } from "./losses.ts";

/** Uma fórmula que muda se o arquivo tiver sido feito em inglês. */
interface Candidate {
  sheet: number;
  address: string;
  original: string;
  translated: string;
  hasEnglishYear: boolean;
}

/**
 * O Excel guarda o código de `TEXT(A1,"yyyy")` no idioma de quem escreveu, sem dizer
 * qual é, e o de outro idioma não o entende. Se o arquivo for em inglês, os códigos
 * são traduzidos.
 *
 * O que decide são os resultados gravados: vale o idioma em que mais fórmulas dão o
 * mesmo que no arquivo. `0.000` sozinho pode ser três casas decimais ou milhares.
 */
export function translateTextCodes(spec: WorkbookSpec, preview: Preview, results: ReadonlyMap<string, CellValue>, losses: LossList): Preview {
  const candidates = findCandidates(spec);
  if (candidates.length === 0) return preview;
  const savedOf = ({ sheet, address }: Candidate) => results.get(`${sheet}!${address}`);

  const before = countMatches(candidates, preview, savedOf);
  write(spec, candidates, "translated");
  const translated = previewWorkbook(spec);
  const after = countMatches(candidates, translated, savedOf);

  // Sem resultados que decidam, `yyyy` só faz sentido em inglês. Em português, o Excel teria mostrado "yyyy".
  const looksEnglish = () => candidates.some((candidate) => candidate.hasEnglishYear && !/yy/i.test(String(savedOf(candidate) ?? "")));
  if (after > before || (after === before && looksEnglish())) {
    for (const { sheet, address } of candidates) losses.add("textCode", { sheet, ...parseAddress(address)! });
    return translated;
  }
  write(spec, candidates, "original");
  return preview;
}

function findCandidates({ sheets }: WorkbookSpec): Candidate[] {
  return sheets.flatMap(({ cells = {} }, sheet) =>
    Object.entries(cells).flatMap(([address, { formula }]) => {
      if (formula === undefined || !/\bTEXT\s*\(/i.test(formula)) return [];
      const translation = translate(formula);
      return translation ? [{ sheet, address, original: formula, ...translation }] : [];
    }),
  );
}

/** Traduz os códigos escritos na própria fórmula. `null` se nenhum mudar. */
function translate(formula: string): Pick<Candidate, "translated" | "hasEnglishYear"> | null {
  const expression = parseFormula(formula, { references: "cell" });
  let hasChanged = false;
  let hasEnglishYear = false;
  walk(expression, (node) => {
    const code = node.kind === "call" && node.name === "TEXT" ? node.args[1] : undefined;
    if (code?.kind !== "string") return;
    const portuguese = formatToPortuguese(code.value);
    if (portuguese === code.value) return;
    hasChanged = true;
    hasEnglishYear ||= /a/i.test(portuguese) && /y/i.test(code.value);
    code.value = portuguese;
  });
  return hasChanged ? { translated: printFormula(expression, (key) => key), hasEnglishYear } : null;
}

function write({ sheets }: WorkbookSpec, candidates: readonly Candidate[], version: "original" | "translated"): void {
  for (const candidate of candidates) sheets[candidate.sheet]!.cells![candidate.address]!.formula = candidate[version];
}

/** Quantas fórmulas dão o resultado gravado. As que mudam com o dia não provam nada. */
function countMatches(candidates: readonly Candidate[], { sheets }: Preview, savedOf: (candidate: Candidate) => CellValue | undefined): number {
  const values = sheets.map(({ cells }) => new Map(cells.filter(({ formula }) => formula !== undefined).map((cell) => [formatAddress(cell), cell])));
  return candidates.filter((candidate) => {
    const cell = values[candidate.sheet]?.get(candidate.address);
    const saved = savedOf(candidate);
    return cell !== undefined && !cell.isDaily && saved !== undefined && isSame(cell.value, saved);
  }).length;
}

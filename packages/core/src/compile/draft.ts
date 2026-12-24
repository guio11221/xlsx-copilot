import type { WorkbookSpec } from "@xlsx-copilot/spec";
import { analyzeWorkbook } from "../analysis/analyze.ts";
import { checkSheetName } from "../analysis/sheet-names.ts";
import { formatAddress } from "../excel/address.ts";
import { checkFormatCode } from "../excel/format-code.ts";
import { EXCEL } from "../excel/limits.ts";
import { hasInvalidCharacter } from "../excel/text.ts";
import { walk } from "../formula/ast.ts";
import { parseFormula } from "../formula/parse.ts";
import { ProblemList } from "../problem-list.ts";
import { compileSheets } from "./compile.ts";
import type { CompiledCell, CompiledSheet, CompiledWorkbook } from "./compiled.ts";

/**
 * Compila um documento que ainda tem problemas, para poder salvá-lo no meio do
 * trabalho. O que faria o Excel dizer que o arquivo está corrompido fica de
 * fora; o documento completo vai guardado junto (`embedDocument`).
 */
export function compileDraft(spec: WorkbookSpec): { workbook: CompiledWorkbook; hasProblems: boolean } {
  const problems = new ProblemList();
  const sheets = compileSheets(analyzeWorkbook(spec, problems));
  if (problems.items.length === 0) return { workbook: { sheets }, hasProblems: false };

  const names = uniqueNames(sheets);
  const known = new Set(names.map((name) => name.toLowerCase()));
  return { workbook: { sheets: sheets.map((sheet, index) => cleanSheet(sheet, names[index]!, known)) }, hasProblems: true };
}

function uniqueNames(sheets: readonly CompiledSheet[]): string[] {
  const used = new Set<string>();
  return sheets.map(({ name }, index) => {
    let chosen = name;
    for (let number = index + 1; checkSheetName(chosen) !== null || used.has(chosen.toLowerCase()); number++) chosen = `Planilha${number}`;
    used.add(chosen.toLowerCase());
    return chosen;
  });
}

function cleanSheet(sheet: CompiledSheet, name: string, known: ReadonlySet<string>): CompiledSheet {
  // Blocos que se sobrepõem dariam duas células com o mesmo endereço.
  const cells = new Map<string, CompiledCell>();
  for (const cell of sheet.cells) {
    const address = formatAddress(cell);
    if (!cells.has(address)) cells.set(address, cleanCell(cell, known));
  }
  // As regras com problema já ficaram de fora. Falta a que cita uma aba que mudou de nome aqui.
  const keeps = ({ formulas }: { formulas: string[] }) => formulas.every((formula) => isWritable(formula, known));
  return {
    ...sheet,
    name,
    cells: [...cells.values()],
    charts: sheet.charts.filter((chart) => !hasBadText(chart)),
    conditionalFormats: sheet.conditionalFormats.filter(keeps),
    // O intervalo de uma lista só é uma fórmula dentro de uma função. As opções escritas não citam nada.
    validations: sheet.validations.filter((rule) => keeps(rule.rule.type === "list" ? { formulas: rule.rule.values ? [] : rule.formulas.map((source) => `ROWS(${source})`) } : rule)),
  };
}

function cleanCell({ formula, numberFormat, ...cell }: CompiledCell, known: ReadonlySet<string>): CompiledCell {
  return {
    ...cell,
    value: typeof cell.value === "string" ? cleanText(cell.value) : cell.value,
    ...(formula !== undefined && isWritable(formula, known) && { formula }),
    ...(numberFormat !== undefined && checkFormatCode(numberFormat) === null && { numberFormat }),
  };
}

/** Uma fórmula que cita uma aba inexistente impede o Excel de abrir o arquivo. */
function isWritable(formula: string, known: ReadonlySet<string>): boolean {
  if (formula.length > EXCEL.maxFormula) return false;
  try {
    let valid = true;
    walk(parseFormula(formula), (node) => {
      if ((node.kind === "cell" || node.kind === "range") && node.sheet !== undefined && !known.has(node.sheet.toLowerCase())) valid = false;
    });
    return valid;
  } catch {
    return false;
  }
}

const cleanText = (text: string): string => (hasInvalidCharacter(text) ? [...text].filter((character) => !hasInvalidCharacter(character)).join("") : text).slice(0, EXCEL.maxCellText);

function hasBadText(value: unknown): boolean {
  if (typeof value === "string") return hasInvalidCharacter(value);
  return typeof value === "object" && value !== null && Object.values(value).some(hasBadText);
}

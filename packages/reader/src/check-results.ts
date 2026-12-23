import { formatAddress, isError, parseAddress, previewWorkbook, type CellValue, type Preview, type WorkbookSpec } from "@xlsx-copilot/core";
import { translateTextCodes } from "./text-codes.ts";
import type { LossList } from "./losses.ts";

/**
 * Refaz as contas e compara com os resultados gravados. Uma diferença mostra
 * que o nosso motor não entendeu a fórmula como o programa de origem.
 */
export function compareResults(spec: WorkbookSpec, results: ReadonlyMap<string, CellValue>, losses: LossList): void {
  if (!hasFormula(spec)) return;
  const preview = translateTextCodes(spec, breakCircles(spec, results, losses), results, losses);
  preview.sheets.forEach(({ cells }, sheet) => {
    for (const cell of cells) {
      // O resultado de HOJE() no arquivo é o do dia em que ele foi salvo.
      if (cell.formula === undefined || cell.isDaily) continue;
      const saved = results.get(`${sheet}!${formatAddress(cell)}`);
      if (saved !== undefined && !isSame(cell.value, saved)) losses.add("formulaResult", { sheet, row: cell.row, col: cell.col });
    }
  });
}

const hasFormula = ({ sheets }: WorkbookSpec): boolean => sheets.some(({ cells = {} }) => Object.values(cells).some(({ formula }) => formula !== undefined));

/**
 * O Excel pode calcular em círculo, repetindo a conta até o valor parar de mudar.
 * Aqui não dá. Basta uma célula de cada círculo virar o resultado gravado para as
 * outras fórmulas continuarem vivas.
 */
function breakCircles(spec: WorkbookSpec, results: ReadonlyMap<string, CellValue>, losses: LossList): Preview {
  for (;;) {
    const preview = previewWorkbook(spec);
    let isBroken = false;
    for (const { code, path } of preview.problems) {
      const [, sheet, address] = (code === "FORMULA_CIRCULAR_REFERENCE" && /^sheets\[(\d+)\]\.cells\.([A-Z]+\d+)\.formula$/.exec(path)) || [];
      const cells = spec.sheets[Number(sheet)]?.cells;
      const cell = address === undefined ? undefined : cells?.[address];
      if (!cells || !cell || address === undefined) continue;
      const { formula: _formula, ...look } = cell;
      const saved = results.get(`${sheet}!${address}`) ?? 0;
      cells[address] = { ...look, value: isError(saved) ? saved.error : saved };
      losses.add("formulaCircular", { sheet: Number(sheet), ...parseAddress(address)! });
      isBroken = true;
    }
    if (!isBroken) return preview;
  }
}

export function isSame(ours: CellValue, saved: CellValue): boolean {
  if (typeof ours === "number" && typeof saved === "number") return Math.abs(ours - saved) <= 1e-9 * Math.max(1, Math.abs(saved));
  if (isError(ours) && isError(saved)) return ours.error === saved.error;
  return ours === saved || (ours === null && (saved === 0 || saved === ""));
}

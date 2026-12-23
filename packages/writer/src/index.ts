import { toFileFormula, type Area, type CompiledCell, type CompiledWorkbook } from "@xlsx-copilot/core";
import ExcelJS from "exceljs";
import { addCharts } from "./charts.ts";
import { createStyleCache } from "./styles.ts";

/** Tipo do arquivo, para respostas HTTP e downloads no navegador. */
export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/**
 * Grava uma planilha compilada em um arquivo xlsx, na memória.
 *
 * Este pacote é o único que conhece o ExcelJS. Para trocar de biblioteca,
 * basta reescrevê-lo mantendo esta função.
 */
export async function writeXlsx(workbook: CompiledWorkbook): Promise<Uint8Array> {
  const file = new ExcelJS.Workbook();
  // Gravamos os resultados das fórmulas, mas o Excel deve refazer a conta ao
  // abrir: se algum cálculo nosso divergir, vale o dele.
  file.calcProperties.fullCalcOnLoad = true;
  const styleOf = createStyleCache();

  for (const sheet of workbook.sheets) {
    const worksheet = file.addWorksheet(sheet.name);
    for (const [col, width] of sheet.columnWidths) worksheet.getColumn(col).width = width;
    for (const [row, height] of sheet.rowHeights) worksheet.getRow(row).height = height;
    const { rows: ySplit, cols: xSplit } = sheet.frozen;
    if (ySplit > 0 || xSplit > 0) worksheet.views = [{ state: "frozen", xSplit, ySplit }];
    for (const cell of sheet.cells) {
      const target = worksheet.getCell(cell.row, cell.col);
      target.value = toExcelValue(cell);
      target.style = styleOf(cell);
    }
    for (const area of sheet.merges) merge(worksheet, area);
  }
  const bytes = new Uint8Array(await file.xlsx.writeBuffer());
  return workbook.sheets.some(({ charts }) => charts.length > 0) ? addCharts(bytes, workbook.sheets) : bytes;
}

/**
 * O Excel desenha a borda de uma área mesclada com o estilo da célula de cada
 * ponta. As que não têm uma própria repetem o da primeira.
 */
function merge(worksheet: ExcelJS.Worksheet, { top, left, bottom, right }: Area): void {
  const first = worksheet.getCell(top, left);
  worksheet.mergeCellsWithoutStyle(top, left, bottom, right);
  for (let row = top; row <= bottom; row++) {
    for (let col = left; col <= right; col++) {
      const cell = worksheet.getCell(row, col);
      if (cell.style.border === undefined) cell.style = first.style;
    }
  }
}

function toExcelValue({ value, formula }: CompiledCell): ExcelJS.CellValue {
  // Um texto que começa com "=" segue como texto: só vira fórmula o que
  // chega em `formula`. É isso que impede a injeção de fórmulas pelos dados.
  if (formula === undefined) return typeof value === "string" ? escapeText(value) : (value as ExcelJS.CellValue);
  return { formula: toFileFormula(formula), result: value } as ExcelJS.CellFormulaValue;
}

/** No xlsx, `_x0041_` é um jeito de escrever "A". Um texto que seja isso de verdade precisa de escape. */
function escapeText(text: string): string {
  return text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_");
}

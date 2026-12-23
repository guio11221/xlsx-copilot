/** Limites do formato xlsx. Passar deles gera um arquivo que o Excel recusa ou "repara". */
export const EXCEL = {
  maxRows: 1_048_576,
  maxColumns: 16_384,
  maxSheetName: 31,
  maxCellText: 32_767,
  maxFormula: 8_192,
  maxFormulaString: 255,
  maxFunctionArgs: 255,
  maxFormulaNesting: 64,
} as const;

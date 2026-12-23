import { isError, showValue, type CellValue, type FormattedValue, type NumericFormat } from "@xlsx-copilot/core";

/** Mostra um valor como o Excel em português mostraria, com a cor que o formato pedir. */
export function displayCell(value: CellValue, format?: NumericFormat): FormattedValue {
  if (value === null) return { text: "" };
  if (isError(value)) return { text: value.error };
  if (typeof value === "boolean") return { text: value ? "VERDADEIRO" : "FALSO" };
  return showValue(value, format);
}

/** Só o texto, para listas, gráficos e buscas. */
export const displayValue = (value: CellValue, format?: NumericFormat): string => displayCell(value, format).text.trim();

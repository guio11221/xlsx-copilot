import type { NumericFormat } from "@xlsx-copilot/spec";
import { isError, type CellValue } from "../formula/values.ts";
import type { FormattedValue } from "./format-value.ts";
import { showValue } from "./number-format.ts";

/** Mostra um valor como o Excel em português mostraria, com a cor que o formato pedir. */
export function displayCell(value: CellValue, format?: NumericFormat): FormattedValue {
  if (value === null) return { text: "" };
  if (isError(value)) return { text: value.error };
  if (typeof value === "boolean") return { text: value ? "VERDADEIRO" : "FALSO" };
  return showValue(value, format);
}

/** Só o texto, para listas, filtros, gráficos e buscas. */
export const displayValue = (value: CellValue, format?: NumericFormat): string => displayCell(value, format).text.trim();

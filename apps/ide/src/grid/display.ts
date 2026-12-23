import { isError, serialToDate, type CellValue, type NumericFormat } from "@xlsx-copilot/core";

/** Mostra um valor como o Excel em português mostraria. */
export function displayValue(value: CellValue, format?: NumericFormat): string {
  if (value === null) return "";
  if (isError(value)) return value.error;
  if (typeof value === "boolean") return value ? "VERDADEIRO" : "FALSO";
  if (typeof value === "string") return value;
  if (!format) return general(value);

  switch (format.type) {
    case "number":
      return format.decimals === undefined ? general(value) : fixed(value, format.decimals);
    case "currency": {
      const number = fixed(Math.abs(value), format.decimals ?? 2);
      const sign = value < 0 ? "-" : "";
      if (format.currency === "EUR") return `${sign}${number} €`;
      return `${sign}${format.currency === "BRL" ? "R$ " : "$"}${number}`;
    }
    case "percent":
      return `${fixed(value * 100, format.decimals ?? 2, false)}%`;
    case "date":
      // O Excel preenche a célula com # quando o número não é uma data possível.
      return serialToDate(value)?.split("-").reverse().join("/") ?? "########";
  }
}

const general = (value: number): string =>
  Math.abs(value) >= 1e11 || (value !== 0 && Math.abs(value) < 1e-9)
    ? value.toExponential(5).replace(".", ",").replace("e", "E")
    : value.toLocaleString("pt-BR", { maximumSignificantDigits: 10, useGrouping: false });

// Criar um Intl.NumberFormat é lento demais para fazer a cada célula.
const formatters = new Map<string, Intl.NumberFormat>();

function fixed(value: number, decimals: number, useGrouping = true): string {
  const id = `${decimals}|${useGrouping}`;
  let formatter = formatters.get(id);
  if (!formatter) {
    formatter = new Intl.NumberFormat("pt-BR", {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      // "always" porque, em português, o padrão omite o ponto em 1.234.
      useGrouping: useGrouping ? "always" : false,
    });
    formatters.set(id, formatter);
  }
  return formatter.format(value);
}

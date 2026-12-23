import type { NumericFormat } from "@xlsx-copilot/spec";
import { parseFormatCode } from "./format-code.ts";
import { formatGeneral, formatValue, type FormattedValue } from "./format-value.ts";

const DEFAULT_DECIMALS = 2;

// O código entre colchetes fixa o símbolo e o idioma da moeda. Sem ele, o
// Excel usaria a moeda configurada no computador de quem abre.
const CURRENCY: Record<Extract<NumericFormat, { type: "currency" }>["currency"], (number: string) => string> = {
  BRL: (number) => `[$R$-416] ${number}`,
  USD: (number) => `[$$-409]${number}`,
  EUR: (number) => `${number} [$€-407]`,
};

/** O texto que o Excel usa para formatar células de texto e não tentar convertê-las. */
export const TEXT_FORMAT = "@";

/**
 * Converte o formato da spec no código de formato do Excel.
 * `undefined` significa o formato "Geral". Ponto e vírgula seguem o padrão
 * americano no arquivo; o Excel mostra conforme o idioma do usuário.
 */
export function toNumberFormat(format: NumericFormat): string | undefined {
  switch (format.type) {
    case "number":
      return format.decimals === undefined ? undefined : `#,##0${fraction(format.decimals)}`;
    case "currency":
      return CURRENCY[format.currency](`#,##0${fraction(format.decimals ?? DEFAULT_DECIMALS)}`);
    case "percent":
      return `0${fraction(format.decimals ?? DEFAULT_DECIMALS)}%`;
    case "date":
      return "dd/mm/yyyy";
    case "custom":
      // Um código com erro já é um problema do documento, e a prévia mostra o número puro.
      return parseFormatCode(format.code) ? format.code : undefined;
  }
}

function fraction(decimals: number): string {
  return decimals === 0 ? "" : `.${"0".repeat(decimals)}`;
}

/** Mostra um número ou texto como o Excel em português mostraria. */
export function showValue(value: number | string, format: NumericFormat | undefined): FormattedValue {
  const code = format && toNumberFormat(format);
  if (code !== undefined) return formatValue(value, code);
  return { text: typeof value === "string" ? value : formatGeneral(value) };
}

/**
 * Quantos caracteres o número ocupa na tela, para calcular a largura da coluna.
 * Nos formatos simples, conta em vez de escrever: a prévia passa por todas as
 * células a cada mudança, e assim ela fica duas vezes mais rápida.
 */
export function displayLength(value: number, format: NumericFormat | undefined): number {
  if (format?.type === "date") return 10;
  if (!format || format.type === "custom" || (format.type === "number" && format.decimals === undefined)) return showValue(value, format).text.length;
  const decimals = format.decimals ?? DEFAULT_DECIMALS;
  const shown = Math.abs(format.type === "percent" ? value * 100 : value);
  const integers = Math.max(1, Math.floor(Math.log10(Math.max(shown, 1))) + 1);
  const separators = format.type === "percent" ? 0 : Math.floor((integers - 1) / 3);
  const symbol = format.type === "currency" ? 3 : format.type === "percent" ? 1 : 0;
  return integers + separators + (decimals > 0 ? decimals + 1 : 0) + symbol + (value < 0 ? 1 : 0);
}

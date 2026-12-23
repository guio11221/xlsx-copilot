import { checkFormatCode, formatValue, toNumberFormat, type NumericFormat } from "@xlsx-copilot/core";

export interface ReadFormat {
  /** Ausente no formato Geral. */
  format?: NumericFormat;
  /** `0`: sem casas e sem separador de milhar. Em um número inteiro, é o mesmo que o Geral. */
  isPlainInteger?: true;
  /** O código tem algo que não sabemos escrever. */
  isUnknown?: true;
}

const accounting = (symbol: string, digits: string) => `_-${symbol}* ${digits}_-;-${symbol}* ${digits}_-;_-${symbol}* "-"??_-;_-@_-`;

/** Formatos que o arquivo cita só pelo número, sem escrever o código. */
const BUILT_IN: Record<number, string> = {
  1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy h:mm",
  37: "#,##0", 38: "#,##0;[Red]-#,##0", 39: "#,##0.00", 40: "#,##0.00;[Red]-#,##0.00",
  41: accounting("", "#,##0"), 43: accounting("", "#,##0.00"),
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0",
  // Estes usam a moeda do computador. O aplicativo é em português, então é o real.
  5: '"R$" #,##0', 6: '"R$" #,##0;[Red]-"R$" #,##0', 7: '"R$" #,##0.00', 8: '"R$" #,##0.00;[Red]-"R$" #,##0.00',
  42: accounting('"R$" ', "#,##0"), 44: accounting('"R$" ', "#,##0.00"),
};

/** Lê um formato de número do Excel. */
export function readNumberFormat(id: number, custom: ReadonlyMap<number, string>): ReadFormat {
  const code = custom.get(id) ?? BUILT_IN[id];
  return code === undefined ? {} : translate(code);
}

const cache = new Map<string, ReadFormat>();

function translate(code: string): ReadFormat {
  let read = cache.get(code);
  if (!read) {
    if (cache.size > 5_000) cache.clear();
    cache.set(code, (read = createFormat(code)));
  }
  return read;
}

/** Valores que revelam as diferenças entre dois formatos: sinal, zero, milhares, arredondamento e texto. */
const SAMPLES = [0, 1, 1_234_567.891, -1234.5, 0.004, -0.004, 46_379.75, "a"];

const lookOf = (code: string): string => JSON.stringify(SAMPLES.map((sample) => formatValue(sample, code)));

/**
 * Um código vira um dos nossos formatos simples só se mostrar tudo do mesmo jeito.
 * Comparar o resultado, e não o texto, reconhece as muitas formas de escrever a
 * mesma coisa: `"R$"\ #,##0.00` e `[$R$-416] #,##0.00`. Os outros ficam como estão.
 */
function createFormat(code: string): ReadFormat {
  if (/^\s*(general|@)?\s*$/i.test(code)) return {};
  if (code.length > 255 || checkFormatCode(code) !== null) return { isUnknown: true };
  const look = lookOf(code);
  if (look === lookOf("General")) return {};
  const decimals = Math.min(/\.(0+)/.exec(code)?.[1]?.length ?? 0, 10);
  const simple: NumericFormat[] = [
    { type: "date" },
    { type: "number", decimals },
    { type: "percent", decimals },
    ...(["BRL", "USD", "EUR"] as const).map((currency) => ({ type: "currency", currency, decimals }) as const),
  ];
  const format = simple.find((candidate) => lookOf(toNumberFormat(candidate)!) === look);
  return { format: format ?? { type: "custom", code }, ...(look === lookOf("0") && { isPlainInteger: true }) };
}

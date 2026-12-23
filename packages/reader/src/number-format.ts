import type { NumericFormat } from "@xlsx-copilot/core";

export interface ReadFormat {
  /** Ausente no formato Geral, e nos que não temos equivalente. */
  format?: NumericFormat;
  /** O formato mostra horas, que o nosso não mostra. */
  hasTime?: true;
  /** `0`: sem casas e sem separador de milhar, comum em anos e códigos. */
  isPlainInteger?: true;
  /** O nosso mostra o número de um jeito diferente do original. */
  isApproximate?: true;
}

/** Formatos que o arquivo cita só pelo número, sem escrever o código. */
const BUILT_IN: Record<number, string> = {
  1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy h:mm",
  37: "#,##0", 38: "#,##0", 39: "#,##0.00", 40: "#,##0.00", 41: "#,##0", 43: "#,##0.00", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0",
  // Estes usam a moeda do computador. O aplicativo é em português, então é o real.
  5: "R$ #,##0", 6: "R$ #,##0", 7: "R$ #,##0.00", 8: "R$ #,##0.00", 42: "R$ #,##0", 44: "R$ #,##0.00",
};

/** Traduz um formato de número do Excel para o mais parecido entre os nossos. */
export function readNumberFormat(id: number, custom: ReadonlyMap<number, string>): ReadFormat {
  const code = custom.get(id) ?? BUILT_IN[id];
  return code === undefined ? {} : translate(code);
}

function translate(code: string): ReadFormat {
  let literal = "";
  const body = firstSection(code)
    // `[h]` conta horas além de 24. Os outros colchetes são cor, condição ou moeda.
    .replace(/\[(h+|m+|s+)\]/gi, "$1")
    .replace(/\[\$([^\]-]*)[^\]]*\]/g, (_, symbol: string) => ((literal += symbol), ""))
    .replace(/\[[^\]]*\]/g, "")
    .replace(/"([^"]*)"|\\(.)/g, (_, quoted?: string, escaped?: string) => ((literal += quoted ?? escaped ?? ""), ""))
    // `_x` deixa um espaço da largura de x, e `*x` repete x até encher a célula.
    .replace(/[_*]./g, "")
    .trim();

  if (body === "@" || (/^(general)?$/i.test(body) && literal.trim() === "")) return {};
  if (/[ymdhs]/i.test(body.replace(/general/i, ""))) return translateDate(body);

  const decimals = Math.min(/\.([0#?]+)/.exec(body)?.[1]?.length ?? 0, 10);
  const symbols = literal + body.replace(/[#0?.,%]/g, "");
  if (body.includes("%")) return { format: { type: "percent", decimals } };
  if (symbols.includes("R$")) return { format: { type: "currency", currency: "BRL", decimals } };
  if (symbols.includes("€")) return { format: { type: "currency", currency: "EUR", decimals } };
  if (symbols.includes("$")) return { format: { type: "currency", currency: "USD", decimals } };

  // Frações e notação científica não têm equivalente.
  if (/[/eE]/.test(body)) return { isApproximate: true };
  const hasText = symbols.replace(/[\s()+-]/g, "") !== "";
  const [integers = ""] = body.split(".");
  const isSpecial = hasText || /0{2}/.test(integers.replaceAll(",", "")) || /,(?![#0?])/.test(body);
  if (isSpecial) return { ...(decimals > 0 && { format: { type: "number", decimals } }), isApproximate: true };
  if (decimals === 0 && !body.includes(",")) return { isPlainInteger: true };
  return { format: { type: "number", decimals } };
}

function translateDate(body: string): ReadFormat {
  const hasTime = /[hs]/i.test(body);
  const isDate = /[yd]/i.test(body) || !hasTime;
  return {
    ...(isDate && { format: { type: "date" } }),
    ...(hasTime && { hasTime }),
    ...(isDate && !(/d/i.test(body) && /m/i.test(body) && /y/i.test(body)) && { isApproximate: true }),
  };
}

/** O código pode ter partes para positivos, negativos e zero, separadas por `;`. */
function firstSection(code: string): string {
  return /^(?:"[^"]*"|\\.|\[[^\]]*\]|[^;"\\[])*/.exec(code)![0];
}

import { toNumberFormat, type NumericFormat } from "@xlsx-copilot/core";

const custom = (code: string): NumericFormat => ({ type: "custom", code });

const ACCOUNTING = '_-"R$"* #,##0.00_-;-"R$"* #,##0.00_-;_-"R$"* "-"??_-;_-@_-';

/** Os formatos da lista da faixa de opções. */
export const QUICK_FORMATS: Record<string, { label: string; format: NumericFormat | null }> = {
  general: { label: "Geral", format: null },
  number: { label: "Número", format: { type: "number", decimals: 2 } },
  BRL: { label: "Moeda (R$)", format: { type: "currency", currency: "BRL" } },
  USD: { label: "Moeda ($)", format: { type: "currency", currency: "USD" } },
  EUR: { label: "Moeda (€)", format: { type: "currency", currency: "EUR" } },
  accounting: { label: "Contábil", format: custom(ACCOUNTING) },
  percent: { label: "Porcentagem", format: { type: "percent" } },
  date: { label: "Data", format: { type: "date" } },
  longDate: { label: "Data por extenso", format: custom('dddd, d "de" mmmm "de" yyyy') },
  time: { label: "Hora", format: custom("hh:mm") },
  dateTime: { label: "Data e hora", format: custom("dd/mm/yyyy hh:mm") },
  duration: { label: "Total de horas", format: custom("[h]:mm") },
  fraction: { label: "Fração", format: custom("# ?/?") },
  scientific: { label: "Científico", format: custom("0.00E+00") },
};

/** O item da lista que corresponde ao formato de uma célula, ou `custom` se nenhum for igual. */
export function quickFormatOf(format: NumericFormat | undefined): string {
  if (!format) return "general";
  if (format.type === "currency") return format.currency;
  if (format.type !== "custom") return format.type;
  return Object.keys(QUICK_FORMATS).find((id) => {
    const quick = QUICK_FORMATS[id]!.format;
    return quick?.type === "custom" && quick.code === format.code;
  }) ?? "custom";
}

/** Códigos prontos do painel de formatos. */
export const FORMAT_CODES: { label: string; isMoment?: true; codes: string[] }[] = [
  {
    label: "Números",
    codes: ["0", "0.00", "#,##0", "#,##0.00", "#,##0.00;[Red]-#,##0.00", "#,##0.00;(#,##0.00)", '#,##0," mil"', '#,##0.0,," mi"', "0.00E+00", "# ??/??"],
  },
  { label: "Unidades e códigos", codes: ['0.0" kg"', '0" un."', '[=1]0" dia";0" dias"', "00000-000", '000"."000"."000-00', '00"."000"."000"/"0000-00', "(00) 00000-0000"] },
  { label: "Datas", isMoment: true, codes: ["dd/mm/yyyy", "dd/mm/yy", "d-mmm-yy", "mmm/yy", 'mmmm "de" yyyy', 'd "de" mmmm "de" yyyy', "ddd, dd/mm", "dddd"] },
  { label: "Horas", isMoment: true, codes: ["hh:mm", "hh:mm:ss", "h:mm AM/PM", "[h]:mm", "[h]:mm:ss", "mm:ss.0", "dd/mm/yyyy hh:mm", "dd/mm/yyyy hh:mm:ss"] },
];

/** O código que descreve qualquer formato, para continuar a partir dele. */
export const codeOfFormat = (format: NumericFormat | undefined): string => (format && toNumberFormat(format)) ?? "General";

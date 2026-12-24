import {
  columnLetter,
  EXCEL,
  formatAddress,
  formatLines,
  formatRange,
  groupLines,
  formatValue,
  isError,
  MAX_MERGED_CELLS,
  momentParts,
  serialToDate,
  toNumberFormat,
  type Area,
  type CellValue,
  type FreeCell,
  type SheetSpec,
} from "@xlsx-copilot/core";
import { translateFormula } from "./formulas.ts";
import { cutText, type LossCell, type LossCode, type LossList } from "./losses.ts";
import { usableNames } from "./names.ts";
import { translateConditions, translateValidations } from "./rules.ts";
import type { RawWorkbook } from "./raw.ts";
import { damaged } from "./read-error.ts";
import type { ReadStyle } from "./styles.ts";
import type { RawCell, RawSheet } from "./worksheet.ts";

const range = (from: number, to: number): number[] => Array.from({ length: Math.max(to - from + 1, 0) }, (_, index) => from + index);

/** O teto do documento para cada aba. */
const MAX_MERGES = 10_000;
/** Dias entre as duas origens de data do Excel: a do Windows e a dos Macs antigos. */
const DAYS_FROM_1904 = 1462;

/** Traduz as células cruas de uma aba, de qualquer formato, para as do nosso documento. */
export class SheetTranslator {
  readonly #sheetNames: readonly string[];
  readonly #index: number;
  readonly #dayOffset: number;
  readonly #parts: RawWorkbook;
  readonly #names: ReadonlyMap<string, string>;
  readonly #losses: LossList;
  readonly #results: Map<string, CellValue>;

  constructor(sheetNames: readonly string[], index: number, parts: RawWorkbook, losses: LossList, results: Map<string, CellValue>) {
    this.#sheetNames = sheetNames;
    this.#index = index;
    this.#dayOffset = parts.uses1904 ? DAYS_FROM_1904 : 0;
    this.#parts = parts;
    this.#names = usableNames(parts.names, sheetNames[index]!);
    this.#losses = losses;
    this.#results = results;
  }

  read({ cells: rawCells, columns, rowHeights: heights, merges, frozen, features, hiddenRows, hiddenColumns, filter, conditions, validations }: RawSheet): SheetSpec {
    const { accepted, covered } = this.#readMerges(merges);
    for (const [feature, count] of features) {
      // Só os gráficos são contados na mensagem.
      for (let left = feature === "chartBinary" ? count : 1; left > 0; left--) this.#losses.add(feature as LossCode);
    }

    const cells: Record<string, FreeCell> = {};
    let lastColumn = 0;
    let lastRow = 0;
    for (const raw of rawCells) {
      if (raw.row > EXCEL.maxRows || raw.col > EXCEL.maxColumns) continue;
      const address = formatAddress(raw);
      let cell = this.#readCell(raw, address);
      if (covered.has(address)) {
        if (cell.value !== undefined || cell.formula !== undefined) this.#losses.add("mergedContent", { sheet: this.#index, row: raw.row, col: raw.col });
        // Da célula escondida só interessa a borda, que aparece na ponta da área.
        this.#results.delete(`${this.#index}!${address}`);
        const { borders, borderLines } = cell.style ?? {};
        cell = borders ? { style: { borders, ...(borderLines && { borderLines }) } } : {};
      }
      if (Object.keys(cell).length === 0) continue;
      cells[address] = cell;
      lastColumn = Math.max(lastColumn, raw.col);
      lastRow = Math.max(lastRow, raw.row);
    }
    for (const { bottom, right } of accepted) {
      lastColumn = Math.max(lastColumn, right);
      lastRow = Math.max(lastRow, bottom);
    }

    const columnWidths: Record<string, number> = {};
    for (const { from, to, width } of columns) {
      if (!Number.isFinite(width)) continue;
      // O arquivo costuma repetir a última largura até o fim da planilha.
      for (let col = Math.max(from, 1); col <= Math.min(to, lastColumn); col++) columnWidths[columnLetter(col)] = Math.min(Math.max(width, 1), 255);
    }
    const rowHeights: Record<string, number> = {};
    for (const [row, height] of heights) if (row <= lastRow && Number.isFinite(height)) rowHeights[row] = Math.min(Math.max(height, 1), 409);
    // Esconder tudo depois do conteúdo é comum, e guardaria um milhão de linhas vazias.
    const last = Math.max(lastRow, filter?.area.top ?? 0);
    const hidden = {
      rows: groupLines([...hiddenRows].filter((row) => row <= last)).map((lines) => formatLines(lines, "row")),
      columns: groupLines(hiddenColumns.flatMap(({ from, to }) => range(Math.max(from, 1), Math.min(to, lastColumn)))).map((lines) => formatLines(lines, "col")),
    };
    const translate = (formula: string) => translateFormula(formula, this.#sheetNames[this.#index]!, this.#sheetNames, this.#names);
    const { styles, isSimplified, theme } = this.#parts.ruleLooks ?? { styles: [], isSimplified: false, theme: [] };
    const formats = translateConditions(conditions, styles, theme, translate);
    const checks = translateValidations(validations, translate);
    if (formats.isMissing) this.#losses.add("conditionalFormatting");
    if (checks.isMissing) this.#losses.add("dataValidation");
    if (formats.isSimplified || (isSimplified && conditions.length > 0)) this.#losses.add("conditionalLook");
    const rows = Math.min(Math.trunc(frozen.rows) || 0, 1000);
    const cols = Math.min(Math.trunc(frozen.cols) || 0, 100);
    return {
      name: this.#sheetNames[this.#index]!,
      blocks: [],
      cells,
      columnWidths,
      ...(Object.keys(rowHeights).length > 0 && { rowHeights }),
      ...(accepted.length > 0 && { merges: accepted.map(formatRange) }),
      ...((rows > 0 || cols > 0) && { frozen: { rows, cols } }),
      ...((hidden.rows.length > 0 || hidden.columns.length > 0) && { hidden }),
      // O que ele mostra só dá para saber com as células prontas: veja `restoreFilters`.
      ...(filter && { filter: { range: formatRange(filter.area), columns: {} } }),
      ...(formats.rules.length > 0 && { conditionalFormats: formats.rules }),
      ...(checks.rules.length > 0 && { validations: checks.rules }),
    };
  }

  /** Fica com as áreas que o nosso documento aceita e lista as células que elas escondem. */
  #readMerges(merges: readonly Area[]): { accepted: Area[]; covered: Set<string> } {
    const accepted: Area[] = [];
    const taken = new Set<string>();
    const covered = new Set<string>();
    for (const area of merges) {
      const { top, left, bottom, right } = area;
      const size = (bottom - top + 1) * (right - left + 1);
      if (size === 1) continue;
      const addresses: string[] = [];
      if (accepted.length < MAX_MERGES && taken.size + size <= MAX_MERGED_CELLS) {
        for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) addresses.push(formatAddress({ row, col }));
      }
      if (addresses.length === 0 || addresses.some((address) => taken.has(address))) {
        this.#losses.add("merge", { sheet: this.#index, row: top, col: left });
        continue;
      }
      accepted.push(area);
      for (const address of addresses) taken.add(address);
      for (const address of addresses.slice(1)) covered.add(address);
    }
    return { accepted, covered };
  }

  #readCell(raw: RawCell, address: string): FreeCell {
    const place: LossCell = { sheet: this.#index, row: raw.row, col: raw.col };
    const { style, number, isSimplified } = this.#parts.styles[raw.styleIndex] ?? { number: {}, isSimplified: false };
    const value = this.#readValue(raw, place);
    const look: FreeCell = style ? { style: { ...style } } : {};
    if (isSimplified) this.#losses.add("appearance", place);

    // Alguns programas gravam VERDADEIRO e FALSO como uma fórmula sem conta nenhuma.
    const isConstant = typeof value === "boolean" && /^(TRUE|FALSE)(\(\))?$/i.test(raw.formula ?? "");
    if (raw.formula !== undefined && !isConstant) {
      const translated = raw.isArray ? { loss: "formulaOther" as const } : translateFormula(raw.formula, this.#sheetNames[this.#index]!, this.#sheetNames, this.#names);
      if ("formula" in translated) {
        if (value !== undefined) this.#results.set(`${this.#index}!${address}`, value);
        if (number.isUnknown) this.#losses.add("numberFormat", place);
        return { formula: translated.formula, ...(number.format && { format: number.format }), ...look };
      }
      if (value === undefined) {
        this.#losses.add("formulaNoResult", place);
        return { value: raw.formula === "" ? "#N/D" : `=${raw.formula}`, ...look };
      }
      this.#losses.add(translated.loss, place, translated.detail);
    }

    if (value === undefined || value === null || value === "") {
      // Mantém o formato de células vazias, para o que ainda vai ser digitado.
      return { ...(number.format && { format: number.format }), ...look };
    }
    if (isError(value)) {
      if (raw.formula === undefined) this.#losses.add("errorValue", place);
      return { value: value.error, ...look };
    }
    if (typeof value !== "number") {
      // Um formato pode mudar também os textos, como `@" *"`, ou esconder tudo, como `;;;`.
      const { format } = number;
      const isChanged = typeof value === "string" && format?.type === "custom" && formatValue(value, format.code).text.trim() !== value.trim();
      return { value, ...(isChanged && { format }), ...look };
    }
    return { ...this.#readNumber(value, number, place), ...look };
  }

  #readNumber(value: number, { format, isPlainInteger, isUnknown }: ReadStyle["number"], place: LossCell): FreeCell {
    if (isUnknown) this.#losses.add("numberFormat", place);
    // Sem formato, anos e códigos ficam mais simples de editar.
    if (!format || (isPlainInteger && Number.isInteger(value) && Math.abs(value) < 1e10)) return { value };
    if (format.type !== "date") return { value, format };
    const date = Number.isInteger(value) ? serialToDate(value) : null;
    // Nossas datas não guardam a hora: com ela, o valor continua sendo um número.
    return date === null ? { value, format: { type: "custom", code: toNumberFormat(format)! } } : { value: date, format };
  }

  /** `undefined` é uma célula sem valor gravado. */
  #readValue({ type, value, styleIndex }: RawCell, place: LossCell): CellValue | undefined {
    if (value === undefined) return undefined;
    switch (type) {
      case "s": {
        const text = this.#parts.texts[Number(value)];
        if (text === undefined) throw damaged();
        if (this.#parts.formatted.has(Number(value))) this.#losses.add("richText", place);
        return cutText(text, place, this.#losses);
      }
      case "str":
      case "inlineStr":
        return cutText(value, place, this.#losses);
      case "b":
        return value === "1" || value === "true";
      case "e":
        return { error: value as "#N/A" };
      case "d":
        // Data por extenso, permitida pelo formato e gravada por poucos programas.
        return value;
      default: {
        const number = Number(value);
        if (value.trim() === "" || !Number.isFinite(number)) return undefined;
        const days = this.#dayOffset > 0 && momentParts(this.#parts.styles[styleIndex]?.number.format)?.date ? number + this.#dayOffset : number;
        // Além de 15 dígitos o Excel não garante o valor, e o nosso formato recusa.
        return Number.isInteger(days) ? Number(days.toPrecision(15)) : days;
      }
    }
  }
}

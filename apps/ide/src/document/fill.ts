import { adjustFormula, dateToSerial, momentParts, serialToDate, type Area } from "@xlsx-copilot/core";
import { EMPTY_CLIP, type ClipCell } from "./clip.ts";
import { PLAIN, toEditText } from "./input.ts";

const MONTHS = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const WEEKDAYS = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"];
/** Nomes que têm uma ordem conhecida, inteiros e abreviados. */
const NAME_LISTS = [MONTHS, WEEKDAYS, WEEKDAYS.map((day) => day.replace("-feira", "")), MONTHS.map((month) => month.slice(0, 3)), WEEKDAYS.map((day) => day.slice(0, 3))];

/**
 * Calcula o que a alça de preenchimento grava. Continua sequências de números,
 * datas e textos com número no fim, e copia o resto. As fórmulas se ajustam.
 *
 * @param source células de origem, linha por linha.
 * @param target área a preencher, encostada na origem, acima, abaixo ou ao lado.
 */
export function fillCells(source: readonly (readonly ClipCell[])[], from: Area, target: Area): ClipCell[][] {
  const vertical = target.left === from.left && target.right === from.right;
  const size = vertical ? source.length : source[0]!.length;
  const rows = target.bottom - target.top + 1;
  const cols = target.right - target.left + 1;

  return Array.from({ length: rows }, (_, row) =>
    Array.from({ length: cols }, (_, col) => {
      const line = vertical ? source.map((cells) => cells[col]!) : source[row]!;
      const start = vertical ? from.top : from.left;
      // Distância até a primeira célula de origem. É negativa ao preencher para cima.
      const offset = (vertical ? target.top + row : target.left + col) - start;
      const index = ((offset % size) + size) % size;
      const cell = line[index] ?? EMPTY_CLIP;
      if (cell.cell.formula !== undefined) {
        const shift = offset - index;
        const formula = adjustFormula(cell.cell.formula, { kind: "copy", rows: vertical ? shift : 0, cols: vertical ? 0 : shift });
        return { ...cell, cell: { ...cell.cell, formula } };
      }
      return continueSeries(line, offset, cell, index);
    }),
  );
}

function continueSeries(line: readonly ClipCell[], offset: number, cell: ClipCell, index: number): ClipCell {
  const serials = line.map(({ cell: { value, format } }) =>
    typeof value === "number" ? value : format?.type === "date" && typeof value === "string" ? dateToSerial(value) : null,
  );
  if (serials.every((serial) => serial !== null)) {
    const isDate = cell.cell.format?.type === "date";
    // Um só valor continua dia a dia ou, sem data, de hora em hora.
    const moment = momentParts(cell.cell.format);
    const step = serials.length === 1 ? (moment?.date ? 1 : moment ? 1 / 24 : 0) : serials[1]! - serials[0]!;
    // Só é uma sequência se o passo for o mesmo do começo ao fim.
    const regular = serials.every((serial, position) => position === 0 || Math.abs(serial - serials[position - 1]! - step) < 1e-9);
    if (!regular) return cell;
    const next = Number((serials[0]! + step * offset).toPrecision(15));
    const value = isDate ? serialToDate(next) : next;
    if (value === null) return EMPTY_CLIP;
    return { cell: { ...cell.cell, value }, text: toEditText(value, cell.cell.format ?? PLAIN) };
  }

  const named = continueNames(line, offset);
  if (named !== null) return { cell: { ...cell.cell, value: named }, text: named };

  const match = typeof cell.cell.value === "string" ? /^(.*?)(\d{1,9})$/s.exec(cell.cell.value) : null;
  if (!match) return cell;
  const [, prefix = "", digits = ""] = match;
  const number = Number(digits) + (line.length === 1 ? offset : offset - index);
  if (number < 0) return cell;
  // Mantém os zeros à esquerda: "NF 009" continua em "NF 010".
  const value = `${prefix}${String(number).padStart(digits.length, "0")}`;
  return { cell: { ...cell.cell, value }, text: value };
}

/** Continua meses e dias da semana, com as maiúsculas de quem começou a lista. */
function continueNames(line: readonly ClipCell[], offset: number): string | null {
  const names = line.map(({ cell }) => (typeof cell.value === "string" ? cell.value : ""));
  const first = names[0]!;
  const list = NAME_LISTS.find((list) => names.every((name) => list.includes(name.toLowerCase())));
  if (!list) return null;
  const positions = names.map((name) => list.indexOf(name.toLowerCase()));
  const wrap = (position: number) => ((position % list.length) + list.length) % list.length;
  const step = positions.length === 1 ? 1 : wrap(positions[1]! - positions[0]!);
  if (positions.some((position, index) => wrap(positions[0]! + step * index) !== position)) return null;
  const next = list[wrap(positions[0]! + step * offset)]!;
  if (first === first.toUpperCase()) return next.toUpperCase();
  return first[0] === first[0]!.toUpperCase() ? next[0]!.toUpperCase() + next.slice(1) : next;
}

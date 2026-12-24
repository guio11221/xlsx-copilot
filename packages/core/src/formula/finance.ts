import { finite } from "./convert.ts";
import type { CellError, CellValue } from "./values.ts";

// Juros compostos com as convenções do Excel: o dinheiro que entra é positivo e
// o que sai é negativo. `atStart` diz que se paga no começo de cada período.

const INVALID: CellError = { error: "#NUM!" };

/** PMT: a parcela que paga um empréstimo. */
export function payment(rate: number, periods: number, present: number, future: number, atStart: boolean): CellValue {
  return periods === 0 ? INVALID : finite(paymentOf(rate, periods, present, future, atStart));
}

function paymentOf(rate: number, periods: number, present: number, future: number, atStart: boolean): number {
  if (rate === 0) return -(present + future) / periods;
  const growth = (1 + rate) ** periods;
  return (-rate * (present * growth + future)) / ((growth - 1) * (atStart ? 1 + rate : 1));
}

/** Quanto vale 1 pago em cada período, no fim de todos eles. */
const annuity = (rate: number, periods: number, atStart: boolean): number =>
  rate === 0 ? periods : (((1 + rate) ** periods - 1) / rate) * (atStart ? 1 + rate : 1);

const futureOf = (rate: number, periods: number, paid: number, present: number, atStart: boolean): number =>
  -(present * (1 + rate) ** periods + paid * annuity(rate, periods, atStart));

export const futureValue = (rate: number, periods: number, paid: number, present: number, atStart: boolean): CellValue =>
  finite(futureOf(rate, periods, paid, present, atStart));

export const presentValue = (rate: number, periods: number, paid: number, future: number, atStart: boolean): CellValue =>
  finite(-(future + paid * annuity(rate, periods, atStart)) / (1 + rate) ** periods);

/** IPMT e PPMT: a parte de juros e a parte que abate a dívida em uma parcela. */
export function paymentPart(
  part: "interest" | "principal",
  rate: number,
  period: number,
  periods: number,
  present: number,
  future: number,
  atStart: boolean,
): CellValue {
  if (period < 1 || period > periods) return INVALID;
  const paid = paymentOf(rate, periods, present, future, atStart);
  const owed = futureOf(rate, period - 1, paid, present, atStart);
  // Pagando no começo, a primeira parcela sai antes de haver juros.
  const interest = atStart ? (period === 1 ? 0 : (owed * rate) / (1 + rate)) : owed * rate;
  return finite(part === "interest" ? interest : paid - interest);
}

export function periodCount(rate: number, paid: number, present: number, future: number, atStart: boolean): CellValue {
  if (rate === 0) return paid === 0 ? INVALID : finite(-(present + future) / paid);
  const flow = (paid * (atStart ? 1 + rate : 1)) / rate;
  const ratio = (flow - future) / (flow + present);
  return ratio > 0 && rate > -1 ? finite(Math.log(ratio) / Math.log(1 + rate)) : INVALID;
}

/** RATE: a taxa que faz as parcelas pagarem a dívida. */
export function interestRate(periods: number, paid: number, present: number, future: number, atStart: boolean, guess: number): CellValue {
  if (periods <= 0) return INVALID;
  return findRate((rate) => present * (1 + rate) ** periods + paid * annuity(rate, periods, atStart) + future, guess);
}

/** NPV: o primeiro valor já é descontado de um período. */
export function netPresentValue(rate: number, values: readonly number[]): CellValue {
  if (rate === -1) return { error: "#DIV/0!" };
  return finite(values.reduce((sum, value, index) => sum + value / (1 + rate) ** (index + 1), 0));
}

/** IRR: a taxa em que as entradas valem o mesmo que as saídas. */
export function returnRate(values: readonly number[], guess: number): CellValue {
  if (!values.some((value) => value > 0) || !values.some((value) => value < 0)) return INVALID;
  return findRate((rate) => values.reduce((sum, value, index) => sum + value / (1 + rate) ** index, 0), guess);
}

/**
 * Procura a taxa que zera uma conta. Parte da estimativa e segue a inclinação da
 * curva, que é rápido. Se isso não chegar a lugar nenhum, procura entre -99% e
 * 1000% uma troca de sinal e a cerca dividindo ao meio.
 */
function findRate(balance: (rate: number) => number, guess: number): CellValue {
  if (guess <= -1) return INVALID;
  let rate = guess;
  for (let step = 0; step < 50; step++) {
    const value = balance(rate);
    const slope = (balance(rate + 1e-6) - balance(rate - 1e-6)) / 2e-6;
    const next = rate - value / slope;
    if (!Number.isFinite(next) || next <= -1) break;
    if (Math.abs(next - rate) < 1e-12) return next;
    rate = next;
  }
  let low = -0.99;
  let before = balance(low);
  for (let high = low + 0.01; high <= 10; high += high < 1 ? 0.01 : 0.1) {
    const after = balance(high);
    if (before === 0) return low;
    if (before * after < 0) {
      for (let step = 0; step < 100; step++) {
        const middle = (low + high) / 2;
        if (balance(middle) * before > 0) low = middle;
        else high = middle;
      }
      return (low + high) / 2;
    }
    [low, before] = [high, after];
  }
  return INVALID;
}

export const depreciation = (cost: number, salvage: number, life: number): CellValue =>
  life === 0 ? { error: "#DIV/0!" } : finite((cost - salvage) / life);

/** EFFECT e NOMINAL: a mesma taxa anual, com e sem os juros sobre juros. */
export function convertRate(to: "effective" | "nominal", rate: number, periods: number): CellValue {
  if (rate <= 0 || periods < 1) return INVALID;
  return finite(to === "effective" ? (1 + rate / periods) ** periods - 1 : periods * ((1 + rate) ** (1 / periods) - 1));
}

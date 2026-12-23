/** Um eixo de números: de onde vai a onde, e onde ficam as linhas de grade. */
export interface Scale {
  min: number;
  max: number;
  ticks: number[];
}

/**
 * Escolhe um intervalo de números redondos que cubra os valores.
 *
 * @param fromZero colunas e áreas precisam começar em zero, porque o tamanho
 *   delas é a informação. Em linhas, valores próximos podem ser ampliados.
 * @example createScale([3, 47], true, 5) // de 0 a 50, de 10 em 10
 */
export function createScale(values: Iterable<number>, fromZero: boolean, count: number): Scale {
  let min = Infinity;
  let max = -Infinity;
  for (const value of values) {
    if (value < min) min = value;
    if (value > max) max = value;
  }
  if (min > max) return { min: 0, max: 1, ticks: [0, 1] };
  // A mesma regra do Excel: só foge do zero se os valores variarem pouco.
  if (fromZero || max - min > Math.max(Math.abs(min), Math.abs(max)) / 6) {
    min = Math.min(min, 0);
    max = Math.max(max, 0);
  }
  if (min === max) [min, max] = min === 0 ? [0, 1] : [min - Math.abs(min) * 0.1, max + Math.abs(max) * 0.1];

  const step = niceStep((max - min) / Math.max(count, 1));
  const first = Math.floor(round(min / step));
  let last = Math.ceil(round(max / step));
  // Um respiro para o maior valor não encostar na borda.
  if (max > 0 && last * step - max < (max - min) * 0.02) last++;
  const ticks = Array.from({ length: last - first + 1 }, (_, index) => round((first + index) * step));
  return { min: ticks[0]!, max: ticks.at(-1)!, ticks };
}

/** O menor número da forma 1, 2 ou 5 vezes uma potência de dez que não seja menor que o pedido. */
function niceStep(size: number): number {
  const power = 10 ** Math.floor(Math.log10(size));
  const factor = [1, 2, 5, 10].find((candidate) => candidate * power >= size * 0.999) ?? 10;
  return factor * power;
}

/** Tira o ruído de contas como 0,1 + 0,2. */
const round = (value: number): number => Number(value.toPrecision(12));

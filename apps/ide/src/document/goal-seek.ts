/** O que a busca encontrou: o valor da célula e o resultado que ele dá. */
export interface GoalResult {
  input: number;
  output: number;
  /** Se o resultado chegou à meta. Senão, é o mais perto que se conseguiu. */
  isExact: boolean;
}

/** Cada tentativa recalcula o documento, então o número delas é o que a pessoa espera. */
const MAX_TRIES = 120;

/**
 * Procura o valor de uma célula com que uma fórmula dá o resultado desejado.
 *
 * Começa pelo método da secante, que acerta contas proporcionais de primeira. Se
 * a meta ficar entre duas tentativas, passa a dividir o espaço entre elas, que
 * sempre converge.
 *
 * @param calculate o resultado da fórmula com um valor na célula. `null` se der erro.
 */
export function seekGoal(calculate: (input: number) => number | null, start: number, goal: number): GoalResult | null {
  const tolerance = Math.max(Math.abs(goal), 1) * 1e-9;
  let tries = 0;
  let best: GoalResult | null = null;
  let below: { input: number; miss: number } | null = null;
  let above: { input: number; miss: number } | null = null;
  const attempt = (input: number): number | null => {
    tries++;
    const output = Number.isFinite(input) ? calculate(input) : null;
    if (output === null || !Number.isFinite(output)) return null;
    const miss = output - goal;
    if (!best || Math.abs(miss) < Math.abs(best.output - goal)) best = { input, output, isExact: Math.abs(miss) <= tolerance };
    if (miss <= 0) below = { input, miss };
    if (miss >= 0) above = { input, miss };
    return miss;
  };
  const isDone = () => best?.isExact === true || (below !== null && above !== null);

  const step = Math.max(Math.abs(start) * 0.01, 0.01);
  let previous = { input: start, miss: attempt(start) };
  let current = { input: start + step, miss: isDone() ? previous.miss : attempt(start + step) };
  while (!isDone() && tries < 30 && current.miss !== null && previous.miss !== null && current.miss !== previous.miss) {
    const input: number = current.input - (current.miss * (current.input - previous.input)) / (current.miss - previous.miss);
    previous = current;
    current = { input, miss: attempt(input) };
  }
  // A conta pode não ajudar, como em uma fórmula com degraus. Aí se procura cada vez mais longe, dos dois lados.
  for (let distance = step; !isDone() && tries < 90; distance *= 2) {
    attempt(start + distance);
    if (!isDone()) attempt(start - distance);
  }
  while (!isExact(best) && below && above && tries < MAX_TRIES) {
    const [low, high]: { input: number; miss: number }[] = [below, above];
    const middle = (low!.input + high!.input) / 2;
    // Perto o bastante, a reta entre os dois pontos chega à meta mais rápido que a metade.
    const line = low!.input - (low!.miss * (high!.input - low!.input)) / (high!.miss - low!.miss);
    if (middle === low!.input || middle === high!.input) break;
    if (attempt(tries % 2 === 0 ? line : middle) === null && attempt(middle) === null) break;
  }
  return tidy(best, calculate, tolerance, goal);
}

const isExact = (result: GoalResult | null): boolean => result?.isExact === true;

/** Prefere 1250 a 1250,0000000003, se o resultado continuar certo. */
function tidy(result: GoalResult | null, calculate: (input: number) => number | null, tolerance: number, goal: number): GoalResult | null {
  if (!result?.isExact) return result;
  for (const digits of [0, 2, 4, 6]) {
    const input = Number(result.input.toFixed(digits));
    const output = calculate(input);
    if (output !== null && Math.abs(output - goal) <= tolerance) return { input, output, isExact: true };
  }
  return result;
}

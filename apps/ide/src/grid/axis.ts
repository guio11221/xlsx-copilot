/**
 * Posições das linhas ou das colunas em pixels. A planilha tem milhões delas,
 * então só guarda as que fogem do tamanho padrão.
 */
export class Axis {
  readonly count: number;
  readonly #size: number;
  /** Índices fora do padrão, em ordem, e quanto cada um e os anteriores somam a mais. */
  readonly #indexes: number[];
  readonly #sizes: ReadonlyMap<number, number>;
  readonly #extra: number[];

  constructor(count: number, size: number, sizes: ReadonlyMap<number, number>) {
    this.count = count;
    this.#size = size;
    this.#sizes = sizes;
    this.#indexes = [...sizes.keys()].sort((a, b) => a - b);
    let total = 0;
    this.#extra = this.#indexes.map((index) => (total += sizes.get(index)! - size));
  }

  sizeOf(index: number): number {
    return this.#sizes.get(index) ?? this.#size;
  }

  /** Onde começa a linha ou coluna. A primeira é a 1. */
  startOf(index: number): number {
    // Busca binária: quantos dos tamanhos especiais vêm antes deste.
    let low = 0;
    let high = this.#indexes.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (this.#indexes[middle]! < index) low = middle + 1;
      else high = middle;
    }
    return (index - 1) * this.#size + (low === 0 ? 0 : this.#extra[low - 1]!);
  }

  endOf(index: number): number {
    return this.startOf(index) + this.sizeOf(index);
  }

  /** As linhas ou colunas de um trecho, sem as ocultas, que têm tamanho zero. */
  shown(from: number, to: number): number[] {
    const found: number[] = [];
    for (let index = Math.max(from, 1); index <= to; index++) if (this.sizeOf(index) > 0) found.push(index);
    return found;
  }

  /** Qual linha ou coluna está em uma posição. */
  at(pixel: number): number {
    let low = 1;
    let high = this.count;
    while (low < high) {
      const middle = (low + high + 1) >> 1;
      if (this.startOf(middle) <= pixel) low = middle;
      else high = middle - 1;
    }
    return low;
  }
}

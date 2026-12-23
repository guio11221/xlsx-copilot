const MIN_WIDTH = 9;
/** Acima disso a coluna atrapalha a leitura; o texto longo fica cortado. */
const MAX_WIDTH = 60;
const PADDING = 2;

/** Reúne as larguras das colunas de uma aba, que podem ser divididas por vários blocos. */
export class ColumnWidths {
  readonly #automatic = new Map<number, number>();
  readonly #chosen = new Map<number, number>();

  /** Registra que há um conteúdo deste tamanho na coluna. */
  fit(col: number, length: number): void {
    const width = Math.min(Math.max(length + PADDING, MIN_WIDTH), MAX_WIDTH);
    this.#automatic.set(col, Math.max(width, this.#automatic.get(col) ?? 0));
  }

  /** Largura escolhida pelo usuário. Vale mais que a automática. */
  choose(col: number, width: number): void {
    this.#chosen.set(col, Math.max(width, this.#chosen.get(col) ?? 0));
  }

  /** Largura definida na própria aba. Vale mais que todas. */
  override(col: number, width: number): void {
    this.#chosen.set(col, width);
  }

  resolve(): Map<number, number> {
    return new Map([...this.#automatic, ...this.#chosen]);
  }
}

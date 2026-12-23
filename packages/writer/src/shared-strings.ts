import { escapeCellText, HEADER, MAIN } from "./xml.ts";

/**
 * Os textos das células. No xlsx cada texto diferente é gravado uma vez só, e
 * as células guardam o número dele.
 */
export class SharedStrings {
  readonly #indexes = new Map<string, number>();
  #uses = 0;

  indexOf(text: string): number {
    this.#uses++;
    let index = this.#indexes.get(text);
    if (index === undefined) this.#indexes.set(text, (index = this.#indexes.size));
    return index;
  }

  /** Só pode ser percorrido depois de gravar todas as abas. */
  *xml(): Generator<string> {
    yield `${HEADER}<sst xmlns="${MAIN}" count="${this.#uses}" uniqueCount="${this.#indexes.size}">`;
    // Sem `preserve`, os espaços das pontas e as quebras de linha se perderiam.
    for (const text of this.#indexes.keys()) yield `<si><t${/^\s|\s$|\n/.test(text) ? ' xml:space="preserve"' : ""}>${escapeCellText(text)}</t></si>`;
    yield "</sst>";
  }
}

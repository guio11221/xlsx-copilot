import type { ZipSource } from "@xlsx-copilot/zip";
import { HEADER, RELATIONSHIPS } from "./xml.ts";

const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const OFFICE = "application/vnd.openxmlformats-officedocument";

/** Uma ligação de uma parte com outra. O id é único dentro da parte que liga. */
export interface Relationship {
  id: string;
  type: "officeDocument" | "worksheet" | "styles" | "sharedStrings" | "drawing" | "chart" | "customXml";
  target: string;
}

/**
 * As partes de um xlsx, na ordem em que são gravadas.
 *
 * O Excel só acha uma parte se ela estiver em dois lugares: no arquivo de
 * relações de quem a usa e na lista de tipos. Aqui as duas coisas andam juntas.
 */
export class Package {
  readonly #parts: ZipSource[] = [];
  readonly #types: string[] = [];

  /** @param type o fim do tipo, como `drawing` */
  add(path: string, type: string, content: ZipSource["content"], relationships: readonly Relationship[] = []): void {
    this.#parts.push({ path, content });
    this.#types.push(`<Override PartName="/${path}" ContentType="${OFFICE}.${type}+xml"/>`);
    this.link(path, relationships);
  }

  /** Uma parte de tipo comum, que não entra na lista: vale o tipo de todo arquivo .xml. */
  attach(path: string, content: ZipSource["content"]): void {
    this.#parts.push({ path, content });
  }

  /** @param path a parte que usa as outras. Vazio é o arquivo inteiro. */
  link(path: string, relationships: readonly Relationship[]): void {
    if (relationships.length === 0) return;
    const slash = path.lastIndexOf("/") + 1;
    const links = relationships.map(({ id, type, target }) => `<Relationship Id="${id}" Type="${RELATIONSHIPS}/${type}" Target="${target}"/>`).join("");
    this.#parts.push({ path: `${path.slice(0, slash)}_rels/${path.slice(slash)}.rels`, content: `${HEADER}<Relationships xmlns="${PACKAGE}/relationships">${links}</Relationships>` });
  }

  /** A lista de tipos vem primeiro, para quem lê o arquivo aos poucos. */
  files(): ZipSource[] {
    const defaults = `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`;
    return [{ path: "[Content_Types].xml", content: `${HEADER}<Types xmlns="${PACKAGE}/content-types">${defaults}${this.#types.join("")}</Types>` }, ...this.#parts];
  }
}

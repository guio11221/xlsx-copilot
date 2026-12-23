import JSZip from "jszip";
import { ReadError } from "./read-error.ts";
import { readXml } from "./xml.ts";

const MB = 1024 * 1024;
const MAX_FILE = 50 * MB;
/** Um arquivo pequeno pode crescer mil vezes ao ser aberto e acabar com a memória. */
const MAX_EXPANDED = 400 * MB;

export interface Relationship {
  type: string;
  path: string;
}

/** O xlsx é um ZIP com vários XML dentro, ligados por arquivos de relações. */
export class Archive {
  readonly names: readonly string[];
  readonly #files = new Map<string, JSZip.JSZipObject>();

  private constructor(zip: JSZip) {
    let expanded = 0;
    for (const file of Object.values(zip.files)) {
      if (file.dir) continue;
      this.#files.set(file.name.replace(/^\//, "").toLowerCase(), file);
      // O JSZip guarda o tamanho, mas não o declara nos tipos.
      expanded += (file as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0;
    }
    if (expanded > MAX_EXPANDED) throw new ReadError("O arquivo é grande demais para ser aberto.");
    this.names = [...this.#files.keys()];
  }

  /** @throws {ReadError} */
  static async open(bytes: Uint8Array): Promise<Archive> {
    if (bytes.length > MAX_FILE) throw new ReadError(`O arquivo tem mais de ${MAX_FILE / MB} MB, o máximo que dá para abrir.`);
    // Este começo identifica o formato antigo, também usado para guardar arquivos com senha.
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
      throw new ReadError("O arquivo está protegido por senha ou é do formato antigo (.xls). No Excel, salve uma cópia sem senha como .xlsx.");
    }
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(bytes);
    } catch {
      throw new ReadError("O arquivo não é uma planilha .xlsx ou está danificado.");
    }
    return new Archive(zip);
  }

  /** Conteúdo de uma parte, ou `null` se ela não existir. */
  async text(path: string): Promise<string | null> {
    const file = this.#files.get(path.toLowerCase());
    if (!file) return null;
    try {
      return (await file.async("string")).replace(/^\uFEFF/, "");
    } catch {
      throw new ReadError("O arquivo está danificado.");
    }
  }

  /** As ligações de uma parte com as outras, pelo id. */
  async relationships(path: string): Promise<Map<string, Relationship>> {
    const slash = path.lastIndexOf("/") + 1;
    const source = await this.text(`${path.slice(0, slash)}_rels/${path.slice(slash)}.rels`);
    const found = new Map<string, Relationship>();
    if (!source) return found;
    readXml(source, {
      open(name, attributes) {
        if (name !== "Relationship") return;
        const { Id = "", Type = "", Target = "", TargetMode } = attributes();
        if (TargetMode === "External") return;
        found.set(Id, { type: Type.slice(Type.lastIndexOf("/") + 1), path: resolve(path.slice(0, slash), Target) });
      },
    });
    return found;
  }
}

/** @example resolve("xl/", "../a.xml") // "a.xml" */
function resolve(folder: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts: string[] = [];
  for (const part of `${folder}${target}`.split("/")) {
    if (part === "..") parts.pop();
    else if (part !== "." && part !== "") parts.push(part);
  }
  return parts.join("/");
}

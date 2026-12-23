import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { basename, dirname } from "node:path";
import type { RecentFile } from "../shared/desktop-api.ts";
import { isSpreadsheet, projectName, writeSafely } from "./files.ts";

interface Entry {
  id: string;
  path: string;
  /** Quando foi aberto ou salvo pela última vez, em milissegundos. */
  usedAt: number;
  pinned: boolean;
}

/** Os fixados não contam: só saem da lista quando o usuário quiser. */
const MAX_UNPINNED = 30;

/**
 * Arquivos abertos ou salvos há pouco. Os caminhos ficam só aqui: a tela recebe
 * um número de identificação e pede para abrir por ele. Assim, uma falha nela
 * não consegue abrir um arquivo que o usuário nunca escolheu.
 */
export class RecentFiles {
  readonly #store: string;
  #entries: Entry[] | null = null;
  /** Uma gravação por vez, na ordem, para a mais antiga não ficar por cima. */
  #writing: Promise<void> = Promise.resolve();

  /** @param store Arquivo em que a lista é guardada. */
  constructor(store: string) {
    this.#store = store;
  }

  /** Os fixados primeiro e, em cada grupo, os mais recentes. */
  async list(): Promise<RecentFile[]> {
    const entries = await this.#load();
    return [...entries]
      .sort((a, b) => Number(b.pinned) - Number(a.pinned) || b.usedAt - a.usedAt)
      .map(({ id, path, usedAt, pinned }) => ({
        id,
        name: projectName(path),
        fileName: basename(path),
        folder: dirname(path),
        kind: isSpreadsheet(path) ? "xlsx" : "project",
        usedAt,
        pinned,
      }));
  }

  async pathOf(id: string): Promise<string | null> {
    return (await this.#load()).find((entry) => entry.id === id)?.path ?? null;
  }

  async add(path: string, usedAt = Date.now()): Promise<void> {
    const entries = await this.#load();
    // O Windows não diferencia maiúsculas nos caminhos.
    const known = entries.find((entry) => entry.path.toLowerCase() === path.toLowerCase());
    const others = entries.filter((entry) => entry !== known);
    await this.#save([{ id: known?.id ?? randomUUID(), path, usedAt, pinned: known?.pinned ?? false }, ...others]);
  }

  async pin(id: string, pinned: boolean): Promise<void> {
    await this.#save((await this.#load()).map((entry) => (entry.id === id ? { ...entry, pinned } : entry)));
  }

  /** Tira da lista. O arquivo continua onde está. */
  async remove(id: string): Promise<void> {
    await this.#save((await this.#load()).filter((entry) => entry.id !== id));
  }

  async #load(): Promise<Entry[]> {
    if (this.#entries) return this.#entries;
    let loaded: Entry[] = [];
    try {
      const content: unknown = JSON.parse(await readFile(this.#store, "utf8"));
      if (Array.isArray(content)) loaded = content.filter(isEntry);
    } catch {
      // Sem a lista, ou com ela estragada, o aplicativo só começa uma nova.
    }
    // Outra chamada pode ter terminado de ler enquanto esta esperava.
    return (this.#entries ??= loaded);
  }

  async #save(entries: Entry[]): Promise<void> {
    const recent = entries.filter(({ pinned }) => !pinned).sort((a, b) => b.usedAt - a.usedAt).slice(0, MAX_UNPINNED);
    const kept = entries.filter((entry) => entry.pinned || recent.includes(entry));
    this.#entries = kept;
    // Perder esta lista não atrapalha o trabalho, então uma falha não interrompe nada.
    this.#writing = this.#writing.then(() => writeSafely(this.#store, JSON.stringify(kept))).catch(() => undefined);
    await this.#writing;
  }
}

function isEntry(value: unknown): value is Entry {
  const { id, path, usedAt, pinned } = (value ?? {}) as Partial<Entry>;
  return typeof id === "string" && typeof path === "string" && typeof usedAt === "number" && typeof pinned === "boolean";
}

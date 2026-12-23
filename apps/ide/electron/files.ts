import { randomUUID } from "node:crypto";
import { constants, copyFile, link, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { basename, dirname, extname, join } from "node:path";
import { parseSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { READABLE_EXTENSIONS } from "@xlsx-copilot/reader";

/** Erro com uma mensagem pronta para o usuário. */
export class FileError extends Error {}

/** @example projectName("C:/docs/Vendas.json") // "Vendas" */
export function projectName(path: string): string {
  return basename(path, extname(path));
}

/**
 * Lê um projeto. Só confere a forma do documento: um projeto com problemas de
 * significado pode ser aberto, para o usuário corrigir.
 * @throws {FileError}
 */
export async function readProject(path: string): Promise<WorkbookSpec> {
  let content: unknown;
  try {
    // Alguns editores do Windows gravam uma marca invisível no começo do arquivo.
    content = JSON.parse((await readFile(path, "utf8")).replace(/^\uFEFF/, ""));
  } catch (error) {
    if (error instanceof SyntaxError) throw new FileError("O arquivo não é um JSON válido.");
    throw new FileError(explain(error));
  }
  const result = parseSpec(content);
  if (result.ok) return result.spec;
  const details = result.problems.slice(0, 5).map(({ path: place, message }) => `• ${place || "documento"}: ${message}`);
  throw new FileError(`O arquivo não é um projeto válido.\n\n${details.join("\n")}`);
}

/** Acima disto a leitura seria recusada de qualquer jeito, e só ocuparia memória. */
const MAX_SPREADSHEET = 50 * 1024 * 1024;

/** Diz se é uma planilha de outro programa, que a tela precisa traduzir. */
export function isSpreadsheet(path: string): boolean {
  return (READABLE_EXTENSIONS as readonly string[]).includes(extname(path).slice(1).toLowerCase());
}

/** Diz se o aplicativo sabe abrir o arquivo, como planilha ou como projeto. */
export function isOpenable(path: string): boolean {
  return isSpreadsheet(path) || extname(path).toLowerCase() === ".json";
}

/**
 * Lê os bytes de uma planilha. Quem a interpreta é a tela, que roda isolada:
 * um arquivo malicioso que explorasse a leitura não alcançaria o disco.
 * @throws {FileError}
 */
export async function readSpreadsheetFile(path: string): Promise<Uint8Array> {
  try {
    if ((await stat(path)).size > MAX_SPREADSHEET) throw new FileError("O arquivo é grande demais: dá para abrir até 50 MB.");
    return new Uint8Array(await readFile(path));
  } catch (error) {
    throw error instanceof FileError ? error : new FileError(explain(error));
  }
}

/** O arquivo do projeto é o próprio WorkbookSpec, o mesmo que a API vai receber. */
export async function writeProject(path: string, spec: WorkbookSpec): Promise<void> {
  await writeSafely(path, `${JSON.stringify(spec, null, 2)}\n`);
}

/**
 * Grava em um arquivo ao lado e só então troca pelo definitivo. Se o programa
 * ou o computador parar no meio, a versão anterior continua inteira.
 * @throws {FileError}
 */
export async function writeSafely(path: string, content: string | Uint8Array): Promise<void> {
  const temporary = `${path}.${randomUUID()}.tmp`;
  try {
    await writeFile(temporary, content);
    await rename(temporary, path);
  } catch (error) {
    await rm(temporary, { force: true });
    throw new FileError(explain(error));
  }
}

/**
 * Grava um .xlsx na pasta de outro arquivo, com o nome dele, sem nunca passar
 * por cima do que já existe: "Vendas.xlsx", "Vendas (2).xlsx"…
 * @returns o caminho usado
 * @throws {FileError}
 */
export async function writeBeside(source: string, bytes: Uint8Array): Promise<string> {
  const folder = dirname(source);
  const temporary = join(folder, `${randomUUID()}.tmp`);
  try {
    await writeFile(temporary, bytes);
    for (let copy = 1; ; copy++) {
      const path = join(folder, `${projectName(source)}${copy === 1 ? "" : ` (${copy})`}.xlsx`);
      if (await claim(temporary, path)) return path;
    }
  } catch (error) {
    throw new FileError(explain(error));
  } finally {
    await rm(temporary, { force: true });
  }
}

/** Dá o nome definitivo ao arquivo pronto. @returns falso se o nome já estiver em uso */
async function claim(temporary: string, path: string): Promise<boolean> {
  try {
    // Renomear apagaria o que existe. Uma ligação falha, sem brecha entre conferir e gravar.
    await link(temporary, path);
    return true;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "EEXIST") return false;
    // Um pendrive não tem ligações. A cópia também se recusa a passar por cima.
    try {
      await copyFile(temporary, path, constants.COPYFILE_EXCL);
      return true;
    } catch (copyError) {
      if ((copyError as NodeJS.ErrnoException).code === "EEXIST") return false;
      throw copyError;
    }
  }
}

function explain(error: unknown): string {
  switch ((error as NodeJS.ErrnoException).code) {
    // No Windows, substituir um arquivo aberto no Excel resulta em um destes.
    case "EBUSY":
    case "EPERM":
    case "EACCES":
      return "Sem acesso ao arquivo. Se ele estiver aberto em outro programa, feche-o e tente de novo.";
    case "ENOSPC":
      return "Não há espaço no disco.";
    case "ENOENT":
      return "O arquivo ou a pasta não existe mais.";
    default:
      return `Não foi possível acessar o arquivo (${(error as Error).message}).`;
  }
}

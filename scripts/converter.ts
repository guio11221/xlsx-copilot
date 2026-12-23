import { mkdir, open, readdir, readFile, stat, unlink } from "node:fs/promises";
import { basename, dirname, extname, join, relative } from "node:path";
import { ConversionError, convertToXlsx, READABLE_EXTENSIONS, type ConversionReport } from "@xlsx-copilot/converter";

/**
 * Converte planilhas de outros formatos em .xlsx:
 *
 *     npm run converter -- arquivo.xls pasta [--saida outra-pasta]
 *
 * Cada .xlsx fica ao lado do original, que não é alterado. De uma pasta, entram
 * também as subpastas.
 */

/** Os de uma pasta. O que já é .xlsx só entra se for citado pelo nome. */
const FROM_FOLDER = new Set<string>(READABLE_EXTENSIONS.filter((extension) => !["xlsx", "txt", "htm", "html"].includes(extension)));
const MAX_BYTES = 50 * 1024 * 1024;

interface Source {
  path: string;
  /** Pasta do arquivo dentro da que foi citada, para repetir na saída. */
  folder: string;
}

const { inputs, output } = readArguments(process.argv.slice(2));
if (inputs.length === 0) {
  console.error("Diga o que converter: npm run converter -- arquivo.xls pasta [--saida outra-pasta]");
  process.exit(1);
}

const sources: Source[] = [];
for (const input of inputs) {
  try {
    sources.push(...(await findSources(input)));
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
    fail(input, "não existe.");
  }
}
let converted = 0;
let changed = 0;
for (const { path, folder } of sources) {
  const name = basename(path, extname(path));
  try {
    if ((await stat(path)).size > MAX_BYTES) throw new ConversionError("O arquivo é grande demais.");
    const { bytes, report } = await convertToXlsx(await readFile(path), { name });
    const target = await writeNew(output ? join(output, folder) : dirname(path), name, bytes);
    converted++;
    if (report.differences.length > 0) changed++;
    print(path, target, report);
  } catch (error) {
    const isExpected = error instanceof ConversionError || (error as NodeJS.ErrnoException).code !== undefined;
    if (!isExpected) throw error;
    // Um arquivo com problema não impede os outros.
    fail(path, (error as Error).message);
  }
}
console.log(`\n${converted} de ${sources.length} convertidos, ${changed} com diferenças.`);

function readArguments(args: readonly string[]): { inputs: string[]; output: string | null } {
  const at = args.indexOf("--saida");
  if (at < 0) return { inputs: [...args], output: null };
  const folder = args[at + 1];
  if (folder === undefined) {
    console.error("Diga a pasta depois de --saida.");
    process.exit(1);
  }
  return { inputs: args.filter((_, index) => index !== at && index !== at + 1), output: folder };
}

async function findSources(input: string): Promise<Source[]> {
  if (!(await stat(input)).isDirectory()) return [{ path: input, folder: "" }];
  const entries = await readdir(input, { recursive: true, withFileTypes: true });
  return entries
    // O Excel cria um arquivo "~$nome" enquanto a planilha está aberta.
    .filter((entry) => entry.isFile() && !entry.name.startsWith("~$") && FROM_FOLDER.has(extname(entry.name).slice(1).toLowerCase()))
    .map((entry) => ({ path: join(entry.parentPath, entry.name), folder: relative(input, entry.parentPath) }))
    .sort((a, b) => a.path.localeCompare(b.path, "pt-BR"));
}

/** Grava sem nunca passar por cima de outro arquivo. @returns o caminho usado */
async function writeNew(folder: string, name: string, bytes: Uint8Array): Promise<string> {
  await mkdir(folder, { recursive: true });
  for (let copy = 1; ; copy++) {
    const path = join(folder, `${name}${copy === 1 ? "" : ` (${copy})`}.xlsx`);
    let file;
    try {
      // "wx" falha se o arquivo existir. Conferir antes deixaria uma brecha entre os dois passos.
      file = await open(path, "wx");
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "EEXIST") continue;
      throw error;
    }
    try {
      await file.writeFile(bytes);
    } catch (error) {
      await file.close();
      await unlink(path);
      throw error;
    }
    await file.close();
    return path;
  }
}

function print(source: string, target: string, { cells, formulas, differences }: ConversionReport): void {
  console.log(`\n${source} → ${target}\n  ${count(cells, "célula")}, ${count(formulas, "fórmula")}${differences.length === 0 ? ", nenhuma diferença encontrada" : ""}`);
  for (const { message, cells: places } of differences) {
    console.log(`  - ${message}`);
    if (places.length > 0) console.log(`    ${places.slice(0, 5).map(({ sheet, cell }) => `${sheet}!${cell}`).join(", ")}${places.length > 5 ? "…" : ""}`);
  }
}

function count(value: number, name: string): string {
  return `${value.toLocaleString("pt-BR")} ${name}${value === 1 ? "" : "s"}`;
}

function fail(path: string, message: string): void {
  console.error(`\n${path}\n  Não convertido: ${message}`);
  process.exitCode = 1;
}

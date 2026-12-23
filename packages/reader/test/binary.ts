import { createZip } from "@xlsx-copilot/zip";

/*
 * Monta arquivos binários do Excel com os bytes exatos que se quer testar. Não
 * usa nada do leitor, para um engano sobre o formato não passar despercebido.
 */

type Part = number[] | Uint8Array;

export const u8 = (value: number): number[] => [value & 0xff];
export const u16 = (value: number): number[] => [value & 0xff, (value >> 8) & 0xff];
export const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16(value >>> 16)];
export const f64 = (value: number): number[] => [...new Uint8Array(new Float64Array([value]).buffer)];
export const utf16 = (text: string): number[] => [...text].flatMap((letter) => u16(letter.charCodeAt(0)));
export const latin1 = (text: string): number[] => [...text].map((letter) => letter.charCodeAt(0));
/** Texto do .xls com o tamanho em um byte. */
export const short = (text: string): number[] => [text.length, 0, ...latin1(text)];
/** Texto do .xlsb. */
export const wide = (text: string): number[] => [...u32(text.length), ...utf16(text)];

const join = (parts: readonly Part[]): Uint8Array<ArrayBuffer> => Uint8Array.from(parts.flatMap((part) => [...part]));

/** Um registro do .xls. */
export const record = (id: number, ...content: Part[]): Uint8Array => {
  const data = join(content);
  return join([u16(id), u16(data.length), data]);
};

const BOF = (type: number) => record(0x0809, u16(0x0600), u16(type), new Uint8Array(12));
const EOF = record(0x0a);

export interface XlsSheet {
  name: string;
  records: Uint8Array[];
  hidden?: boolean;
  /** 0 é uma aba comum, e 2 é uma aba que só tem um gráfico. */
  type?: number;
}

const FONT = record(0x31, u16(220), u16(0), u16(0x7fff), u16(400), u16(0), [0, 0, 0, 0], short("Calibri"));
/** @param format número do formato @param alignment alinhamento e quebra @param sides bordas @param others preenchimento e o resto das bordas */
export const xf = (format = 0, { font = 0, alignment = 0x20, sides = 0, others = 0, fill = 0x20c0 } = {}): Uint8Array =>
  record(0xe0, u16(font), u16(format), u16(1), [alignment, 0, 0, 0], u32(sides), u32(others), u16(fill));

/** Primeiro byte dos registros que vêm depois da lista de abas: textos, a continuação deles, ligações e nomes. */
const AFTER_SHEETS = [0xfc, 0x3c, 0x17, 0x18, 0x23, 0xae];

/** Um .xls completo. Os registros de `globals` entram antes da lista de abas. */
export function buildXls(sheets: XlsSheet[], globals: Uint8Array[] = [xf()], extraFiles: Record<string, Uint8Array> = {}): Uint8Array {
  const body = (positions: number[]) =>
    join([
      BOF(5),
      ...Array.from({ length: 4 }, () => FONT),
      ...globals.filter((entry) => !AFTER_SHEETS.includes(entry[0]!)),
      ...sheets.map(({ name, hidden, type = 0 }, index) => record(0x85, u32(positions[index] ?? 0), [hidden ? 1 : 0, type], short(name))),
      ...globals.filter((entry) => AFTER_SHEETS.includes(entry[0]!)),
      EOF,
    ]);
  const contents = sheets.map(({ records, type }) => join([BOF(type === 2 ? 0x20 : 0x10), ...records, EOF]));
  let position = body([]).length;
  const positions = contents.map(({ length }) => (position += length) - length);
  return buildCompound({ Workbook: join([body(positions), ...contents]), ...extraFiles });
}

const SECTOR = 512;
const END = 0xfffffffe;
const FREE = 0xffffffff;

/** O sistema de arquivos dentro do .xls, com setores de 512 bytes. */
export function buildCompound(files: Record<string, Uint8Array>): Uint8Array {
  const names = Object.keys(files);
  // Completar até 4096 evita a área separada dos arquivos pequenos, testada à parte.
  const contents = names.map((name) => pad(files[name]!, Math.max(8, Math.ceil(files[name]!.length / SECTOR)) * SECTOR));
  const table: number[] = [];
  const chain = (sectors: number) => {
    const start = table.length;
    for (let index = 0; index < sectors; index++) table.push(index === sectors - 1 ? END : start + index + 1);
    return start;
  };
  const starts = contents.map(({ length }) => chain(length / SECTOR));
  const entries = [
    entry("Root Entry", 5, END, 0, { child: names.length > 0 ? 1 : FREE }),
    ...names.map((name, index) => entry(name, 2, starts[index]!, contents[index]!.length, { right: index + 2 <= names.length ? index + 2 : FREE })),
  ];
  const directory = pad(join(entries), Math.ceil(entries.length / 4) * SECTOR);
  const directoryStart = chain(directory.length / SECTOR);
  const tableStart = table.length;
  const tableSectors = Math.ceil((table.length + 8) / 128);
  for (let index = 0; index < tableSectors; index++) table.push(0xfffffffd);
  while (table.length % 128 !== 0) table.push(FREE);
  const header = [
    [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], new Uint8Array(16), u16(0x3e), u16(3), u16(0xfffe), u16(9), u16(6), new Uint8Array(6), u32(0),
    u32(tableSectors), u32(directoryStart), u32(0), u32(4096), u32(END), u32(0), u32(END), u32(0),
    ...Array.from({ length: 109 }, (_, index) => u32(index < tableSectors ? tableStart + index : FREE)),
  ];
  return join([...header, ...contents, directory, ...table.map(u32)]);
}

function entry(name: string, type: number, start: number, size: number, { child = FREE, right = FREE } = {}): Uint8Array {
  return join([pad(Uint8Array.from(utf16(name)), 64), u16((name.length + 1) * 2), [type, 1], u32(FREE), u32(right), u32(child), new Uint8Array(36), u32(start), u32(size), u32(0)]);
}

function pad(bytes: Uint8Array, length: number): Uint8Array {
  const padded = new Uint8Array(length);
  padded.set(bytes);
  return padded;
}

/** Um registro do .xlsb. O número e o tamanho usam sete bits por byte. */
export const brt = (id: number, ...content: Part[]): Uint8Array => {
  const data = join(content);
  return join([id < 128 ? [id] : [(id & 0x7f) | 0x80, id >> 7], variable(data.length), data]);
};

function variable(value: number): number[] {
  return value < 128 ? [value] : [(value & 0x7f) | 0x80, ...variable(value >> 7)];
}

interface XlsbParts {
  sheets: { name: string; records: Uint8Array[]; hidden?: boolean }[];
  /** Registros da pasta de trabalho, depois da lista de abas. */
  workbook?: Uint8Array[];
  styles?: Uint8Array[];
  strings?: string[];
}

/** Um .xlsb completo, que também abre em outros programas. */
export async function buildXlsb({ sheets, workbook = [], styles = [], strings = [] }: XlsbParts): Promise<Uint8Array> {
  const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const relationships = (items: [string, string, string][]) =>
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`).join("")}</Relationships>`;
  const types = [["workbook.bin", "sheet.binary.macroEnabled.main"], ["styles.bin", "styles"], ["sharedStrings.bin", "sharedStrings"], ...sheets.map((_, index) => [`worksheets/sheet${index + 1}.bin`, "worksheet"])];
  return createZip([
    { path: "[Content_Types].xml", content: `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>${types.map(([part, type]) => `<Override PartName="/xl/${part}" ContentType="application/vnd.ms-excel.${type}"/>`).join("")}</Types>` },
    { path: "_rels/.rels", content: relationships([["rId1", "officeDocument", "xl/workbook.bin"]]) },
    { path: "xl/_rels/workbook.bin.rels", content: relationships([...sheets.map((_, index): [string, string, string] => [`s${index + 1}`, "worksheet", `worksheets/sheet${index + 1}.bin`]), ["t", "sharedStrings", "sharedStrings.bin"], ["y", "styles", "styles.bin"]]) },
    { path: "xl/workbook.bin", content: join([brt(131), brt(143), ...sheets.map(({ name, hidden }, index) => brt(156, u32(hidden ? 1 : 0), u32(index + 1), wide(`s${index + 1}`), wide(name))), brt(144), ...workbook, brt(132)]) },
    { path: "xl/styles.bin", content: join([brt(278), ...styles, brt(279)]) },
    { path: "xl/sharedStrings.bin", content: join([brt(159, u32(strings.length), u32(strings.length)), ...strings.map((text) => brt(19, [0], wide(text))), brt(160)]) },
    ...sheets.map(({ records }, index) => ({ path: `xl/worksheets/sheet${index + 1}.bin`, content: join([brt(129), ...records, brt(130)]) })),
  ]);
}

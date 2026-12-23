import type { Archive } from "../archive.ts";
import { decodeFormula, prefixOf, type FormulaContext, type FormulaFormat } from "../binary/formula.ts";
import type { LossList } from "../losses.ts";
import type { DefinedName, RawWorkbook } from "../raw.ts";
import { damaged } from "../read-error.ts";
import { cleanText } from "../text.ts";
import { formulaParts, readRecords, wideText } from "./records.ts";
import { readXlsbStyles } from "./styles.ts";
import { readXlsbSheet } from "./worksheet.ts";

/** Fórmulas do .xlsb: planilhas do tamanho atual, com os textos em dois bytes por letra. */
const XLSB_FORMULAS: FormulaFormat = { rows: 1_048_576, columns: 16_384, row: (reader) => reader.u32(), text: (reader) => reader.text(reader.u16(), true) };

/** Lê um .xlsb, a "Pasta de Trabalho Binária" do Excel: o mesmo pacote do .xlsx, com registros no lugar do XML. */
export async function readXlsb(archive: Archive, path: string, theme: readonly string[], losses: LossList): Promise<RawWorkbook> {
  const source = await archive.bytes(path);
  if (!source) throw damaged();
  const relationships = await archive.relationships(path);
  /** Todas as abas, porque as fórmulas contam também as que não têm células. */
  const allNames: string[] = [];
  const sheets: { name: string; path: string }[] = [];
  const names: { name: string; tokens: Uint8Array; sheet: number }[] = [];
  const sources: { isOwn: boolean }[] = [];
  const links: { source: number; first: number; last: number }[] = [];
  let uses1904 = false;

  for (const { id, reader } of readRecords(source)) {
    switch (id) {
      case 153:
        uses1904 = (reader.u32() & 1) !== 0;
        break;
      case 156: {
        const isHidden = reader.u32() !== 0;
        reader.skip(4);
        const target = relationships.get(wideText(reader));
        const name = wideText(reader);
        allNames.push(name);
        if (target?.type === "chartsheet") losses.add("chart");
        if (target?.type !== "worksheet") break;
        if (isHidden) losses.add("hidden");
        sheets.push({ name, path: target.path });
        break;
      }
      case 357:
      case 358:
        sources.push({ isOwn: true });
        break;
      case 355:
      case 667:
        sources.push({ isOwn: false });
        break;
      case 362: {
        const count = reader.u32();
        for (let index = 0; index < count; index++) links.push({ source: reader.u32(), first: reader.u32(), last: reader.u32() });
        break;
      }
      case 39: {
        reader.skip(5);
        const sheet = reader.u32();
        names.push({ sheet: sheet === 0xffffffff ? -1 : sheet, name: wideText(reader), tokens: formulaParts(reader).tokens });
        break;
      }
    }
  }

  const context: FormulaContext = {
    format: XLSB_FORMULAS,
    sheetPrefix(index) {
      const link = links[index];
      return link && sources[link.source]?.isOwn ? prefixOf(allNames, link.first, link.last) : null;
    },
    name: (index) => names[index - 1]?.name ?? null,
    externalName: (link, index) => (sources[links[link]?.source ?? -1]?.isOwn ? (names[index - 1]?.name ?? null) : null),
  };

  const styles = await archive.bytes(findPart(relationships, "styles"));
  const strings = await archive.bytes(findPart(relationships, "sharedStrings"));
  return {
    sheets: sheets.map(({ name, path: sheetPath }) => ({
      name,
      path: sheetPath,
      async read() {
        const sheet = await archive.bytes(sheetPath);
        if (!sheet) throw damaged();
        return readXlsbSheet(sheet, context);
      },
    })),
    uses1904,
    names: names.flatMap(({ name, sheet, tokens }): DefinedName[] => {
      const formula = name.startsWith("_xl") || tokens.length === 0 ? null : decodeFormula(tokens, { row: 1, col: 1 }, context);
      return formula === null ? [] : [{ name, formula, ...(sheet >= 0 && { sheet: allNames[sheet] ?? "" }) }];
    }),
    styles: styles ? readXlsbStyles(styles, theme) : [],
    ...readTexts(strings),
  };
}

function findPart(relationships: Awaited<ReturnType<Archive["relationships"]>>, type: string): string {
  return [...relationships.values()].find((relationship) => relationship.type === type)?.path ?? "";
}

function readTexts(bytes: Uint8Array | null): { texts: string[]; formatted: Set<number> } {
  const texts: string[] = [];
  const formatted = new Set<number>();
  if (!bytes) return { texts, formatted };
  for (const { id, reader } of readRecords(bytes)) {
    if (id !== 19) continue;
    if (reader.u8() & 1) formatted.add(texts.length);
    texts.push(cleanText(wideText(reader)));
  }
  return { texts, formatted };
}

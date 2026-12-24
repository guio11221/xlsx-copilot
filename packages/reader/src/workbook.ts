import type { Archive } from "./archive.ts";
import type { LossList } from "./losses.ts";
import type { DefinedName, RawWorkbook } from "./raw.ts";
import { damaged, ReadError } from "./read-error.ts";
import { readRuleLooks, readStyles } from "./styles.ts";
import { decodeText, readSharedStrings } from "./text.ts";
import { readWorksheet } from "./worksheet.ts";
import { isTrue, readXml } from "./xml.ts";

/** Lê a pasta de trabalho de um .xlsx. `path` é a parte principal dela no arquivo. */
export async function readXlsx(archive: Archive, path: string, theme: string[], losses: LossList): Promise<RawWorkbook> {
  const source = await archive.text(path);
  if (!source) throw new ReadError("O arquivo não é uma planilha .xlsx.");
  const relationships = await archive.relationships(path);

  const sheets: RawWorkbook["sheets"] = [];
  /** Todas as abas, porque os nomes as citam pela posição, contando também as que são só um gráfico. */
  const allNames: string[] = [];
  const names: (Omit<DefinedName, "sheet"> & { index: string | undefined })[] = [];
  let uses1904 = false;
  let isInName = false;
  readXml(source, {
    open(tag, attributes) {
      if (tag === "workbookPr") uses1904 = isTrue(attributes().date1904);
      if (tag === "definedName") {
        const { name = "", localSheetId } = attributes();
        names.push({ name, formula: "", index: localSheetId });
        isInName = true;
      }
      if (tag !== "sheet") return;
      const { name = "", id = "", state } = attributes();
      allNames.push(name);
      const target = relationships.get(id);
      // Uma aba que é só um gráfico não tem células.
      if (target?.type === "chartsheet") losses.add("chart");
      if (target?.type !== "worksheet") return;
      if (state === "hidden" || state === "veryHidden") losses.add("hidden");
      sheets.push({
        name,
        path: target.path,
        async read() {
          const content = await archive.text(target.path);
          if (content === null) throw damaged();
          return readWorksheet(content);
        },
      });
    },
    text(content) {
      if (isInName) names.at(-1)!.formula += content;
    },
    close(tag) {
      if (tag === "definedName") isInName = false;
    },
  });
  const styles = await archive.text("xl/styles.xml");
  return {
    sheets,
    uses1904,
    names: names.map(({ name, formula, index }) => ({ name, formula: decodeText(formula), ...(index !== undefined && { sheet: allNames[Number(index)] ?? "" }) })),
    styles: readStyles(styles, theme),
    ruleLooks: { ...readRuleLooks(styles, theme), theme },
    ...readSharedStrings(await archive.text("xl/sharedStrings.xml")),
  };
}

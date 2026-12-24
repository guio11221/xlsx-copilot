import { EMBEDDED_PATH, embedDocument, formatRange, printSheetPrefix, type Area, type CompiledSheet, type CompiledWorkbook, type WorkbookSpec } from "@xlsx-copilot/core";
import { createZip } from "@xlsx-copilot/zip";
import { ChartParts } from "./charts.ts";
import { Package, type Relationship } from "./package.ts";
import { SharedStrings } from "./shared-strings.ts";
import { StyleTable } from "./styles.ts";
import { worksheetXml } from "./worksheet.ts";
import { escapeXml, HEADER, MAIN, RELATIONSHIPS } from "./xml.ts";

/** Tipo do arquivo, para respostas HTTP e downloads no navegador. */
export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export interface WriteOptions {
  /** O documento de origem, para guardar no arquivo. Com ele, reabrir no aplicativo devolve também as tabelas e os totais. */
  document?: WorkbookSpec;
}

/** Grava uma planilha compilada em um arquivo xlsx, na memória. */
export async function writeXlsx({ sheets }: CompiledWorkbook, { document }: WriteOptions = {}): Promise<Uint8Array> {
  const file = new Package();
  const charts = new ChartParts(file);
  const styles = new StyleTable();
  const strings = new SharedStrings();

  file.link("", [{ id: "rId1", type: "officeDocument", target: "xl/workbook.xml" }]);
  const links = sheets.map((_, index): Relationship => ({ id: `rId${index + 1}`, type: "worksheet", target: `worksheets/sheet${index + 1}.xml` }));
  file.add("xl/workbook.xml", "spreadsheetml.sheet.main", workbookXml(sheets), [
    ...links,
    { id: `rId${sheets.length + 1}`, type: "styles", target: "styles.xml" },
    { id: `rId${sheets.length + 2}`, type: "sharedStrings", target: "sharedStrings.xml" },
    ...(document ? [{ id: `rId${sheets.length + 3}`, type: "customXml" as const, target: `../${EMBEDDED_PATH}` }] : []),
  ]);
  for (const [index, sheet] of sheets.entries()) {
    const drawing = sheet.charts.length > 0 ? charts.add(sheet.charts) : undefined;
    const content = worksheetXml(sheet, { styles, strings, isFirst: index === 0, ...(drawing && { drawing: drawing.id }) });
    file.add(`xl/worksheets/sheet${index + 1}.xml`, "spreadsheetml.worksheet", content, drawing ? [drawing] : []);
  }
  // As abas são geradas enquanto o arquivo é gravado, e é aí que os estilos e
  // os textos aparecem. Por isso as duas listas vêm depois e só então são lidas.
  file.add("xl/styles.xml", "spreadsheetml.styles", later(() => styles.xml()));
  file.add("xl/sharedStrings.xml", "spreadsheetml.sharedStrings", strings.xml());
  // Por último, porque resume todas as outras partes.
  if (document) file.attach(EMBEDDED_PATH, (parts) => embedDocument(document, parts));
  return createZip(file.files());
}

function workbookXml(all: readonly CompiledSheet[]): string {
  const sheets = all.map(({ name }, index) => `<sheet name="${escapeXml(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join("");
  // O Excel guarda o intervalo de cada filtro também em um nome escondido.
  const filters = all.flatMap(({ name, filter }, index) =>
    filter ? [`<definedName name="_xlnm._FilterDatabase" localSheetId="${index}" hidden="1">${escapeXml(printSheetPrefix(name) + absoluteRange(filter.area))}</definedName>`] : [],
  );
  // Gravamos os resultados das fórmulas, mas o Excel deve refazer a conta ao
  // abrir: se algum cálculo nosso divergir, vale o dele.
  return `${HEADER}<workbook xmlns="${MAIN}" xmlns:r="${RELATIONSHIPS}"><bookViews><workbookView/></bookViews><sheets>${sheets}</sheets>${filters.length > 0 ? `<definedNames>${filters.join("")}</definedNames>` : ""}<calcPr fullCalcOnLoad="1"/></workbook>`;
}

const absoluteRange = (area: Area): string => formatRange(area).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2");

function* later(create: () => string): Generator<string> {
  yield create();
}

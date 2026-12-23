import type { CompiledSheet } from "@xlsx-copilot/core";
import JSZip from "jszip";
import { chartXml, drawingXml } from "./chart-xml.ts";

const RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";
const HEADER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;

/**
 * Acrescenta os gráficos a um xlsx pronto. O ExcelJS não os conhece, então as
 * partes deles entram no pacote depois: um desenho por aba e um arquivo por
 * gráfico, ligados por arquivos de relações.
 */
export async function addCharts(file: Uint8Array, sheets: readonly CompiledSheet[]): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(file);
  const types: string[] = [];
  let drawings = 0;
  let count = 0;

  for (const [index, { charts }] of sheets.entries()) {
    if (charts.length === 0) continue;
    const drawing = `drawing${++drawings}.xml`;
    const links = charts.map((chart, position) => {
      const name = `chart${++count}.xml`;
      zip.file(`xl/charts/${name}`, chartXml(chart));
      types.push(contentType(`/xl/charts/${name}`, "drawingml.chart"));
      return relationship(`rId${position + 1}`, "chart", `../charts/${name}`);
    });
    zip.file(`xl/drawings/${drawing}`, drawingXml(charts));
    zip.file(`xl/drawings/_rels/${drawing}.rels`, `${HEADER}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${links.join("")}</Relationships>`);
    types.push(contentType(`/xl/drawings/${drawing}`, "drawing"));

    // O ExcelJS numera as abas na ordem em que foram criadas.
    const sheet = `sheet${index + 1}.xml`;
    // Os nossos arquivos não têm nada que venha depois do desenho na aba, e ele pode ficar no fim.
    await replace(zip, `xl/worksheets/${sheet}`, "</worksheet>", `<drawing r:id="rIdCharts"/></worksheet>`);
    const link = relationship("rIdCharts", "drawing", `../drawings/${drawing}`);
    const path = `xl/worksheets/_rels/${sheet}.rels`;
    if (zip.file(path)) await replace(zip, path, "</Relationships>", `${link}</Relationships>`);
    else zip.file(path, `${HEADER}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${link}</Relationships>`);
  }
  await replace(zip, "[Content_Types].xml", "</Types>", `${types.join("")}</Types>`);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

async function replace(zip: JSZip, path: string, mark: string, text: string): Promise<void> {
  const source = await zip.file(path)?.async("string");
  const at = source?.lastIndexOf(mark) ?? -1;
  // Só aconteceria se o ExcelJS mudasse o que grava. Melhor falhar do que entregar um arquivo quebrado.
  if (source === undefined || at < 0) throw new Error(`A parte ${path} do arquivo não está como esperado.`);
  zip.file(path, source.slice(0, at) + text + source.slice(at + mark.length));
}

const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${RELATIONSHIPS}/${type}" Target="${target}"/>`;
const contentType = (path: string, type: string) => `<Override PartName="${path}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;

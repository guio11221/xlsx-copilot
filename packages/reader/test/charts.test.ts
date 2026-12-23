import { compileWorkbook, type WorkbookInput } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { readXlsx } from "../src/index.ts";
import { parseTree } from "../src/xml.ts";

type ChartInput = NonNullable<WorkbookInput["sheets"][number]["charts"]>[number];

const cells = Object.fromEntries(
  [["Mês", "Receita & <custo>", "Saída"], ["Jan", 10, 4], ["Fev", 12, 5], ["Mar", 9, 7]].flatMap((row, r) => row.map((value, c) => [`${"ABC"[c]}${r + 1}`, { value }])),
);
const series = [{ nameFrom: "B1", values: "B2:B4" }, { nameFrom: "C1", values: "C2:C4" }];

async function write(charts: ChartInput[], others: WorkbookInput["sheets"] = []): Promise<Uint8Array> {
  const result = compileWorkbook({ version: 1, sheets: [{ name: "Dados de maio", cells, charts }, ...others] });
  if (!result.ok) throw new Error(JSON.stringify(result.problems));
  return writeXlsx(result.workbook);
}
/** Grava, troca partes do XML e lê de novo. */
async function reread(charts: ChartInput[], change: (path: string, xml: string) => string = (_, xml) => xml) {
  const zip = await JSZip.loadAsync(await write(charts));
  for (const path of Object.keys(zip.files).filter((name) => name.endsWith(".xml"))) zip.file(path, change(path, await zip.file(path)!.async("string")));
  const { spec, losses } = await readXlsx(await zip.generateAsync({ type: "uint8array" }));
  return { charts: spec.sheets[0]!.charts ?? [], losses: losses.map(({ code }) => code) };
}
const inChart = (change: (xml: string) => string) => (path: string, xml: string) => (path.includes("/charts/") ? change(xml) : xml);

describe("gráficos em arquivos", () => {
  it.each(["column", "bar", "line", "area", "pie", "doughnut", "scatter"] as const)("%s volta igual", async (type) => {
    const chart: ChartInput = {
      id: "chart1", type, at: "E3", offset: { x: 5, y: 7 }, width: 500, height: 300, title: 'Título "A" & B', legend: "right", labels: true,
      categories: type === "scatter" ? "C2:C4" : "A2:A4",
      series: type === "pie" || type === "doughnut" ? [{ nameFrom: "B1", values: "B2:B4", pointColors: ["#111111", "#222222", "#333333"] }] : series.map((item, index) => ({ ...item, color: ["#AA0000", "#00AA00"][index]! })),
      ...(type !== "pie" && type !== "doughnut" && { categoryTitle: "Mês", valueTitle: "R$" }),
      ...(type === "bar" && { stack: "percent" as const, firstAtBottom: true }),
    };
    expect(await reread([chart])).toEqual({ charts: [chart], losses: [] });
  });

  it("grava um XML bem formado, com as partes ligadas", async () => {
    const zip = await JSZip.loadAsync(await write([{ id: "a", type: "line", at: "E1", series }, { id: "b", type: "pie", at: "E20", series }], [{ name: "Outra", charts: [{ id: "a", type: "bar", at: "A1", series: [{ values: "'Dados de maio'!B2:B4" }] }] }]));
    const names = Object.keys(zip.files);
    expect(names.filter((name) => /charts\/|drawings\/[^_]/.test(name) && !name.endsWith("/")).sort()).toEqual(["xl/charts/chart1.xml", "xl/charts/chart2.xml", "xl/charts/chart3.xml", "xl/drawings/drawing1.xml", "xl/drawings/drawing2.xml"]);
    const types = await zip.file("[Content_Types].xml")!.async("string");
    expect(types.match(/drawingml\.chart\+xml/g)).toHaveLength(3);
    expect(await zip.file("xl/worksheets/sheet2.xml")!.async("string")).toContain('<drawing r:id="rIdCharts"/></worksheet>');
    expect(parseTree(await zip.file("xl/charts/chart1.xml")!.async("string")).children).toHaveLength(1);
  });

  it("cita a outra aba pelo nome", async () => {
    const bytes = await write([], [{ name: "Painel", charts: [{ id: "chart1", type: "line", at: "A1", categories: "'Dados de maio'!A2:A4", series: [{ values: "'Dados de maio'!B2:B4" }] }] }]);
    const { spec } = await readXlsx(bytes);
    expect(spec.sheets[1]!.charts![0]).toMatchObject({ categories: "'Dados de maio'!A2:A4", series: [{ name: "Série 1", values: "'Dados de maio'!B2:B4" }] });
  });

  it("avisa de um tipo que não existe aqui", async () => {
    const result = await reread([{ id: "chart1", type: "line", at: "E1", series }], inChart((xml) => xml.replaceAll("lineChart", "radarChart")));
    expect(result).toEqual({ charts: [], losses: ["chart"] });
  });

  it("achata o 3D e junta tipos misturados, avisando", async () => {
    const flat = await reread([{ id: "chart1", type: "column", at: "E1", series }], inChart((xml) => xml.replaceAll("barChart", "bar3DChart")));
    expect(flat).toMatchObject({ charts: [{ type: "column", series: [{}, {}] }], losses: ["chartLook"] });
    const combo = await reread([{ id: "chart1", type: "column", at: "E1", series: [series[0]!] }], inChart((xml) => xml.replace("</c:barChart>", '</c:barChart><c:lineChart><c:ser><c:order val="1"/><c:val><c:numRef><c:f>\'Dados de maio\'!$C$2:$C$4</c:f></c:numRef></c:val></c:ser></c:lineChart>')));
    expect(combo).toMatchObject({ charts: [{ type: "column", series: [{ values: "B2:B4" }, { values: "C2:C4" }] }], losses: ["chartLook"] });
  });

  it("usa as cores do tema, com os ajustes de luminosidade", async () => {
    const scheme = (color: string) => inChart((xml) => xml.replace(/<a:srgbClr val="AA0000"\/>/g, color));
    const chart: ChartInput = { id: "chart1", type: "column", at: "E1", series: [{ ...series[0]!, color: "#AA0000" }] };
    expect((await reread([chart], scheme('<a:schemeClr val="accent2"/>'))).charts[0]!.series[0]!.color).toMatch(/^#[0-9A-F]{6}$/);
    expect((await reread([chart], scheme('<a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr>'))).charts[0]!.series[0]!.color).toBe("#808080");
  });

  it("corta colunas inteiras no fim do conteúdo e escolhe o nível mais detalhado das categorias", async () => {
    const result = await reread([{ id: "chart1", type: "column", at: "E1", categories: "A2:A4", series: [series[0]!] }], inChart((xml) => xml.replace("$B$2:$B$4", "$B:$B").replace("$A$2:$A$4", "$A$2:$B$4")));
    expect(result).toMatchObject({ charts: [{ categories: "B2:B4", series: [{ values: "B1:B4" }] }], losses: ["chartLook"] });
  });

  it("não aceita dados fora das células ou de outro arquivo", async () => {
    for (const source of ["[1]Plan1!$B$2:$B$4", "Livro.xlsx!vendas", "(&apos;Dados de maio&apos;!$B$2,&apos;Dados de maio&apos;!$B$4)", "Sumiu!$B$2:$B$4"]) {
      const result = await reread([{ id: "chart1", type: "column", at: "E1", series: [{ values: "B2:B4" }] }], inChart((xml) => xml.replace("'Dados de maio'!$B$2:$B$4", source)));
      expect(result, source).toEqual({ charts: [], losses: ["chart"] });
    }
  });

  it("calcula o tamanho de um gráfico preso a duas células", async () => {
    const anchor = (path: string, xml: string) =>
      path.includes("/drawings/")
        ? xml.replace(/<xdr:ext [^>]*>/, "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>").replaceAll("oneCellAnchor", "twoCellAnchor")
        : xml;
    // Da coluna E à I são 4 colunas de 64 pixels, e mais 10.
    expect((await reread([{ id: "chart1", type: "column", at: "E1", series }], anchor)).charts[0]).toMatchObject({ at: "E1", width: 266, height: 200 });
  });

  it("um XML de gráfico quebrado não impede de abrir o arquivo", async () => {
    for (const xml of ["", "<c:chartSpace>", "lixo", "<c:chartSpace><c:chart><c:plotArea><c:barChart><c:ser>"]) {
      expect(await reread([{ id: "chart1", type: "column", at: "E1", series }], inChart(() => xml)), xml).toEqual({ charts: [], losses: ["chart"] });
    }
  });
});

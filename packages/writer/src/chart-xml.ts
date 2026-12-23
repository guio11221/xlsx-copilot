import { inkOn, toNumberFormat, type ChartData, type CompiledChart, type CompiledChartSeries, type NumericFormat } from "@xlsx-copilot/core";

/** Cores dos textos, das linhas de grade e dos eixos, as mesmas da tela. */
const INK = "595959";
const TITLE_INK = "262626";
const GRID = "E3E6E5";
const AXIS = "BFC4C1";

/** Unidades do formato: centésimos de ponto, no texto, e EMU, nas medidas. */
const EMU_PER_PIXEL = 9525;

const CATEGORY_AXIS = 111_111_111;
const VALUE_AXIS = 222_222_222;

/**
 * O XML de um gráfico. A ordem dos elementos é a exigida pelo formato: fora
 * dela, o Excel diz que o arquivo está corrompido.
 */
export function chartXml(chart: CompiledChart): string {
  const isRound = chart.type === "pie" || chart.type === "doughnut";
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<c:roundedCorners val="0"/>` +
    `<c:chart>` +
    (chart.title ? title(chart.title, 1400, TITLE_INK) : "") +
    `<c:autoTitleDeleted val="${chart.title ? 0 : 1}"/>` +
    `<c:plotArea><c:layout/>${plot(chart)}${isRound ? "" : axes(chart)}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>` +
    (chart.legend === "none" ? "" : `<c:legend><c:legendPos val="${chart.legend[0]}"/><c:overlay val="0"/>${textStyle(900, INK)}</c:legend>`) +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>` +
    `</c:chart>` +
    `<c:spPr>${fill("FFFFFF")}<a:ln w="9525">${fill("D3D8D5")}</a:ln></c:spPr>` +
    `</c:chartSpace>`
  );
}

/** O desenho de uma aba: onde fica cada gráfico. A ligação `rId1` é o primeiro. */
export function drawingXml(charts: readonly CompiledChart[]): string {
  const anchors = charts.map(({ origin, offset, width, height, title: text }, index) => {
    const emu = (pixels: number) => Math.round(pixels * EMU_PER_PIXEL);
    return (
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${origin.col - 1}</xdr:col><xdr:colOff>${emu(offset.x)}</xdr:colOff><xdr:row>${origin.row - 1}</xdr:row><xdr:rowOff>${emu(offset.y)}</xdr:rowOff></xdr:from>` +
      `<xdr:ext cx="${emu(width)}" cy="${emu(height)}"/>` +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${index + 2}" name="Gráfico ${index + 1}"${text ? ` descr="${escape(text)}"` : ""}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${index + 1}"/></a:graphicData></a:graphic>` +
      `</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`
    );
  });
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors.join("")}</xdr:wsDr>`
  );
}

function plot(chart: CompiledChart): string {
  const { type, stack } = chart;
  const grouping = (single: string) => `<c:grouping val="${stack === "percent" ? "percentStacked" : stack === "normal" ? "stacked" : single}"/>`;
  const series = chart.series.map((item, index) => seriesXml(chart, item, index)).join("");
  const axisIds = `<c:axId val="${CATEGORY_AXIS}"/><c:axId val="${VALUE_AXIS}"/>`;
  switch (type) {
    case "column":
    case "bar":
      return `<c:barChart><c:barDir val="${type === "bar" ? "bar" : "col"}"/>${grouping("clustered")}<c:varyColors val="0"/>${series}<c:gapWidth val="80"/><c:overlap val="${stack ? 100 : -5}"/>${axisIds}</c:barChart>`;
    case "line":
      return `<c:lineChart>${grouping("standard")}<c:varyColors val="0"/>${series}<c:marker val="1"/>${axisIds}</c:lineChart>`;
    case "area":
      return `<c:areaChart>${grouping("standard")}<c:varyColors val="0"/>${series}${axisIds}</c:areaChart>`;
    case "scatter":
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}${axisIds}</c:scatterChart>`;
    case "pie":
      return `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
    case "doughnut":
      return `<c:doughnutChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/><c:holeSize val="58"/></c:doughnutChart>`;
  }
}

function seriesXml(chart: CompiledChart, series: CompiledChartSeries, index: number): string {
  const { type, stack, categories } = chart;
  const color = series.color.slice(1);
  const name = series.nameRef
    ? `<c:strRef><c:f>${escape(series.nameRef)}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${escape(series.name)}</c:v></c:pt></c:strCache></c:strRef>`
    : `<c:v>${escape(series.name)}</c:v>`;
  const line = `<a:ln w="${2 * EMU_PER_PIXEL}" cap="rnd">${fill(color)}<a:round/></a:ln>`;
  const noLine = `<a:ln><a:noFill/></a:ln>`;
  const look = {
    column: fill(color) + noLine,
    bar: fill(color) + noLine,
    line,
    // Áreas sem empilhar ficam uma sobre a outra, e as de trás precisam aparecer.
    area: stack ? fill(color) + noLine : fill(color, 25) + line,
    scatter: `<a:ln w="19050"><a:noFill/></a:ln>`,
    pie: "",
    doughnut: "",
  }[type];
  const marker =
    type !== "line" && type !== "scatter"
      ? ""
      : chart.markers
        ? `<c:marker><c:symbol val="circle"/><c:size val="${type === "line" ? 6 : 7}"/><c:spPr>${fill(color)}<a:ln w="9525">${fill("FFFFFF")}</a:ln></c:spPr></c:marker>`
        : `<c:marker><c:symbol val="none"/></c:marker>`;
  const slices = (series.pointColors ?? []).map(
    (slice, point) => `<c:dPt><c:idx val="${point}"/><c:bubble3D val="0"/><c:spPr>${fill(slice.slice(1))}<a:ln w="19050">${fill("FFFFFF")}</a:ln></c:spPr></c:dPt>`,
  );
  const [x, y] = type === "scatter" ? ["xVal", "yVal"] : ["cat", "val"];
  return (
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx>${name}</c:tx>` +
    (look ? `<c:spPr>${look}</c:spPr>` : "") +
    (type === "column" || type === "bar" ? `<c:invertIfNegative val="0"/>` : "") +
    marker +
    slices.join("") +
    (chart.labels ? labels(chart, series.color) : "") +
    (categories ? `<c:${x}>${categoryData(categories)}</c:${x}>` : "") +
    `<c:${y}>${numberData(series)}</c:${y}>` +
    (type === "line" || type === "scatter" ? `<c:smooth val="0"/>` : "") +
    `</c:ser>`
  );
}

function labels({ type, stack, labelFormat }: CompiledChart, seriesColor: string): string {
  const inSlices = type === "pie" || type === "doughnut";
  // Área e rosca não aceitam uma posição.
  const place = { column: stack ? "ctr" : "outEnd", bar: stack ? "ctr" : "outEnd", line: "t", scatter: "t", pie: "outEnd", area: null, doughnut: null }[type];
  const format = inSlices ? "0%" : codeOf(labelFormat);
  const color = type === "doughnut" ? TITLE_INK : stack && type !== "line" ? inkOn(seriesColor).slice(1) : INK;
  const show = { LegendKey: false, Val: !inSlices, CatName: false, SerName: false, Percent: inSlices, BubbleSize: false };
  return `<c:dLbls><c:numFmt formatCode="${escape(format)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${textStyle(900, color)}${place ? `<c:dLblPos val="${place}"/>` : ""}${Object.entries(show).map(([name, on]) => `<c:show${name} val="${on ? 1 : 0}"/>`).join("")}</c:dLbls>`;
}

function axes({ type, categoryTitle, valueTitle, axisFormat, categoryFormat, firstAtBottom }: CompiledChart): string {
  const isBar = type === "bar";
  const isScatter = type === "scatter";
  // Com a primeira categoria em cima, o eixo dos valores iria junto para o alto.
  const isReversed = isBar && !firstAtBottom;
  const side = (value: boolean) => (value === isBar ? "b" : "l");
  const line = `<c:spPr><a:ln w="9525">${fill(AXIS)}</a:ln></c:spPr>`;
  const grid = `<c:majorGridlines><c:spPr><a:ln w="9525">${fill(GRID)}</a:ln></c:spPr></c:majorGridlines>`;
  const common = (id: number, isValue: boolean, text: string | undefined, format: string, cross: number, crosses: string) =>
    `<c:axId val="${id}"/><c:scaling><c:orientation val="${!isValue && isReversed ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${side(isValue)}"/>` +
    (isValue ? grid : "") +
    (text ? title(text, 900, INK, side(isValue) === "l") : "") +
    `<c:numFmt formatCode="${escape(format)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${isValue ? "nextTo" : "low"}"/>` +
    (isValue ? `<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>` : line) +
    textStyle(900, INK) +
    `<c:crossAx val="${cross}"/><c:crosses val="${crosses}"/>`;
  const category = common(CATEGORY_AXIS, false, categoryTitle, codeOf(categoryFormat), VALUE_AXIS, "autoZero");
  const value = common(VALUE_AXIS, true, valueTitle, codeOf(axisFormat), CATEGORY_AXIS, isReversed ? "max" : "autoZero");
  return (
    (isScatter ? `<c:valAx>${category}<c:crossBetween val="midCat"/></c:valAx>` : `<c:catAx>${category}<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/></c:catAx>`) +
    `<c:valAx>${value}<c:crossBetween val="${isScatter || type === "area" ? "midCat" : "between"}"/></c:valAx>`
  );
}

/** Os valores vão junto com o endereço, para o gráfico aparecer antes de o Excel recalcular. */
function numberData({ ref, values, format }: ChartData<unknown>): string {
  const points = values.map((value, index) => (typeof value === "number" ? `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>` : "")).join("");
  return `<c:numRef><c:f>${escape(ref)}</c:f><c:numCache><c:formatCode>${escape(codeOf(format))}</c:formatCode><c:ptCount val="${values.length}"/>${points}</c:numCache></c:numRef>`;
}

function categoryData(data: NonNullable<CompiledChart["categories"]>): string {
  if (data.values.every((value) => value === null || typeof value === "number")) return numberData(data);
  const points = data.values.map((value, index) => (typeof value === "string" || typeof value === "number" ? `<c:pt idx="${index}"><c:v>${escape(String(value))}</c:v></c:pt>` : "")).join("");
  return `<c:strRef><c:f>${escape(data.ref)}</c:f><c:strCache><c:ptCount val="${data.values.length}"/>${points}</c:strCache></c:strRef>`;
}

const codeOf = (format: NumericFormat | undefined): string => (format && toNumberFormat(format)) ?? "General";

function title(text: string, size: number, color: string, isVertical = false): string {
  const look = `sz="${size}" b="${size > 1000 ? 1 : 0}"`;
  return (
    `<c:title><c:tx><c:rich><a:bodyPr${isVertical ? ` rot="-5400000" vert="horz"` : ""}/><a:lstStyle/><a:p><a:pPr><a:defRPr ${look}>${fill(color)}</a:defRPr></a:pPr>` +
    `<a:r><a:rPr lang="pt-BR" ${look}>${fill(color)}</a:rPr><a:t>${escape(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
  );
}

const textStyle = (size: number, color: string): string =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}">${fill(color)}</a:defRPr></a:pPr><a:endParaRPr lang="pt-BR"/></a:p></c:txPr>`;

const fill = (color: string, opacity = 100): string =>
  `<a:solidFill><a:srgbClr val="${color}"${opacity === 100 ? "/" : `><a:alpha val="${opacity * 1000}"/></a:srgbClr`}></a:solidFill>`;

const ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" };
const escape = (text: string): string => text.replace(/[&<>"]/g, (character) => ESCAPES[character]!);

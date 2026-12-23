import { readFile } from "node:fs/promises";
import { compileWorkbook } from "@xlsx-copilot/core";
import { openZip } from "@xlsx-copilot/zip";
import { describe, expect, it } from "vitest";
import { writeXlsx } from "../src/index.ts";

/**
 * Gera o arquivo e devolve o XML das partes. Os testes conferem o texto exato, e
 * não o que o nosso leitor entende, porque um erro igual nos dois passaria.
 */
async function write(input: unknown) {
  const result = compileWorkbook(input);
  if (!result.ok) throw new Error(JSON.stringify(result.problems));
  const entries = openZip(await writeXlsx(result.workbook));
  const parts = new Map(await Promise.all(entries.map(async ({ path, text }) => [path, await text()] as const)));
  const part = (path: string) => parts.get(path)!;
  const sheet = (index = 1) => part(`xl/worksheets/sheet${index}.xml`);
  const texts = [...part("xl/sharedStrings.xml").matchAll(/<si><t[^>]*>(.*?)<\/t><\/si>/gs)].map((match) => match[1]);
  /** Tudo que há em uma célula, com o texto no lugar do número dele. */
  const cell = (address: string, index = 1) => {
    const found = new RegExp(`<c r="${address}" s="(\\d+)"([^>]*?)(?:/>|>(.*?)</c>)`, "s").exec(sheet(index));
    if (!found) return undefined;
    const [, style, attributes, content = ""] = found;
    return { content: attributes!.includes('t="s"') ? texts[Number(/<v>(\d+)/.exec(content)![1])] : content, type: /t="(\w+)"/.exec(attributes!)?.[1], style: lookOf(Number(style)) };
  };
  const list = (tag: string, item: string) => [...new RegExp(`<${tag} [^>]*>(.*?)</${tag}>`, "s").exec(part("xl/styles.xml"))![1]!.matchAll(new RegExp(`<${item}(?: [^>]*?)?(?:/>|>.*?</${item}>)`, "gs"))].map(([xml]) => xml);
  /** O estilo com as listas já resolvidas. */
  const lookOf = (index: number) => {
    const xf = list("cellXfs", "xf")[index]!;
    const id = (name: string) => Number(new RegExp(`${name}="(\\d+)"`).exec(xf)![1]);
    const format = new RegExp(`numFmtId="${id("numFmtId")}" formatCode="([^"]*)"`).exec(part("xl/styles.xml"))?.[1] ?? id("numFmtId");
    return { font: list("fonts", "font")[id("fontId")], fill: list("fills", "fill")[id("fillId")], border: list("borders", "border")[id("borderId")], format, alignment: /<alignment[^>]*>/.exec(xf)?.[0] };
  };
  return { parts, part, sheet, cell, texts };
}
const book = (sheet: object, ...others: object[]) => ({ version: 1, sheets: [{ name: "A", ...sheet }, ...others] });
const table = (columns: object[], rows: object[]) => ({ blocks: [{ id: "t", type: "table", at: "A1", columns, rows }] });

describe("exemplo de vendas", async () => {
  const { cell } = await write(JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8")));

  it("grava fórmulas com o resultado calculado", () => {
    expect(cell("G5")!.content).toBe("<f>ROUND(D5*E5*(1-F5),2)</f><v>204.12</v>");
    expect(cell("H5")).toMatchObject({ type: "str", content: expect.stringMatching(/<v>Alta<\/v>$/) });
    expect(cell("G7")!.content).toBe("<f>SUM(G4:G6)</f><v>645.09</v>");
  });

  it("aplica os formatos", () => {
    expect(cell("E4")!.style.format).toBe("[$R$-416] #,##0.00");
    expect(cell("F5")!.style.format).toBe("0.0%");
    // 49 é o número do formato de texto.
    expect(cell("A4")).toMatchObject({ content: "00123", style: { format: 49 } });
    expect(cell("A3")!.style).toMatchObject({ font: expect.stringContaining("<b/>"), fill: expect.stringContaining("FF1F4E78"), alignment: '<alignment vertical="center"/>' });
  });

  it("grava a data como o número de dias do Excel", () => {
    // 1º de dezembro de 2026.
    expect(cell("C4")).toMatchObject({ content: "<v>46357</v>", style: { format: "dd/mm/yyyy" } });
  });
});

it("não transforma dados em fórmula", async () => {
  const { cell, sheet } = await write(book(table([{ key: "a", header: "=A1", type: "text" }], [{ a: '=HYPERLINK("http://x")' }, { a: "<b>&\"'" }])));
  expect(["A1", "A2", "A3"].map((address) => cell(address)!.content)).toEqual(["=A1", "=HYPERLINK(&quot;http://x&quot;)", "&lt;b&gt;&amp;&quot;'"]);
  expect(sheet()).not.toContain("<f>");
});

it("grava resultados falsos, zero, vazios e de erro", async () => {
  const formulas = ["1=2", "1/0", "0", 'IF(TRUE,"","")', '" a<b "'];
  const { cell } = await write(book({ cells: Object.fromEntries(formulas.map((formula, index) => [`A${index + 1}`, { formula }])) }));
  expect(formulas.map((_, index) => cell(`A${index + 1}`)).map((found) => [found!.type, found!.content!.replace(/<f>.*<\/f>/, "")])).toEqual([
    ["b", "<v>0</v>"], ["e", "<v>#DIV/0!</v>"], [undefined, "<v>0</v>"], ["str", "<v></v>"], ["str", '<v xml:space="preserve"> a&lt;b </v>'],
  ]);
});

it("marca as funções criadas depois do formato", async () => {
  const { cell } = await write(book({ cells: { A1: { formula: "XLOOKUP(1,B1:B2,C1:C2)" }, B1: { value: 1 }, C1: { value: 5 } } }));
  expect(cell("A1")!.content).toBe("<f>_xlfn.XLOOKUP(1,B1:B2,C1:C2)</f><v>5</v>");
});

it("guarda cada texto uma vez, com espaços, quebras e o que parece escape", async () => {
  const { part, texts } = await write(book({ cells: { A1: { value: " a " }, A2: { value: " a " }, A3: { value: "x\ny" }, A4: { value: "_x0041_" }, A5: { value: "b" } } }));
  expect(texts).toEqual([" a ", "x\ny", "_x005F_x0041_", "b"]);
  expect(part("xl/sharedStrings.xml")).toContain('count="5" uniqueCount="4"><si><t xml:space="preserve"> a </t></si><si><t xml:space="preserve">x\ny</t></si>');
});

it("grava mesclagem, quebra de texto, altura e painéis congelados", async () => {
  const { sheet, cell } = await write(
    book({
      blocks: [{ id: "t", type: "text", at: "A1", text: "Título" }],
      cells: { A1: { style: { borders: ["right"], align: "center" } }, A3: { value: "a\nb", style: { wrap: true } }, C1: { style: { borders: ["bottom"] } } },
      merges: ["A1:C1"], rowHeights: { "1": 40, "9": 12.5 }, frozen: { rows: 2 },
    }),
  );
  const right = '<right style="thin"><color rgb="FF000000"/></right>';
  expect(cell("A1")).toMatchObject({ content: "Título", style: { alignment: '<alignment horizontal="center"/>', border: expect.stringContaining(right) } });
  // A do meio repete a primeira; a da ponta mantém a borda que escolheram para ela.
  expect(cell("B1")).toMatchObject({ content: "", style: { border: expect.stringContaining(right) } });
  expect(cell("C1")!.style.border).toBe('<border><left/><right/><top/><bottom style="thin"><color rgb="FF000000"/></bottom><diagonal/></border>');
  expect(cell("A3")!.style.alignment).toBe('<alignment wrapText="1"/>');
  expect(sheet()).toContain('<row r="1" ht="40" customHeight="1">');
  expect(sheet()).toContain('<row r="9" ht="12.5" customHeight="1"/>');
  expect(sheet()).toContain('<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>');
  expect(sheet()).toContain('<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>');
});

it("grava linhas e colunas ocultas, o filtro e bordas com espessura e cor", async () => {
  const { sheet, cell, part } = await write(
    book({
      cells: { A1: { value: "Nome" }, A2: { value: "a & b" }, A3: { value: "c", style: { borders: ["top"], borderLines: { top: { style: "thick", color: "#C00000" } } } } },
      hidden: { rows: ["6"], columns: ["B", "D:E"] }, columnWidths: { B: 20 }, filter: { range: "A1:A4", columns: { A: ["A & B", ""] } },
    }),
  );
  expect(sheet()).toContain('<col min="2" max="2" width="20" customWidth="1" hidden="1"/><col min="4"');
  expect(sheet()).toMatch(/<row r="3" hidden="1">/);
  expect(sheet()).toContain('<row r="6" hidden="1"/>');
  expect(sheet()).toContain('<autoFilter ref="A1:A4"><filterColumn colId="0"><filters blank="1"><filter val="a &amp; b"/></filters></filterColumn></autoFilter>');
  expect(part("xl/workbook.xml")).toMatch(/<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">[^<]*\$A\$1:\$A\$4<\/definedName>/);
  expect(cell("A3")!.style.border).toContain('<top style="thick"><color rgb="FFC00000"/></top>');
});

it("grava as linhas e as células em ordem, como o Excel exige", async () => {
  const { sheet } = await write(book({ cells: { B10: { value: 1 }, AA2: { value: 1 }, Z2: { value: 1 }, XFD1048576: { value: 1 } }, merges: ["A2:C3"], columnWidths: { D: 9, B: 20 } }));
  expect([...sheet().matchAll(/<c r="(\w+)"/g)].map((match) => match[1])).toEqual(["A2", "B2", "C2", "Z2", "AA2", "A3", "B3", "C3", "B10", "XFD1048576"]);
  expect(sheet()).toContain('<dimension ref="A2:XFD1048576"/>');
  expect(sheet().indexOf('<col min="2"')).toBeLessThan(sheet().indexOf('<col min="4"'));
});

it("grava os elementos da aba na ordem do formato", async () => {
  const { sheet } = await write(book({ cells: { A1: { value: 1 } }, merges: ["B1:C1"], columnWidths: { A: 9 }, filter: { range: "A1:B1" }, charts: [{ id: "g", type: "line", at: "E1", series: [{ values: "A1:A1" }] }] }));
  const order = [...sheet().matchAll(/<(dimension|sheetViews|sheetFormatPr|cols|sheetData|autoFilter|mergeCells|pageMargins|drawing)\b/g)].map((match) => match[1]);
  expect(order).toEqual(["dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "autoFilter", "mergeCells", "pageMargins", "drawing"]);
});

it("declara e liga todas as partes", async () => {
  const chart = { id: "g", type: "pie", at: "A1", series: [{ values: "A!A1:A2" }] };
  const { parts, part } = await write(book({ charts: [chart, { ...chart, id: "h" }] }, { name: 'B & "C"' }, { name: "D", charts: [chart] }));
  expect([...parts.keys()][0]).toBe("[Content_Types].xml");
  const declared = [...part("[Content_Types].xml").matchAll(/PartName="\/([^"]+)"/g)].map((match) => match[1]!);
  expect(declared.toSorted()).toEqual([...parts.keys()].filter((path) => !path.endsWith(".rels") && path !== "[Content_Types].xml").sort());
  const linked = [...parts].flatMap(([path, xml]) => {
    if (!path.endsWith(".rels")) return [];
    const folder = path.replace(/_rels\/[^/]*$/, "");
    return [...xml.matchAll(/Target="([^"]+)"/g)].map((match) => new URL(match[1]!, `http://x/${folder}`).pathname.slice(1));
  });
  expect(linked.toSorted()).toEqual(declared.toSorted());
  expect(part("xl/workbook.xml")).toContain('<sheet name="B &amp; &quot;C&quot;" sheetId="2" r:id="rId2"/>');
  expect(part("xl/workbook.xml")).toContain('<calcPr fullCalcOnLoad="1"/>');
});

it("o mesmo documento gera o mesmo arquivo", async () => {
  const compiled = compileWorkbook(book({ cells: { A1: { value: "a" } } }));
  if (!compiled.ok) throw new Error();
  expect(await writeXlsx(compiled.workbook)).toEqual(await writeXlsx(compiled.workbook));
});

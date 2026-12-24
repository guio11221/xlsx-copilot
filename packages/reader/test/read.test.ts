import { readFile } from "node:fs/promises";
import { compileWorkbook, previewWorkbook, type FreeCell, type WorkbookInput } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import { createZip } from "@xlsx-copilot/zip";
import { describe, expect, it } from "vitest";
import { ReadError, readSpreadsheet } from "../src/index.ts";

interface Parts {
  sheets: string[];
  names?: string[];
  strings?: string;
  styles?: string;
  workbook?: string;
  extra?: Record<string, string>;
}

/** Monta um xlsx com o XML exato que se quer testar. */
async function build({ sheets, names = ["Plan1", "Plan2"], strings = "", styles = "", workbook = "", extra = {} }: Parts): Promise<Uint8Array> {
  const files = new Map<string, string>();
  const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  files.set("_rels/.rels", `<Relationships>${relationship("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`);
  files.set("xl/workbook.xml", `<workbook>${workbook}<sheets>${sheets.map((_, i) => `<sheet name="${names[i]}" sheetId="${i + 1}" r:id="s${i}"/>`).join("")}</sheets></workbook>`);
  // Nomes de arquivo fora do padrão: o que vale é a ligação, e não o nome.
  files.set("xl/_rels/workbook.xml.rels", `<Relationships>${sheets.map((_, i) => relationship(`s${i}`, "worksheet", `/xl/abas/a${i}.xml`)).join("")}</Relationships>`);
  sheets.forEach((xml, i) => files.set(`xl/abas/a${i}.xml`, `<?xml version="1.0"?><worksheet>${xml.includes("<sheetData>") ? xml : `<sheetData>${xml}</sheetData>`}</worksheet>`));
  if (strings) files.set("xl/sharedStrings.xml", `<sst>${strings}</sst>`);
  if (styles) files.set("xl/styles.xml", `<styleSheet>${styles}</styleSheet>`);
  for (const [name, content] of Object.entries(extra)) files.set(name, content);
  return createZip([...files].map(([path, content]) => ({ path, content })));
}

async function read(parts: Parts) {
  const { spec, losses } = await readSpreadsheet(await build(parts));
  return { spec, cells: spec.sheets[0]!.cells!, losses: Object.fromEntries(losses.map(({ code, count }) => [code, count])), messages: losses.map(({ message }) => message) };
}

const formula = (address: string, source: string, value: string | null = "1", attributes = "") => `<c r="${address}"><f${attributes}>${source}</f>${value === null ? "" : `<v>${value}</v>`}</c>`;
const xfs = (...formats: string[]) =>
  `<numFmts>${formats.map((code, i) => `<numFmt numFmtId="${200 + i}" formatCode="${code.replaceAll('"', "&quot;")}"/>`).join("")}</numFmts>` +
  `<cellXfs><xf numFmtId="0"/>${formats.map((_, i) => `<xf numFmtId="${200 + i}"/>`).join("")}</cellXfs>`;

describe("ida e volta", () => {
  it("lê de volta tudo que o aplicativo grava", async () => {
    const cells: Record<string, FreeCell> = {
      A1: { value: "Título <&> \"aspas\"\nlinha 2 _x0041_", style: { bold: true, fontSize: 16, color: "#FF0000", fill: "#DDEBF7", align: "center" } },
      A2: { value: 1234.5, format: { type: "currency", currency: "BRL", decimals: 2 } },
      A3: { value: 0.125, format: { type: "percent", decimals: 1 } },
      A4: { value: "2026-12-23", format: { type: "date" } },
      A5: { value: true },
      A6: { formula: 'IF(SUM(A2:A3)>1,"ok; sim","não")', style: { italic: true, underline: true } },
      A7: { formula: "A2*10%", format: { type: "currency", currency: "EUR", decimals: 0 } },
      B2: { value: 3, format: { type: "currency", currency: "USD", decimals: 2 } },
      B3: { value: "00123" },
      C9: { style: { borders: ["left", "top"] } },
      C10: { style: { borders: ["right", "top", "bottom"], borderLines: { top: { style: "thick", color: "#C00000" }, right: { style: "dashed" }, bottom: { color: "#1F4E78" } } } },
      D1: { value: "um texto que quebra", style: { wrap: true, align: "center", verticalAlign: "middle" } },
      G1: { value: "outra letra", style: { font: "Times New Roman", strike: true, verticalAlign: "top" } },
    };
    const input: WorkbookInput = { version: 1, sheets: [{ name: "Teste & Cia", blocks: [], cells, columnWidths: { A: 30, B: 12.5 }, rowHeights: { 1: 45.5 }, merges: ["D1:F2", "A10:A12"], frozen: { rows: 1, cols: 2 }, hidden: { rows: ["4", "7:8"], columns: ["B"] } }] };
    const compiled = compileWorkbook(input);
    if (!compiled.ok) throw new Error(JSON.stringify(compiled.problems));
    const { spec, losses } = await readSpreadsheet(await writeXlsx(compiled.workbook));
    expect(losses).toEqual([]);
    expect(spec.sheets[0]!.name).toBe("Teste & Cia");
    expect(spec.sheets[0]!.columnWidths).toMatchObject({ A: 30, B: 12.5 });
    // As células escondidas repetem o estilo da primeira, mas só a borda delas interessa.
    expect(spec.sheets[0]!.cells).toEqual(cells);
    expect(spec.sheets[0]).toMatchObject({ rowHeights: { 1: 45.5 }, merges: ["D1:F2", "A10:A12"], frozen: { rows: 1, cols: 2 }, hidden: { rows: ["4", "7:8"], columns: ["B"] } });
  });

  it("um projeto com tabela volta com os mesmos valores e fórmulas", async () => {
    const compiled = compileWorkbook(JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8")));
    if (!compiled.ok) throw new Error();
    const { spec, losses } = await readSpreadsheet(await writeXlsx(compiled.workbook));
    expect(losses).toEqual([]);
    const back = previewWorkbook(spec).sheets[0]!.cells.map(({ row, col, value }) => ({ row, col, value }));
    const original = compiled.workbook.sheets[0]!.cells.map(({ row, col, value }) => ({ row, col, value }));
    const order = (a: { row: number; col: number }, b: { row: number; col: number }) => a.row - b.row || a.col - b.col;
    expect(back.filter(({ value }) => value !== null).sort(order)).toEqual(original.filter(({ value }) => value !== null).sort(order));
  });
});

describe("células", () => {
  it("aceita prefixos, endereços omitidos e texto em pedaços", async () => {
    const { cells, losses } = await read({
      sheets: ['<x:row><x:c t="s"><x:v>0</x:v></x:c><x:c><x:v>2</x:v></x:c></x:row><row><c t="inlineStr"><is><t>di</t></is></c><c r="D2" t="b"><v>1</v></c></row>'],
      strings: '<si><r><rPr><b/></rPr><t>meio </t></r><r><t xml:space="preserve">negrito</t></r><rPh><t>som</t></rPh></si>',
    });
    expect(cells).toEqual({ A1: { value: "meio negrito" }, B1: { value: 2 }, A2: { value: "di" }, D2: { value: true } });
    expect(losses).toEqual({ richText: 1 });
  });

  it("desloca fórmulas compartilhadas", async () => {
    const { cells } = await read({
      sheets: [`<row r="1"><c r="A1"><v>1</v></c>${formula("B1", "A1*$A$1+SUM(A:A)", null, ' t="shared" ref="B1:B2" si="0"')}</row><row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`],
    });
    expect([cells.B1!.formula, cells.B2!.formula]).toEqual(["A1*$A$1+SUM(A$1:A$1048576)", "A2*$A$1+SUM(A$1:A$1048576)"]);
  });

  it("troca pelo valor o que o motor não calcula, e diz por quê", async () => {
    const { cells, losses, messages } = await read({
      sheets: [
        `<row r="1"><c r="A1"><v>5</v></c>${formula("B1", "Plan1!A1*2", "10")}${formula("C1", "Plan2!A1", "0")}${formula("D1", "AGGREGATE(9,0,A:A)", "3")}${formula("E1", "TotalGeral*2", "8")}` +
          `${formula("F1", "OFFSET(A1,1,1)", null)}${formula("G1", "A1:A2*2", "10", ' t="array" ref="G1:G2"')}${formula("H1", 'LEN("Plan2!A1; A:A")', "13")}${formula("I1", "[1]Plan1!A1", "4")}</row>`,
        "",
      ],
    });
    expect(cells).toEqual({
      A1: { value: 5 }, B1: { formula: "A1*2" }, C1: { formula: "Plan2!A1" }, D1: { value: 3 }, E1: { value: 8 },
      F1: { value: "=OFFSET(A1,1,1)" }, G1: { value: 10 }, H1: { formula: 'LEN("Plan2!A1; A:A")' }, I1: { value: 4 },
    });
    expect(losses).toEqual({ formulaExternal: 1, formulaFunction: 1, formulaOther: 2, formulaNoResult: 1 });
    expect(messages.join()).toContain("AGREGAR");
  });

  it("aceita a marca das funções novas e não estranha o resultado antigo de HOJE", async () => {
    const { cells, losses } = await read({
      sheets: [
        `<row r="1"><c r="A1"><v>5</v></c>${formula("B1", "_xlfn.XLOOKUP(5,A:A,A:A,,0)", "5")}${formula("C1", "TODAY()", "40000")}${formula("D1", "C1+1", "40001")}` +
          `${formula("E1", 'LEN("_xlfn.A")', "7")}${formula("F1", "A1+1", "99")}</row>`,
      ],
    });
    expect(cells.B1).toEqual({ formula: "XLOOKUP(5,A$1:A$1048576,A$1:A$1048576,,0)" });
    expect(cells.E1).toEqual({ formula: 'LEN("_xlfn.A")' });
    // Só F1 está mesmo diferente. C1 e D1 mudam a cada dia.
    expect(losses).toEqual({ formulaResult: 1 });
  });

  it("mantém as fórmulas entre abas, com colunas inteiras e nomes entre aspas", async () => {
    const { cells, losses } = await read({
      names: ["Resumo", "Taxas d'água"],
      sheets: [
        `<row r="1">${formula("A1", "SUM('Taxas d''água'!B:B)", "5")}${formula("B1", "'Taxas d''água'!B1*2", "4", ' t="shared" ref="B1:B2" si="0"')}</row><row r="2"><c r="B2"><f t="shared" si="0"/><v>6</v></c>${formula("C2", "SUM(Jan:Mar!A1)", "9")}</row>`,
        '<row r="1"><c r="B1"><v>2</v></c></row><row r="2"><c r="B2"><v>3</v></c></row>',
      ],
    });
    expect(cells).toEqual({
      A1: { formula: "SUM('Taxas d''água'!B$1:B$1048576)" }, B1: { formula: "'Taxas d''água'!B1*2" }, B2: { formula: "'Taxas d''água'!B2*2" }, C2: { value: 9 },
    });
    expect(losses).toEqual({ formulaExternal: 1 });
  });

  it("avisa quando a conta não bate com a do arquivo", async () => {
    const { losses } = await read({ sheets: [`<row r="1"><c r="A1"><v>0.1</v></c>${formula("B1", "A1+0.2", "0.3")}${formula("C1", "A1*2", "99")}${formula("D1", "1/0", "#DIV/0!").replace("<c", '<c t="e"')}</row>`] });
    expect(losses).toEqual({ formulaResult: 1 });
  });

  it("traz as áreas mescladas e guarda só o que é usado das larguras e alturas", async () => {
    const { spec, losses } = await read({
      sheets: [
        '<cols><col min="1" max="16384" width="20"/></cols><sheetData><row r="1" ht="30" customHeight="1"><c r="A1"><v>1</v></c><c r="B1"/></row><row r="2" ht="20"/><row r="9" ht="50" customHeight="1"/></sheetData>' +
          '<mergeCells><mergeCell ref="A1:B1"/><mergeCell ref="A2:A2"/></mergeCells>',
      ],
    });
    expect(spec.sheets[0]).toEqual({ name: "Plan1", blocks: [], cells: { A1: { value: 1 } }, columnWidths: { A: 20, B: 20 }, rowHeights: { 1: 30 }, merges: ["A1:B1"] });
    expect(losses).toEqual({});
  });

  it("separa mesclagens inválidas e avisa do conteúdo escondido", async () => {
    const { spec, losses } = await read({
      sheets: ['<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData><mergeCells><mergeCell ref="A1:B1"/><mergeCell ref="B1:C1"/><mergeCell ref="D1:XFD1048576"/></mergeCells>'],
    });
    expect(spec.sheets[0]).toMatchObject({ cells: { A1: { value: 1 } }, merges: ["A1:B1"] });
    expect(losses).toEqual({ merge: 2, mergedContent: 1 });
    expect(previewWorkbook(spec).problems).toEqual([]);
  });

  it("traz os painéis congelados, contando as linhas acima da primeira visível", async () => {
    const pane = async (view: string) => (await read({ sheets: [`<sheetViews>${view}</sheetViews><sheetData/>`.replace("<sheetData/>", "<sheetData></sheetData>")] })).spec.sheets[0]!.frozen;
    expect(await pane('<sheetView><pane xSplit="1" ySplit="2" state="frozen"/></sheetView>')).toEqual({ rows: 2, cols: 1 });
    expect(await pane('<sheetView topLeftCell="A4"><pane ySplit="1" state="frozenSplit"/></sheetView>')).toEqual({ rows: 4, cols: 0 });
    expect(await pane('<sheetView><pane xSplit="2000" ySplit="1500"/></sheetView>')).toBeUndefined();
  });

  it("lista os recursos que ficaram de fora, e ignora extensões", async () => {
    const { losses } = await read({
      sheets: ['<sheetViews><sheetView><pane state="frozen"/></sheetView></sheetViews><sheetData><row r="1" hidden="1"><c r="A1"><v>1</v></c></row></sheetData><dataValidations><dataValidation type="list"/></dataValidations><extLst><ext><conditionalFormatting/></ext></extLst>'],
      extra: { "xl/vbaProject.bin": "" },
    });
    expect(Object.keys(losses).sort()).toEqual(["dataValidation", "macro"]);
  });
});

describe("formatos", () => {
  it.each<[string, string, FreeCell]>([
    ['"R$"\\ #,##0.00', "5", { value: 5, format: { type: "currency", currency: "BRL", decimals: 2 } }],
    ["#,##0 [$€-407]", "5", { value: 5, format: { type: "currency", currency: "EUR", decimals: 0 } }],
    ["[$$-409]#,##0.00;-[$$-409]#,##0.00", "5", { value: 5, format: { type: "currency", currency: "USD", decimals: 2 } }],
    ["0.0%", "0.5", { value: 0.5, format: { type: "percent", decimals: 1 } }],
    ["#,##0.000", "5", { value: 5, format: { type: "number", decimals: 3 } }],
    ["0", "2026", { value: 2026 }],
    ["[$-416]dd/mm/yyyy", "46379", { value: "2026-12-23", format: { type: "date" } }],
    ["@", "5", { value: 5 }],
    ["General", "5", { value: 5 }],
  ])("%s de %s, sem perda", async (code, value, expected) => {
    const { cells, losses } = await read({ sheets: [`<row r="1"><c r="A1" s="1"><v>${value}</v></c></row>`], styles: xfs(code) });
    expect(cells.A1).toEqual(expected);
    expect(losses).toEqual({});
  });

  it.each<[string, string]>([
    ["hh:mm", "0.5"],
    ["[h]:mm:ss", "1.5"],
    ["dd/mm/yyyy hh:mm", "46379.25"],
    ["dd/mm/yyyy hh:mm", "46379"],
    ["mmm/yy", "46379"],
    ['0.0 "kg"', "5"],
    ["00000\\-000", "1310100"],
    ["0.00E+00", "5"],
    ["0", "2.6"],
    ["0.00", "5"],
    ["#,##0;[Red]-#,##0", "5"],
    ['_-[$R$-416]\\ * #,##0.00_-;-[$R$-416]\\ * #,##0.00_-;_-[$R$-416]\\ * "-"??_-;_-@_-', "5"],
  ])("%s de %s continua com o próprio código", async (code, value) => {
    const { cells, losses } = await read({ sheets: [`<row r="1"><c r="A1" s="1"><v>${value}</v></c><c r="B1" s="1"><f>A1</f><v>${value}</v></c></row>`], styles: xfs(code) });
    const format = { type: "custom", code };
    expect(cells).toEqual({ A1: { value: Number(value), format }, B1: { formula: "A1", format } });
    expect(losses).toEqual({});
  });

  it("guarda a hora de uma data formatada sem ela", async () => {
    const { cells } = await read({ sheets: ['<row r="1"><c r="A1" s="1"><v>46379.25</v></c></row>'], styles: xfs("dd/mm/yyyy") });
    expect(cells.A1).toEqual({ value: 46379.25, format: { type: "custom", code: "dd/mm/yyyy" } });
  });

  it("avisa quando não entende o formato", async () => {
    const { cells, losses } = await read({ sheets: ['<row r="1"><c r="A1" s="1"><v>5</v></c></row>'], styles: xfs("bbbb") });
    expect([cells.A1, losses]).toEqual([{ value: 5 }, { numberFormat: 1 }]);
  });

  it("conta as datas a partir de 1904 quando o arquivo pede", async () => {
    const { cells } = await read({ workbook: '<workbookPr date1904="1"/>', sheets: ['<row r="1"><c r="A1" s="1"><v>44917</v></c></row>'], styles: xfs("dd/mm/yyyy") });
    expect(cells.A1!.value).toBe("2026-12-23");
  });

  it("lê cores do tema, clareadas, e as fixas", async () => {
    const styles =
      '<fonts><font><sz val="11"/><color theme="1"/></font><font><b val="0"/><sz val="14"/><color theme="0"/></font></fonts>' +
      '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor theme="4" tint="0.8"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></fills>' +
      '<borders><border><left/><right/></border><border><left style="thin"/><bottom style="double"/></border></borders>' +
      '<cellXfs><xf/><xf fontId="1" fillId="1" borderId="1"><alignment horizontal="right"/></xf><xf fontId="0" fillId="2" borderId="0"/></cellXfs><dxfs><dxf><font><b/></font></dxf></dxfs>';
    const { cells } = await read({ styles, sheets: ['<row r="1"><c r="A1" s="1"/><c r="B1" s="2"/></row>'] });
    expect(cells).toEqual({
      A1: { style: { fontSize: 14, color: "#FFFFFF", fill: "#DAE3F3", borders: ["left", "bottom"], borderLines: { bottom: { style: "double" } }, align: "right" } },
      B1: { style: { fill: "#FF0000" } },
    });
  });
});

describe("filtros", () => {
  const cells: Record<string, FreeCell> = {
    A1: { value: "Região" }, B1: { value: "Data" }, C1: { value: "Total" },
    A2: { value: "Norte" }, B2: { value: "2026-01-05", format: { type: "date" } }, C2: { value: 10 },
    A3: { value: "Sul" }, B3: { value: "2026-01-06", format: { type: "date" } }, C3: { value: 20 },
    A4: { value: "norte" }, B4: { value: "2026-01-06", format: { type: "date" } }, C4: { formula: "C2*3" },
    B5: { value: "2026-01-05", format: { type: "date" } }, C5: { value: 40 },
  };
  const roundTrip = async (columns: Record<string, string[]>) => {
    const compiled = compileWorkbook({ version: 1, sheets: [{ name: "Dados", blocks: [], cells, filter: { range: "A1:C5", columns } }] });
    if (!compiled.ok) throw new Error(JSON.stringify(compiled.problems));
    const { spec, losses } = await readSpreadsheet(await writeXlsx(compiled.workbook));
    return { sheet: spec.sheets[0]!, losses, hidden: [...previewWorkbook(spec).sheets[0]!.hiddenRows] };
  };

  it("volta com as escolhas, inclusive datas e células vazias", async () => {
    expect((await roundTrip({})).sheet.filter).toEqual({ range: "A1:C5", columns: {} });
    const region = await roundTrip({ A: ["Norte", ""] });
    expect(region).toMatchObject({ losses: [], hidden: [3], sheet: { filter: { range: "A1:C5", columns: { A: ["Norte", "norte", ""] } } } });
    expect(region.sheet.hidden).toBeUndefined();
    const both = await roundTrip({ A: ["norte"], B: ["05/01/2026"] });
    expect(both).toMatchObject({ losses: [], hidden: [3, 5, 4], sheet: { filter: { columns: { A: ["Norte"], B: ["05/01/2026"] } } } });
  });

  it("sem saber refazer o filtro, mantém as linhas ocultas e avisa", async () => {
    const row = (number: number, value: number, hidden = "") => `<row r="${number}"${hidden}><c r="A${number}"><v>${value}</v></c></row>`;
    const { spec, losses } = await read({
      sheets: [`<sheetData>${row(1, 0)}${row(2, 5)}${row(3, 5, ' hidden="1"')}</sheetData><autoFilter ref="A1:A3"><filterColumn colId="0"><top10 val="1"/></filterColumn></autoFilter>`],
    });
    expect(losses).toEqual({ autoFilter: 1 });
    expect(spec.sheets[0]).toMatchObject({ hidden: { rows: ["3"] }, filter: { range: "A1:A3", columns: {} } });
  });
});

describe("contas em círculo", () => {
  it("abre o círculo em uma célula só, com o valor gravado", async () => {
    const row = formula("A1", "C1*0.1", "10") + formula("B1", "A1+1", "11") + formula("C1", "B1+89", "100") + formula("D1", "C1*2", "200");
    const { spec, cells, losses } = await read({ sheets: [`<row r="1">${row}</row>`] });
    expect(cells).toEqual({ A1: { value: 10 }, B1: { formula: "A1+1" }, C1: { formula: "B1+89" }, D1: { formula: "C1*2" } });
    expect(losses).toEqual({ formulaCircular: 1 });
    expect(compileWorkbook(spec).ok).toBe(true);
  });

  it("abre todos, mesmo sendo muitos", async () => {
    const rows = Array.from({ length: 300 }, (_, i) => `<row r="${i + 1}">${formula(`A${i + 1}`, `B${i + 1}`)}${formula(`B${i + 1}`, `A${i + 1}`)}</row>`);
    const { spec, losses } = await read({ sheets: [rows.join("")] });
    expect(losses).toEqual({ formulaCircular: 300 });
    expect(compileWorkbook(spec).ok).toBe(true);
  });
});

describe("arquivos que não abrem", () => {
  it.each<[string, () => Promise<Uint8Array> | Uint8Array, RegExp]>([
    ["vazio", () => new Uint8Array(), /está vazio/],
    ["imagem", () => new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]), /não é uma planilha/],
    ["PDF", () => new TextEncoder().encode("%PDF-1.7\n1 0 obj"), /não é uma planilha/],
    ["JSON", () => new TextEncoder().encode('{"a": 1}'), /não é uma planilha/],
    ["XML 2003", () => new TextEncoder().encode('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>'), /XML 2003/],
    ["página sem tabela", () => new TextEncoder().encode("<html><body>Oi</body></html>"), /nenhuma tabela/],
    ["outro zip", () => createZip([{ path: "a.txt", content: "a" }]), /não é uma planilha/],
    ["sem abas", () => build({ sheets: [] }), /nenhuma aba/],
    ["cortado", async () => (await build({ sheets: [""] })).slice(0, 300), /não é uma planilha|danificado/],
  ])("%s", async (_name, make, message) => {
    const error = await readSpreadsheet(await make()).catch((caught: unknown) => caught);
    expect(error).toBeInstanceOf(ReadError);
    expect((error as Error).message).toMatch(message);
  });

  it.each<[string, Parts]>([
    ["aba cortada ao meio", { sheets: ['<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="s'] }],
    ["texto que não existe", { sheets: ['<row r="1"><c r="A1" t="s"><v>3</v></c></row>'], strings: "<si><t>a</t></si>" }],
  ])("não esconde dados perdidos: %s", async (_name, parts) => {
    await expect(build(parts).then(readSpreadsheet)).rejects.toThrow(/falta uma parte/);
  });
});

describe("códigos da função TEXTO", () => {
  const cell = (address: string, value: number) => `<c r="${address}"><v>${value}</v></c>`;
  const text = (address: string, source: string, value: string | null) => `<c r="${address}" t="str"><f>${source}</f>${value === null ? "" : `<v>${value}</v>`}</c>`;
  const row = (...formulas: string[]) => read({ sheets: [`<row r="1">${cell("A1", 1234.5)}${cell("B1", 46379)}${formulas.join("")}</row>`] });

  it("traduz os de um arquivo em inglês, reconhecido pelos resultados", async () => {
    const { cells, losses } = await row(text("C1", 'TEXT(A1,"#,##0.00")', "1.234,50"), text("D1", '"x"&amp;TEXT(B1, "dd/mm/yyyy")', "x23/12/2026"), text("E1", 'TEXT(A1,"0")', "1235"));
    expect([cells.C1!.formula, cells.D1!.formula, cells.E1!.formula]).toEqual(['TEXT(A1,"#.##0,00")', '"x"&TEXT(B1,"dd/mm/aaaa")', 'TEXT(A1,"0")']);
    expect(losses).toEqual({ textCode: 2 });
  });

  it("mantém os de um arquivo em português", async () => {
    const { cells, losses } = await row(text("C1", 'TEXT(A1,"0,00")', "1234,50"), text("D1", 'TEXT(B1,"aaaa")', "2026"), text("E1", 'TEXT(B1,"dd/yyyy")', "23/yyyy"));
    expect([cells.C1!.formula, cells.D1!.formula, cells.E1!.formula]).toEqual(['TEXT(A1,"0,00")', 'TEXT(B1,"aaaa")', 'TEXT(B1,"dd/yyyy")']);
    expect(losses).toEqual({});
  });

  it("sem resultado que decida, o ano em inglês basta", async () => {
    const { cells, losses } = await row(text("C1", 'TEXT(B1,"mmmm yyyy")', "December 2026"), text("D1", 'TEXT(TODAY(),"yyyy")', "2020"));
    expect([cells.C1!.formula, cells.D1!.formula]).toEqual(['TEXT(B1,"mmmm aaaa")', 'TEXT(TODAY(),"aaaa")']);
    expect(losses).toEqual({ textCode: 2, formulaResult: 1 });
  });
});

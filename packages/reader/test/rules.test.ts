import { compileWorkbook, type SheetSpec } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import { createZip, openZip } from "@xlsx-copilot/zip";
import { expect, it } from "vitest";
import { readSpreadsheet } from "../src/index.ts";

const CONDITIONS: SheetSpec["conditionalFormats"] = [
  { range: "A1:A9", type: "compare", operator: "between", value: "1", other: "$C$1*2", style: { fill: "#FFC7CE", color: "#9C0006" }, stop: true },
  { range: "A1:A9", type: "compare", operator: "notEqual", value: '"a & b"', style: { bold: true, underline: true } },
  { range: "B1:B9", type: "text", operator: "contains", text: 'x"<y>', style: { italic: true } },
  { range: "B1:B9", type: "text", operator: "notContains", text: "x", style: { strike: true } },
  { range: "B1:B9", type: "text", operator: "beginsWith", text: "x", style: { bold: false } },
  { range: "B1:B9", type: "text", operator: "endsWith", text: "x", style: { fill: "#00FF00" } },
  { range: "A1:A9", type: "top", count: 3, percent: true, bottom: true, style: { bold: true } },
  { range: "A1:A9", type: "average", style: { bold: true } },
  { range: "A1:A9", type: "average", below: true, style: { bold: true } },
  { range: "A1:A9", type: "duplicate", style: { bold: true } },
  { range: "A1:A9", type: "duplicate", unique: true, style: { bold: true } },
  { range: "A1", type: "blank", style: { bold: true } },
  { range: "A1", type: "blank", filled: true, style: { bold: true } },
  { range: "A1", type: "error", style: { bold: true } },
  { range: "A2:C9", type: "formula", formula: 'AND($A2>Listas!$A$1,B2<>"")', style: { fill: "#FFFF00" } },
  { range: "A1:A9", type: "scale", colors: ["#F8696B", "#FFEB84", "#63BE7B"] },
  { range: "A1:A9", type: "bar", color: "#638EC6" },
];
const VALIDATIONS: SheetSpec["validations"] = [
  { range: "D1:D9", type: "list", values: ["Sim", 'Não "sei"'], prompt: { title: "Resposta", text: "Escolha\numa <opção>" }, error: { text: "Só sim ou não" } },
  { range: "E1:E9", type: "list", source: "Listas!$A$1:$A$3", level: "warning", required: true },
  { range: "F1", type: "integer", operator: "between", value: "1", other: "10" },
  { range: "F2", type: "number", operator: "greater", value: "0.5" },
  { range: "F3", type: "date", operator: "greaterOrEqual", value: "DATE(2026,1,1)" },
  { range: "F4", type: "time", operator: "less", value: "TIME(12,0,0)" },
  { range: "F5", type: "length", operator: "lessOrEqual", value: "10" },
  { range: "G1:G1048576", type: "formula", formula: "COUNTIF(G$1:G$99,G1)=1" },
];

const save = async (sheet: object) => {
  const compiled = compileWorkbook({ version: 1, sheets: [{ name: "A", cells: { A1: { value: 1 } }, ...sheet }, { name: "Listas", cells: { A1: { value: 2 } } }] });
  if (!compiled.ok) throw new Error(JSON.stringify(compiled.problems));
  return writeXlsx(compiled.workbook);
};
const xml = async (bytes: Uint8Array, name: string) => openZip(bytes).find(({ path }) => path === name)!.text();
/** Regrava a aba trocando um trecho, como outro programa a escreveria. */
const readWith = async (extra: string, dxfs = "") => {
  const bytes = await save({});
  const files = await Promise.all(openZip(bytes).map(async ({ path, text }) => ({ path, content: await text() })));
  const changed = files.map(({ path, content }) => ({
    path,
    content: path.endsWith("sheet1.xml") ? content.replace("</sheetData>", `</sheetData>${extra}`) : path.endsWith("styles.xml") ? content.replace(/<dxfs[^>]*>/, `<dxfs>${dxfs}`) : content,
  }));
  const { spec, losses } = await readSpreadsheet(await createZip(changed));
  return { sheet: spec.sheets[0]!, losses: losses.map(({ code }) => code) };
};

it("lê de volta todas as regras que grava", async () => {
  const { spec, losses } = await readSpreadsheet(await save({ conditionalFormats: CONDITIONS, validations: VALIDATIONS }));
  expect(losses).toEqual([]);
  expect(spec.sheets[0]!.conditionalFormats).toEqual(CONDITIONS);
  expect(spec.sheets[0]!.validations).toEqual(VALIDATIONS);
});

it("grava as marcas na ordem e com os nomes do formato", async () => {
  const bytes = await save({ conditionalFormats: CONDITIONS.slice(0, 1), validations: VALIDATIONS.slice(1, 2), merges: ["H1:I1"] });
  const sheet = await xml(bytes, "xl/worksheets/sheet1.xml");
  expect(sheet.replace(/^.*<\/mergeCells>/s, "").replace(/<pageMargins.*$/s, "")).toBe(
    '<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="between"><formula>1</formula><formula>$C$1*2</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="list" errorStyle="warning" showErrorMessage="1" sqref="E1:E9"><formula1>Listas!$A$1:$A$3</formula1></dataValidation></dataValidations>',
  );
  expect(await xml(bytes, "xl/styles.xml")).toContain('</cellStyles><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>');
});

it("separa as áreas de uma regra e segue a prioridade", async () => {
  const { sheet, losses } = await readWith(
    '<conditionalFormatting sqref="B2:B4 D5"><cfRule type="expression" dxfId="0" priority="2"><formula>B2&gt;$A$1</formula></cfRule></conditionalFormatting>' +
      '<conditionalFormatting sqref="C:C"><cfRule type="containsBlanks" dxfId="0" priority="1"><formula>LEN(TRIM(C1))=0</formula></cfRule></conditionalFormatting>',
    '<dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf>',
  );
  const style = { bold: true, fill: "#FFFF00" };
  expect(losses).toEqual([]);
  expect(sheet.conditionalFormats).toEqual([
    { range: "C1:C1048576", type: "blank", style },
    { range: "B2:B4", type: "formula", formula: "B2>$A$1", style },
    { range: "D5", type: "formula", formula: "D5>$A$1", style },
  ]);
});

it("lê as validações que o Excel guarda na extensão", async () => {
  const { sheet, losses } = await readWith(
    '<extLst><ext xmlns:x14="x"><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Listas!$A$1:$A$5</xm:f></x14:formula1><xm:sqref>B1:B3 D1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
  );
  expect(losses).toEqual([]);
  expect(sheet.validations).toEqual([{ range: "B1:B3", type: "list", source: "Listas!$A$1:$A$5" }, { range: "D1", type: "list", source: "Listas!$A$1:$A$5" }]);
});

it("avisa do que não trouxe", async () => {
  const icons = '<conditionalFormatting sqref="A1:A9"><cfRule type="iconSet" priority="1"><iconSet><cfvo type="percent" val="0"/></iconSet></cfRule></conditionalFormatting>';
  expect(await readWith(icons)).toMatchObject({ losses: ["conditionalFormatting"] });
  const bar = '<conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>';
  expect(await readWith(bar)).toMatchObject({ losses: ["conditionalLook"], sheet: { conditionalFormats: [{ type: "bar", color: "#638EC6" }] } });
  expect(await readWith('<dataValidations><dataValidation type="list" sqref="A1"><formula1>INDIRECT(B1)</formula1></dataValidation></dataValidations>')).toMatchObject({ losses: ["dataValidation"] });
});

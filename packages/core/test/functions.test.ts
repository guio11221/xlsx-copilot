import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { compileWorkbook, dateToSerial, FUNCTIONS, isError, parseFormula, previewWorkbook, printFormula, toFileFormula, type CellValue, type FreeCell, type WorkbookSpec } from "../src/index.ts";

/** Vendas: região, vendedor, valor e data. A linha 5 tem o valor vazio, e a 7 um texto. */
const ROWS: (string | number | null)[][] = [
  ["Sul", "Ana", 100, "2025-01-10"],
  ["Norte", "Beto", 250, "2025-02-05"],
  ["Sul", "Beto", 300, "2025-02-20"],
  ["sul", "Ana", 50, "2025-03-01"],
  ["Norte", "Ana", null, "2025-03-15"],
  ["Sul", "Caio*", 400, "2025-12-31"],
  ["Leste", "Dé", "n/d", "2026-01-01"],
];

function calc(formula: string): CellValue {
  const cells: Record<string, FreeCell> = { H1: { formula }, F1: { value: 10 }, F2: { value: 20 }, F3: { value: 30 }, F4: { value: 30 }, G1: { formula: "1/0" } };
  ROWS.forEach((row, index) =>
    row.forEach((value, col) => {
      if (value !== null) cells[`${"ABCD"[col]!}${index + 1}`] = { value, ...(col === 3 && { format: { type: "date" } }) };
    }),
  );
  const spec: WorkbookSpec = { version: 1, sheets: [{ name: "V", blocks: [], cells }] };
  const value = previewWorkbook(spec).sheets[0]!.cells.find(({ row, col }) => row === 1 && col === 8)!.value;
  return isError(value) ? value.error : value;
}
const day = (date: string) => dateToSerial(date)!;

describe("condicionais", () => {
  it.each<[string, CellValue]>([
    ['SUMIFS(C1:C7,A1:A7,"Sul")', 850],
    ['SUMIFS(C1:C7,A1:A7,"Sul",B1:B7,"Ana")', 150],
    ['SUMIFS(C1:C7,D1:D7,">="&DATE(2025,2,1),D1:D7,"<"&DATE(2025,3,1))', 550],
    ['SUMIFS(C1:C7,D1:D7,">=01/02/2025",D1:D7,"<=28/02/2025")', 550],
    ['SUMIFS(C1:C7,A1:A6,"Sul")', "#VALUE!"],
    ['SUMIFS(C1:C1048576,A1:A1048576,"Norte")', 250],
    ['COUNTIFS(A1:A7,"Sul",C1:C7,">=100")', 3],
    ['COUNTIFS(A1:A7,"<>Sul",C1:C7,"<>250")', 2],
    ['COUNTIFS(C1:C7,"<>100",F1:F7,"<>10")', 6],
    ['COUNTIF(B1:B7,"caio~*")', 1],
    ['COUNTIF(B1:B7,"*a*")', 4],
    ['AVERAGEIF(A1:A7,"Sul",C1:C7)', 212.5],
    ['AVERAGEIF(C1:C7,">1000")', "#DIV/0!"],
    ['AVERAGEIFS(C1:C7,B1:B7,"Beto")', 275],
    ['MAXIFS(C1:C7,A1:A7,"Sul",B1:B7,"<>Caio~*")', 300],
    ['MINIFS(C1:C7,A1:A7,"Sul")', 50],
    ['MINIFS(C1:C7,A1:A7,"Oeste")', 0],
    ["COUNTBLANK(C1:C8)", 2],
    ["COUNTBLANK(#REF!)", "#REF!"],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));
});

describe("busca", () => {
  it.each<[string, CellValue]>([
    ['XLOOKUP("beto",B1:B7,C1:C7)', 250],
    ['XLOOKUP("Beto",B1:B7,C1:C7,,0,-1)', 300],
    ['XLOOKUP("Zé",B1:B7,C1:C7,"não achei")', "não achei"],
    ['XLOOKUP("Zé",B1:B7,C1:C7)', "#N/A"],
    ['XLOOKUP("c*",B1:B7,C1:C7,,2)', 400],
    ["XLOOKUP(25,F1:F4,F1:F4,,-1)", 20],
    ["XLOOKUP(25,F1:F4,F1:F4,,1)", 30],
    ["XLOOKUP(5,F1:F4,F1:F4,0,-1)", 0],
    ["XLOOKUP(10,F1:F4,C1:C3)", "#VALUE!"],
    ['INDEX(C1:C7,MATCH("Beto",B1:B7,0))', 250],
    ["INDEX(A1:C7,3,2)", "Beto"],
    ["INDEX(A1:D1,2)", "Ana"],
    ["INDEX(A1:C7,9,1)", "#REF!"],
    ["INDEX(A1:C7,2)", "#VALUE!"],
    ["SUM(INDEX(C1:C7,7),1)", 1],
    ["MATCH(25,F1:F4)", 2],
    ["MATCH(30,F1:F4,0)", 3],
    ['MATCH("ca*",B1:B7,0)', 6],
    ["MATCH(1,A1:B2,0)", "#N/A"],
    ['VLOOKUP("Nor*",A1:C7,3,FALSE)', 250],
    ['HLOOKUP("Ana",A1:C7,3,FALSE)', "Beto"],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));

  it("dá o mesmo resultado quando passa a usar o índice", () => {
    const cells: Record<string, FreeCell> = {};
    for (let row = 1; row <= 40; row++) {
      cells[`A${row}`] = { value: row % 2 ? `Item ${row % 30}` : row % 30 };
      cells[`B${row}`] = { value: row };
      cells[`C${row}`] = { formula: `VLOOKUP(A${row},A$1:B$40,2,FALSE)` };
      cells[`D${row}`] = { formula: `MATCH(UPPER(A${row}),A$1:A$40,0)` };
    }
    const sheet = previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [], cells }] }).sheets[0]!;
    const values = sheet.cells.filter(({ col }) => col === 3).map(({ value }) => value);
    expect(values).toEqual(Array.from({ length: 40 }, (_, index) => (index < 30 ? index + 1 : index - 29)));
  });
});

it("soma e conta igual depois que passa a usar o índice", () => {
  const cells: Record<string, FreeCell> = {};
  const kinds = ["Sul", "sul", "Norte", 10, "10", true, ""];
  for (let row = 1; row <= 30; row++) {
    const value = kinds[row % 8];
    if (value !== undefined) cells[`A${row}`] = { value };
    cells[`B${row}`] = { value: row };
  }
  const criteria = ['"sul"', '"10"', "10", '"=Norte"', '"TRUE"', '""', '"<>Sul"', '"s*"', '"nada"'];
  // A mesma conta com $ (que repete o intervalo) e em um intervalo só dela, que não usa índice.
  criteria.forEach((criterion, index) => {
    const own = `${100 + index}`;
    cells[`D${index + 1}`] = { formula: `SUMIFS(B$1:B$99,A$1:A$99,${criterion},B$1:B$99,">2")&"/"&COUNTIFS(A$1:A$99,${criterion},B$1:B$99,"<20")` };
    cells[`E${index + 1}`] = { formula: `SUMIFS(B$1:B${own},A$1:A${own},${criterion},B$1:B${own},">2")&"/"&COUNTIFS(A$1:A${own},${criterion},B$1:B${own},"<20")` };
  });
  const all = previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [], cells }] }).sheets[0]!.cells;
  const column = (wanted: number) => all.filter(({ col }) => col === wanted).map(({ value }) => value);
  expect(column(4)).toEqual(column(5));
  expect(column(4)[0]).toBe("99/5");
});

describe("datas", () => {
  beforeEach(() => void vi.useFakeTimers({ now: new Date(2026, 1, 28, 23, 59) }));
  afterEach(() => void vi.useRealTimers());

  it.each<[string, CellValue]>([
    ["TODAY()", day("2026-02-28")],
    ["TODAY()-D7", 58],
    ["DATE(2026,14,1)", day("2027-02-01")],
    ["DATE(2026,3,0)", day("2026-02-28")],
    ["DATE(126,1,1)", day("2026-01-01")],
    ["DATE(1900,2,29)", 61],
    ["DATE(-1,1,1)", "#NUM!"],
    ["YEAR(D1)", 2025],
    ["MONTH(D6)", 12],
    ["DAY(D6)", 31],
    ["DAY(60)", 29],
    ["WEEKDAY(DATE(2026,12,23))", 4],
    ["WEEKDAY(DATE(2026,12,23),2)", 3],
    ["WEEKDAY(DATE(2026,12,20),3)", 6],
    ["WEEKDAY(1,99)", "#NUM!"],
    ["EDATE(DATE(2026,1,31),1)", day("2026-02-28")],
    ["EDATE(DATE(2024,2,29),-12)", day("2023-02-28")],
    ["EOMONTH(DATE(2026,1,15),1)", day("2026-02-28")],
    ["DAYS(D2,D1)", 26],
    ['DATEDIF(DATE(1990,5,20),DATE(2026,5,19),"Y")', 35],
    ['DATEDIF(DATE(2026,1,31),DATE(2026,3,1),"M")', 1],
    ['DATEDIF(D2,D1,"D")', "#NUM!"],
    ["NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))", 23],
    ["NETWORKDAYS(DATE(2026,12,31),DATE(2026,12,1),DATE(2026,12,25))", -22],
    ["WORKDAY(DATE(2026,12,23),3,DATE(2026,12,25))", day("2026-12-29")],
    ["WORKDAY(DATE(2026,12,28),-1)", day("2026-12-25")],
    ["WORKDAY(DATE(2026,12,28),999999999)", "#NUM!"],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));
});

describe("texto, matemática e lógica", () => {
  it.each<[string, CellValue]>([
    ['SUBSTITUTE("a-b-c","-","")', "abc"],
    ['SUBSTITUTE("a-b-c","-","+",2)', "a-b+c"],
    ['FIND("b","aBb")', 3],
    ['SEARCH("b","aBb")', 2],
    ['SEARCH("x?z","axyz")', 2],
    ['FIND("z","abc")', "#VALUE!"],
    ['PROPER("maria dA silva")', "Maria Da Silva"],
    ['REPT("ab",3)', "ababab"],
    ['REPT("ab",99999)', "#VALUE!"],
    ['EXACT("a","A")', false],
    ['TEXT(D1,"dd/mm/aaaa")', "10/01/2025"],
    ['TEXT(D1,"dddd, d \\d\\e mmmm \\d\\e aaaa")', "sexta-feira, 10 de janeiro de 2025"],
    ['TEXT(1234.5,"#.##0,00")', "1.234,50"],
    ['TEXT(-1234.5,"R$ #.##0,00")', "-R$ 1.234,50"],
    ['TEXT(3,"0x")', "3x"],
    ['TEXT(3,"0 kg")', "#VALUE!"],
    ['TEXT(0.125,"0,0%")', "12,5%"],
    ['TEXT(1.5,"[h]:mm")', "36:00"],
    ['TEXT(7,"00000")', "00007"],
    ['TEXT("7","000")', "007"],
    ['TEXT(1.5,"Geral")', "1,5"],
    ['TEXT("abc","0,00")', "abc"],
    ['TEXT(A1,"@!")', "Sul!"],
    ['TEXT(TRUE,"0")', "TRUE"],
    ['TEXT(5,"")', ""],
    ['TEXT(E9,"0,0")', "0,0"],
    // Igual ao Excel em português, que não entende o ano em inglês.
    ['TEXT(D1,"dd/mm/yyyy")', "10/01/yyyy"],
    ['TEXT(-1,"dd/mm/aaaa")', "#VALUE!"],
    ['TEXT(1,"0,0,0")', "#VALUE!"],
    ['TEXT(G1,"0")', "#DIV/0!"],
    ['"Total: "&TEXT(SUM(F1:F4),"#.##0")&" un."', "Total: 90 un."],
    ['TEXTJOIN("; ",TRUE,A1:B2,"fim")', "Sul; Ana; Norte; Beto; fim"],
    ['TEXTJOIN("-",FALSE,C4:C6)', "50--400"],
    ['TEXTJOIN("-",FALSE,A2:XFD1048576)', "#VALUE!"],
    ["CONCAT(F1:F1048576)", "10203030"],
    ["MEDIAN(F1:F4)", 25],
    ["LARGE(F1:F4,2)", 30],
    ["SMALL(F1:F4,5)", "#NUM!"],
    ["RANK(20,F1:F4)", 3],
    ["RANK(20,F1:F4,1)", 2],
    ["PRODUCT(F1:F2,2)", 400],
    ["SUMPRODUCT(F1:F3,C1:C3)", 15000],
    ["SUMPRODUCT(F1:F3,C1:C2)", "#VALUE!"],
    ["ROUNDUP(-1.21,1)", -1.3],
    ["ROUNDDOWN(1.29,1)", 1.2],
    ["ROUNDUP(1.1*3,1)", 3.3],
    ["POWER(2,10)", 1024],
    ["SQRT(-1)", "#NUM!"],
    ["ROUND(PMT(1%,12,1000),2)", -88.85],
    ["PMT(0,10,1000)", -100],
    ['IFS(F1>50,"alto",F1>5,"médio")', "médio"],
    ['IFS(F1>50,"alto")', "#N/A"],
    ['IFNA(MATCH(1,F1:F4,0),"-")', "-"],
    ['IFNA(G1,"-")', "#DIV/0!"],
    ["IF(F1>5,,1)", 0],
    ["ISBLANK(C5)", true],
    ["ISNUMBER(C7)", false],
    ["ISTEXT(C7)", true],
    ["ISERROR(G1)", true],
    ["ISNA(G1)", false],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));
});

describe("estatística, finanças e o resto da matemática", () => {
  it.each<[string, CellValue]>([
    ["ROUND(STDEV(F1:F4),6)", 9.574271],
    ["ROUND(STDEV.P(F1:F4),6)", 8.291562],
    ["ROUND(VAR.S(F1:F4),4)", 91.6667],
    ["VARP(F1:F4)", 68.75],
    ["STDEV(F1)", "#DIV/0!"],
    ["STDEVP(A1:A3)", "#DIV/0!"],
    ["MODE(F1:F4)", 30],
    ["MODE(F1:F3)", "#N/A"],
    ["PERCENTILE(F1:F4,0.9)", 30],
    ["PERCENTILE.INC(F1:F3,0.25)", 15],
    ["PERCENTILE(F1:F4,1.1)", "#NUM!"],
    ["QUARTILE(F1:F4,1)", 17.5],
    ["ROUND(GEOMEAN(F1:F2),6)", 14.142136],
    ["GEOMEAN(0,1)", "#NUM!"],
    ["CORREL(F1:F3,F1:F3)", 1],
    ["SLOPE(C1:C3,F1:F3)", 10],
    ["ROUND(INTERCEPT(C1:C3,F1:F3),4)", 16.6667],
    ["ROUND(FORECAST(40,C1:C3,F1:F3),4)", 416.6667],
    ["CORREL(F1:F3,C1:C2)", "#N/A"],
    ["SLOPE(C1:C2,F3:F4)", "#DIV/0!"],
    ["RANK.EQ(20,F1:F4)", 3],
    ["ROUND(PV(1%,12,-100),2)", 1125.51],
    ["ROUND(FV(1%,12,-100),2)", 1268.25],
    ["ROUND(FV(1%,12,-100,-1000,1),2)", 2407.76],
    ["FV(0,12,-100)", 1200],
    ["ROUND(NPER(1%,-100,1000),4)", 10.5886],
    ["NPER(1%,-5,1000)", "#NUM!"],
    ["ROUND(RATE(12,-88.85,1000),4)", 0.01],
    ["RATE(12,100,1000)", "#NUM!"],
    ["ROUND(NPV(10%,-10000,3000,4200,6800),2)", 1188.44],
    ["IPMT(1%,1,12,1000)", -10],
    ["ROUND(IPMT(1%,12,12,1000)+PPMT(1%,12,12,1000)-PMT(1%,12,1000),8)", 0],
    ["IPMT(1%,13,12,1000)", "#NUM!"],
    ["SLN(30000,7500,10)", 2250],
    ["ROUND(EFFECT(12%,12),6)", 0.126825],
    ["ROUND(NOMINAL(EFFECT(12%,12),12),8)", 0.12],
    ["CEILING(2.5,1)", 3],
    ["CEILING(0.234,0.01)", 0.24],
    ["CEILING(0.3,0.1)", 0.3],
    ["CEILING(-2.5,-2)", -4],
    ["CEILING(-2.5,2)", -2],
    ["CEILING(2.5,-2)", "#NUM!"],
    ["FLOOR(2.5,1)", 2],
    ["FLOOR(-2.5,2)", -4],
    ["FLOOR(1,0)", "#DIV/0!"],
    ["MROUND(1.3,0.2)", 1.4],
    ["MROUND(10,-3)", "#NUM!"],
    ["TRUNC(-8.97,1)", -8.9],
    ["TRUNC(8.9)", 8],
    ["EVEN(1.5)", 2],
    ["ODD(-2)", -3],
    ["ODD(0)", 1],
    ["QUOTIENT(-10,3)", -3],
    ["SIGN(-3)", -1],
    ["LOG(8,2)", 3],
    ["LOG10(1000)", 3],
    ["LN(EXP(2))", 2],
    ["LN(0)", "#NUM!"],
    ["FACT(5)", 120],
    ["COMBIN(60,6)", 50063860],
    ["GCD(24,36)", 12],
    ["LCM(4,6,10)", 60],
    ["SUMSQ(3,4)", 25],
    ["ROUND(DEGREES(ATAN2(1,1)),6)", 45],
    ["ROUND(SIN(RADIANS(30)),6)", 0.5],
    ["ASIN(2)", "#NUM!"],
    ["RANDBETWEEN(3,3)", 3],
    ["RANDBETWEEN(3,2)", "#NUM!"],
    ["AND(RAND()>=0,RAND()<1)", true],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));

  it("acha a taxa de retorno na ordem das células, e não na de criação", () => {
    const cells: Record<string, FreeCell> = { A3: { value: 60 }, A2: { value: 60 }, A1: { formula: "0-100" }, B1: { formula: "ROUND(IRR(A1:A3),6)" } };
    const sheet = previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [], cells }] }).sheets[0]!;
    expect(sheet.cells.find(({ col }) => col === 2)!.value).toBe(0.130662);
  });
});

describe("posição, escolha e conversão", () => {
  it.each<[string, CellValue]>([
    ["ROW()", 1],
    ["COLUMN()", 8],
    ["ROW(C5)", 5],
    ["COLUMN(C5:D9)", 3],
    ["ROWS(A1:C10)", 10],
    ["COLUMNS(A1:C10)", 3],
    ["ROWS(H$1:H1)", 1],
    ['CHOOSE(2,"a","b")', "b"],
    ['CHOOSE(3,"a","b")', "#VALUE!"],
    ['SWITCH(F1,5,"cinco",10,"dez","outro")', "dez"],
    ['SWITCH("SUL",A1,1,2)', 1],
    ['SWITCH(F1,5,"cinco","outro")', "outro"],
    ['SWITCH(F1,5,"cinco")', "#N/A"],
    ["XOR(TRUE,TRUE,TRUE)", true],
    ["XOR(TRUE,TRUE)", false],
    ["LOOKUP(25,F1:F4,C1:C4)", 250],
    ["LOOKUP(25,F1:F4)", 20],
    ["LOOKUP(5,F1:F4)", "#N/A"],
    ['LOOKUP(2,1/(A1:A7="Sul"),B1:B7)', "Caio*"],
    ['XMATCH("beto",B1:B7,0,-1)', 3],
    ["XMATCH(25,F1:F4)", "#N/A"],
    ['VALUE("1.234,50")', 1234.5],
    ['VALUE("R$ 10")', 10],
    ['VALUE("12,5%")', 0.125],
    ['VALUE("10/01/2025")', day("2025-01-10")],
    ['VALUE("6:00")', 0.25],
    ['VALUE("abc")', "#VALUE!"],
    ['VALUE("")', "#VALUE!"],
    ['DATEVALUE("10/01/2025 14:30")', day("2025-01-10")],
    ['DATEVALUE("31/02/2025")', "#VALUE!"],
    ['DATEVALUE("5")', "#VALUE!"],
    ['REPLACE("abcdef",2,3,"X")', "aXef"],
    ['CLEAN("a"&CHAR(10)&"b")', "ab"],
    ["CHAR(128)", "€"],
    ["CHAR(7)", "#VALUE!"],
    ['CODE("é")', 233],
    ['CODE("")', "#VALUE!"],
    ["ISEVEN(-4)", true],
    ["ISODD(3.9)", true],
    ["ISERR(NA())", false],
    ["ISERR(G1)", true],
    ["ISLOGICAL(TRUE)", true],
    ["ISNONTEXT(E9)", true],
    ["WEEKNUM(DATE(2026,1,1))", 1],
    ["WEEKNUM(DATE(2026,1,4))", 2],
    ["WEEKNUM(DATE(2026,1,4),2)", 1],
    ["WEEKNUM(DATE(2026,1,1),3)", "#NUM!"],
    ["ISOWEEKNUM(DATE(2027,1,1))", 53],
    ["WEEKNUM(DATE(2024,12,30),21)", 1],
    ["YEARFRAC(DATE(2026,1,1),DATE(2026,7,1))", 0.5],
    ["YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),1)", 1.0],
    ["YEARFRAC(DATE(2026,1,1),DATE(2026,1,31),3)", 30 / 365],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));
});

describe("contas com intervalos inteiros", () => {
  it.each<[string, CellValue]>([
    ['SUMPRODUCT((A1:A7="Sul")*F1:F7)', 70],
    ['SUMPRODUCT((A1:A7="Sul")*(B1:B7="Ana"))', 2],
    ['SUMPRODUCT(--(A1:A7="Sul"),F1:F7)', 70],
    ['SUMPRODUCT(A1:A7="Sul")', 0],
    ["SUMPRODUCT((MONTH(D1:D7)=2)*1)", 2],
    ["SUMPRODUCT((MOD(ROW(F1:F4),2)=0)*F1:F4)", 50],
    ["ROUND(SUMPRODUCT(1/COUNTIF(A1:A7,A1:A7)),6)", 3],
    ["SUMPRODUCT(LEN(A1:A3))", 11],
    // Uma linha e uma coluna se cruzam, como em uma tabuada.
    ["SUMPRODUCT(F1:F3*COLUMN(A1:C1))", 360],
    ["SUMPRODUCT((F1:F3)*(F1:F2))", "#N/A"],
    ["SUMPRODUCT(C1:C7*1)", "#VALUE!"],
    // Até o fim da planilha, as vazias também contam.
    ['SUMPRODUCT((A1:A1048576="")*1)', 1048569],
    ['SUMPRODUCT((A1:A1048576="Sul")*F1:F1048576)', 70],
    ["SUMPRODUCT(ROW(A1:A1048576)*COLUMN(A1:XFD1))", "#NUM!"],
    ["SUMPRODUCT((F1:F4=MAX(F1:F4))*1)", 2],
    ["SUMPRODUCT((F1:F4>10)*#REF!)", "#REF!"],
  ])("%s", (formula, expected) => expect(calc(formula)).toEqual(expected));

  // O Excel só faria estas célula a célula em uma fórmula de matriz.
  it.each(["SUM((A1:A3=1)*B1:B3)", "SUMPRODUCT(IF(A1:A3=1,B1:B3))", "A1:A3*2"])("recusa %s", (formula) =>
    expect(() => parseFormula(formula, { references: "cell" })).toThrow(/intervalo/),
  );
});

describe("SUBTOTAL", () => {
  const run = (formula: string, sheet: Partial<WorkbookSpec["sheets"][number]> = {}): CellValue => {
    const cells: Record<string, FreeCell> = { A1: { value: "T" }, A2: { value: 1 }, A3: { value: 2 }, A4: { value: 4 }, A5: { formula: "SUBTOTAL(9,A2:A4)" }, C1: { formula } };
    return previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [], cells, ...sheet }] }).sheets[0]!.cells.find(({ col }) => col === 3)!.value;
  };
  it("não soma outro subtotal", () => expect([run("SUBTOTAL(9,A2:A5)"), run("SUM(A2:A5)")]).toEqual([7, 14]));
  it("acompanha o filtro", () => {
    const filter = { range: "A1:A4", columns: { A: ["1", "4"] } };
    expect([run("SUBTOTAL(9,A2:A5)", { filter }), run("SUBTOTAL(2,A2:A4)", { filter }), run("A5", { filter })]).toEqual([5, 2, 5]);
  });
  it("só ignora as escondidas à mão a partir de 101", () => {
    const hidden = { rows: ["3"], columns: [] };
    expect([run("SUBTOTAL(9,A2:A4)", { hidden }), run("SUBTOTAL(109,A2:A4)", { hidden }), run("SUBTOTAL(12,A2:A4)", { hidden })]).toEqual([7, 5, { error: "#VALUE!" }]);
  });
});

describe("escrita", () => {
  it.each([
    ["SUMIFS(A1:A2,B1:B2)", /3 a 255/],
    ["SUMIFS(A1:A2,B1:B2,1,C1:C2)", /pares/],
    ["IFS(A1,1,A2)", /pares/],
    ['COUNTIF(5,">1")', /precisa de um intervalo/],
    ["YEAR(A1:A2)", /intervalo/],
    ["TODAY(1)", /0 argumento/],
  ])("recusa %s", (formula, message) => expect(() => parseFormula(formula, { references: "cell" })).toThrow(message));

  it("mantém argumentos em branco", () => {
    const formula = "XLOOKUP(A1,B1:B2,C1:C2,,-1)";
    expect(printFormula(parseFormula(formula, { references: "cell" }), String)).toBe(formula);
  });

  it("marca no arquivo só as funções novas", () => {
    expect(toFileFormula(`IFNA(XLOOKUP(A1,'IFS(1)'!B1:B2,C1:C2),"IFS(")&SUMIFS(A1,B1,1)`)).toBe(
      `_xlfn.IFNA(_xlfn.XLOOKUP(A1,'IFS(1)'!B1:B2,C1:C2),"IFS(")&SUMIFS(A1,B1,1)`,
    );
  });

  it("não repete nomes em português", () => {
    const names = Object.values(FUNCTIONS).map(({ portuguese }) => portuguese);
    expect(new Set(names).size).toBe(names.length);
  });

  it("contar as linhas do próprio lugar não é circular", () => {
    const { problems, sheets } = previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [], cells: { B2: { formula: "ROWS(B$1:B2)+ROW(B2)" } } }] });
    expect([problems, sheets[0]!.cells[0]!.value]).toEqual([[], 4]);
  });

  it("ROW e COLUMN sabem onde a tabela está", () => {
    const columns = [{ key: "a", header: "A", type: "number" as const }, { key: "b", header: "B", type: "formula" as const, formula: "ROW()*100+COLUMN({a})*10+COLUMN()" }];
    const result = previewWorkbook({ version: 1, sheets: [{ name: "V", blocks: [{ type: "table", id: "t", at: "C4", columns, rows: [{ a: 1 }] }] }] });
    expect(result.sheets[0]!.cells.at(-1)!.value).toBe(534);
  });

  it("funciona em uma coluna de tabela", () => {
    const table = {
      type: "table", id: "t", at: "A1",
      columns: [{ key: "a", header: "A", type: "number" }, { key: "b", header: "B", type: "formula", formula: 'IFS({a}>1,"sim",TRUE,"não")&COUNTIF({a},">1")' }],
      rows: [{ a: 1 }, { a: 2 }],
    };
    const result = compileWorkbook({ version: 1, sheets: [{ name: "V", blocks: [table] }] });
    expect(result.ok && result.workbook.sheets[0]!.cells.filter(({ formula }) => formula).map(({ value }) => value)).toEqual(["não0", "sim1"]);
  });
});

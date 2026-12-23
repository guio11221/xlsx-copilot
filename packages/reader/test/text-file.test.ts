import { describe, expect, it } from "vitest";
import { readSpreadsheet } from "../src/index.ts";

const read = async (source: string | Uint8Array, name?: string) => {
  const { spec } = await readSpreadsheet(typeof source === "string" ? new TextEncoder().encode(source) : source, name === undefined ? {} : { name });
  return spec.sheets[0]!;
};
const values = async (source: string | Uint8Array) => Object.fromEntries(Object.entries((await read(source)).cells!).map(([address, { value }]) => [address, value]));

describe("texto separado", () => {
  it("não estraga códigos, como o Excel faz", async () => {
    expect(await values("cep;cartão;qtd\n01310100;4111111111111111;7\n30140071;12;8")).toEqual({
      A1: "cep", B1: "cartão", C1: "qtd", A2: "01310100", B2: "4111111111111111", C2: 7,
      // Na coluna de um código, os outros dígitos também são.
      A3: "30140071", B3: "12", C3: 8,
    });
  });

  it("não inventa datas nem contas", async () => {
    expect(await values("a;b;c;d;e\n1-2;MARCH1;=1+1;1.2.3;1E5")).toMatchObject({ A2: "1-2", B2: "MARCH1", C2: "=1+1", D2: "1.2.3", E2: "1E5" });
  });

  it.each([
    ["ponto e vírgula", "a;1,5\nb;2,25", 1.5],
    ["vírgula", "a,1.5\nb,2.25", 1.5],
    ["tabulação", "a\t1,5\nb\t2,25", 1.5],
    ["barra", "a|1,5\nb|2,25", 1.5],
    ["separador declarado", "sep=;\na;1,5", 1.5],
    ["ponto e vírgula com ponto decimal", "a;1.5\nb;2.25", 1.5],
    ["milhar brasileiro", "a;1.234\nb;0,5", 1234],
    ["milhar americano", 'a,"1,234"\nb,0.5', 1234],
  ])("descobre o separador e os decimais: %s", async (_name, source, expected) => {
    expect((await values(source)).B1).toBe(expected);
  });

  it("lê moeda, porcentagem, data e lógico", async () => {
    const { cells } = await read("R$ 1.234,50;12,5%;31/12/2026;verdadeiro;-R$ 3,00;2026-01-02 00:00:00\n;;;;;");
    expect(cells).toEqual({
      A1: { value: 1234.5, format: { type: "currency", currency: "BRL" } }, B1: { value: 0.125, format: { type: "percent", decimals: 1 } },
      C1: { value: "2026-12-31", format: { type: "date" } }, D1: { value: true }, E1: { value: -3, format: { type: "currency", currency: "BRL" } }, F1: { value: "2026-01-02", format: { type: "date" } },
    });
  });

  it("lê horas, com ou sem data, e guarda como estavam escritas", async () => {
    const { cells } = await read("8:30;14:30:15;36:00;23/12/2026 18:00;2026-12-23T18:00:00Z;12:00:00.500000;12:75;16:9;x 10:00\n;;;;;;;;");
    const custom = (value: number, code: string) => ({ value, format: { type: "custom", code } });
    expect(cells).toEqual({
      A1: custom(8.5 / 24, "h:mm"), B1: custom((14 * 3600 + 30 * 60 + 15) / 86_400, "hh:mm:ss"), C1: custom(1.5, "[h]:mm"),
      D1: custom(46_379.75, "dd/mm/yyyy hh:mm"), E1: custom(46_379.75, "dd/mm/yyyy hh:mm:ss"), F1: custom(43_200.5 / 86_400, "hh:mm:ss.000"),
      G1: { value: "12:75" }, H1: { value: "16:9" }, I1: { value: "x 10:00" },
    });
  });

  it("descobre se o mês vem primeiro", async () => {
    expect((await values("a,02/03/2026\nb,12/25/2026")).B1).toBe("2026-02-03");
    expect((await values("a;02/03/2026\nb;25/12/2026")).B1).toBe("2026-03-02");
    expect((await values("a;31/02/2026")).B1).toBe("31/02/2026");
  });

  it("aceita aspas, quebras e o separador dentro de um valor", async () => {
    expect(await values('nome;obs\r\n"Silva; Ana";"disse ""oi""\r\ne saiu"\r\n')).toEqual({ A1: "nome", B1: "obs", A2: "Silva; Ana", B2: 'disse "oi"\ne saiu' });
  });

  it("reconhece a codificação", async () => {
    const utf16 = new Uint8Array(new Uint16Array([0xfeff, ...[..."ação;1"].map((letter) => letter.charCodeAt(0))]).buffer);
    for (const bytes of [new Uint8Array([0x61, 0xe7, 0xe3, 0x6f, 0x3b, 0x31]), new TextEncoder().encode("\ufeffação;1"), utf16]) expect(await values(bytes)).toEqual({ A1: "ação", B1: 1 });
  });

  it("dá à aba o nome do arquivo", async () => {
    expect((await read("a", "Vendas [2026]")).name).toBe("Vendas  2026");
    expect((await read("a", "'???'")).name).toBe("Planilha1");
  });

  it("respeita o teto de células", async () => {
    await expect(readSpreadsheet(new TextEncoder().encode("a;b\nc;d"), { maxCells: 3 })).rejects.toThrow(/mais de 3 células/);
  });
});

describe("página HTML", () => {
  it("lê as tabelas que muitos sistemas gravam como .xls", async () => {
    const sheet = await read(`<html><head><style>td { color: red }</style><title>x</title></head><body>
      <table border=1><tr><th colspan="2">Relat&oacute;rio &amp; cia</th></tr>
      <tr><td rowspan=2>Loja<br>Centro</td><td>R$&nbsp;1.234,56</td></tr><tr><td>00123</td></tr></table>
      <!-- <table><tr><td>não</td></tr></table> -->
      <TABLE><TBODY><TR><TD x:num="0.123456">12%</TD><TD style="mso-number-format:'\\@'">15</TD><TD>&#8364; 5</TD></TR></TBODY></TABLE></body></html>`);
    expect(sheet.cells).toEqual({
      A1: { value: "Relatório & cia", style: { bold: true } }, A2: { value: "Loja\nCentro" }, B2: { value: 1234.56, format: { type: "currency", currency: "BRL" } }, B3: { value: "00123" },
      A5: { value: 0.123456, format: { type: "percent", decimals: 0 } }, B5: { value: "15" }, C5: { value: 5, format: { type: "currency", currency: "EUR" } },
    });
    expect(sheet.merges).toEqual(["A1:B1", "A2:A3"]);
  });

  it("aceita marcas sem fechar", async () => {
    expect(await values("<table><tr><td>a<td>b<tr><td>1<td>2")).toEqual({ A1: "a", B1: "b", A2: 1, B2: 2 });
  });
});

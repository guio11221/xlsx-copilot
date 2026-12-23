import { parseSpec, type CellStyle, type FreeCell, type NumericFormat, type WorkbookInput, type WorkbookSpec } from "@xlsx-copilot/core";
import { INITIAL_DOCUMENT } from "../document/initial.ts";

export interface Template {
  name: string;
  spec: WorkbookSpec;
}

/**
 * Modelos da tela inicial. São documentos comuns, com dados de exemplo para
 * trocar, e a miniatura de cada um é desenhada a partir do próprio documento.
 */
export function createTemplates(today: Date): Template[] {
  const year = today.getFullYear();
  /** Uma data do mês atual, para o exemplo não parecer velho. */
  const day = (offset: number): string => new Date(Date.UTC(year, today.getMonth(), 1 + offset)).toISOString().slice(0, 10);
  return [
    { name: "Planilha em branco", spec: INITIAL_DOCUMENT },
    { name: "Orçamento mensal", spec: check(monthlyBudget()) },
    { name: "Fluxo de caixa", spec: check(cashFlow(year)) },
    { name: "Controle de vendas", spec: check(sales(day)) },
    { name: "Proposta comercial", spec: check(quote(day)) },
    { name: "Controle de estoque", spec: check(stock()) },
    { name: "Contas a pagar", spec: check(bills(day)) },
    { name: "Cronograma", spec: check(schedule(day)) },
  ];
}

type Cells = Record<string, FreeCell>;

const MONEY: NumericFormat = { type: "currency", currency: "BRL" };
const PERCENT: NumericFormat = { type: "percent", decimals: 0 };
const LABEL: CellStyle = { color: "#595959" };

const text = (value: string, style?: CellStyle): FreeCell => ({ value, ...(style && { style }) });
const money = (value: number, style?: CellStyle): FreeCell => ({ value, format: MONEY, ...(style && { style }) });
const formula = (source: string, format: NumericFormat | null = MONEY, style?: CellStyle): FreeCell => ({ formula: source, ...(format && { format }), ...(style && { style }) });

/** Faixa colorida com o título, da coluna A até `last`. Precisa de uma área mesclada na linha 1. */
const banner = (title: string, fill: string): Cells => ({ A1: text(title, { bold: true, fontSize: 18, color: "#FFFFFF", fill, verticalAlign: "middle" }) });
/** Pinta os títulos de uma tabela com a cor do modelo. */
const headerRow = (columns: string, row: number, fill: string): Cells =>
  Object.fromEntries([...columns].map((column) => [`${column}${row}`, { style: { fill, color: "#FFFFFF" } }]));

function monthlyBudget(): WorkbookInput {
  const green = "#2F6B4F";
  const rows = [
    ["Moradia", 1800, 1800], ["Mercado", 1100, 1184.35], ["Transporte", 420, 386.9], ["Contas da casa", 380, 402.18], ["Saúde", 450, 450],
    ["Educação", 600, 600], ["Lazer", 350, 291.5], ["Outros", 200, 128.4],
  ] as const;
  return {
    version: 1,
    sheets: [
      {
        name: "Orçamento",
        cells: {
          ...banner("Orçamento mensal", green),
          A3: text("Renda do mês", LABEL), B3: money(6200, { bold: true }),
          A4: text("Total gasto", LABEL), B4: formula("SUM(C8:C15)", MONEY, { bold: true }),
          A5: text("Sobra", LABEL), B5: formula("B3-B4", MONEY, { bold: true, color: green }),
          ...headerRow("ABCD", 7, green),
        },
        blocks: [
          {
            id: "despesas", type: "table", at: "A7",
            columns: [
              { key: "categoria", header: "Categoria", type: "text" },
              { key: "previsto", header: "Previsto", type: "currency", currency: "BRL" },
              { key: "realizado", header: "Realizado", type: "currency", currency: "BRL" },
              { key: "diferenca", header: "Diferença", type: "formula", formula: "{previsto}-{realizado}", format: MONEY },
            ],
            rows: rows.map(([categoria, previsto, realizado]) => ({ categoria, previsto, realizado })),
          },
          { id: "total_previsto", type: "summary", below: "despesas", column: "previsto", fn: "sum", label: "Total" },
          { id: "total_realizado", type: "summary", below: "despesas", column: "realizado", fn: "sum" },
          { id: "total_diferenca", type: "summary", below: "despesas", column: "diferenca", fn: "sum" },
        ],
        columnWidths: { A: 22, B: 15, C: 15, D: 15 },
        rowHeights: { 1: 36 },
        merges: ["A1:D1"],
        frozen: { rows: 7, cols: 0 },
        charts: [
          {
            id: "chart1", type: "column", title: "Previsto e realizado", at: "F8", width: 520, height: 300, categories: "A8:A15",
            series: [{ nameFrom: "B7", values: "B8:B15", color: "#B9C9C1" }, { nameFrom: "C7", values: "C8:C15", color: green }],
          },
        ],
      },
    ],
  };
}

function cashFlow(year: number): WorkbookInput {
  const blue = "#1F4E78";
  const soft = "#DDEBF7";
  const months = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const income = [18400, 17950, 21300, 19800, 20500, 22100, 21750, 23400, 22800, 24100, 26900, 31200];
  const expense = [15200, 15800, 16900, 16100, 17400, 17250, 18100, 18300, 17900, 18800, 20400, 23600];
  const head: CellStyle = { bold: true, color: "#FFFFFF", fill: blue };
  const total: CellStyle = { bold: true, fill: soft, borders: ["top"] };
  const cells: Cells = {
    ...banner(`Fluxo de caixa ${year}`, blue),
    A3: text("Saldo inicial", LABEL), B3: money(12000, { bold: true }),
    A5: text("Mês", head), B5: text("Entradas", { ...head, align: "right" }), C5: text("Saídas", { ...head, align: "right" }),
    D5: text("Resultado", { ...head, align: "right" }), E5: text("Saldo", { ...head, align: "right" }),
    A18: text("Total", total), B18: formula("SUM(B6:B17)", MONEY, total), C18: formula("SUM(C6:C17)", MONEY, total), D18: formula("SUM(D6:D17)", MONEY, total), E18: formula("E17", MONEY, total),
  };
  months.forEach((month, index) => {
    const row = 6 + index;
    cells[`A${row}`] = text(month);
    cells[`B${row}`] = money(income[index]!);
    cells[`C${row}`] = money(expense[index]!);
    cells[`D${row}`] = formula(`B${row}-C${row}`);
    cells[`E${row}`] = formula(index === 0 ? "B3+D6" : `E${row - 1}+D${row}`);
  });
  const charts = [
    { id: "chart1", type: "column" as const, title: "Entradas e saídas", at: "G6", width: 560, height: 280, categories: "A6:A17", series: [{ nameFrom: "B5", values: "B6:B17", color: "#2E75B6" }, { nameFrom: "C5", values: "C6:C17", color: "#C55A11" }] },
    { id: "chart2", type: "line" as const, title: "Saldo", at: "G21", width: 560, height: 240, categories: "A6:A17", series: [{ nameFrom: "E5", values: "E6:E17", color: blue }] },
  ];
  return {
    version: 1,
    sheets: [{ name: "Fluxo de caixa", cells, columnWidths: { A: 16, B: 16, C: 16, D: 16, E: 16 }, rowHeights: { 1: 36 }, merges: ["A1:E1"], frozen: { rows: 5, cols: 1 }, charts }],
  };
}

function sales(day: (offset: number) => string): WorkbookInput {
  const orange = "#9C4A12";
  const rows = [
    [0, "Mercado Central", "Café 500 g", 24, 18.9], [1, "Padaria Aurora", "Farinha 5 kg", 12, 27.5], [2, "Mercado Central", "Açúcar 1 kg", 40, 4.75],
    [5, "Bistrô da Praça", "Café 500 g", 10, 18.9], [7, "Padaria Aurora", "Açúcar 1 kg", 30, 4.75], [8, "Empório Sul", "Farinha 5 kg", 8, 27.5],
    [11, "Empório Sul", "Café 500 g", 16, 18.9], [13, "Bistrô da Praça", "Açúcar 1 kg", 20, 4.75],
  ] as const;
  const products = ["Café 500 g", "Farinha 5 kg", "Açúcar 1 kg"];
  const head: CellStyle = { bold: true, color: "#FFFFFF", fill: orange };
  const summary: Cells = { ...banner("Resumo por produto", orange), A3: text("Produto", head), B3: text("Quantidade", { ...head, align: "right" }), C3: text("Total", { ...head, align: "right" }), D3: text("Parte", { ...head, align: "right" }) };
  products.forEach((product, index) => {
    const row = 4 + index;
    summary[`A${row}`] = text(product);
    summary[`B${row}`] = formula(`SUMIF(Vendas!C4:C11,A${row},Vendas!D4:D11)`, null);
    summary[`C${row}`] = formula(`SUMIF(Vendas!C4:C11,A${row},Vendas!F4:F11)`);
    summary[`D${row}`] = formula(`C${row}/SUM(C$4:C$6)`, PERCENT);
  });
  return {
    version: 1,
    sheets: [
      {
        name: "Vendas",
        cells: { ...banner("Controle de vendas", orange), ...headerRow("ABCDEF", 3, orange) },
        blocks: [
          {
            id: "vendas", type: "table", at: "A3",
            columns: [
              { key: "data", header: "Data", type: "date" },
              { key: "cliente", header: "Cliente", type: "text" },
              { key: "produto", header: "Produto", type: "text" },
              { key: "quantidade", header: "Quantidade", type: "number" },
              { key: "preco", header: "Preço", type: "currency", currency: "BRL" },
              { key: "total", header: "Total", type: "formula", formula: "{quantidade}*{preco}", format: MONEY },
            ],
            rows: rows.map(([offset, cliente, produto, quantidade, preco]) => ({ data: day(offset), cliente, produto, quantidade, preco })),
          },
          { id: "soma", type: "summary", below: "vendas", column: "total", fn: "sum", label: "Total" },
        ],
        columnWidths: { A: 12, B: 20, C: 16, D: 12, E: 12, F: 14 },
        rowHeights: { 1: 36 },
        merges: ["A1:F1"],
        frozen: { rows: 3, cols: 0 },
      },
      {
        name: "Resumo", cells: summary, columnWidths: { A: 20, B: 13, C: 14, D: 10 }, rowHeights: { 1: 36 }, merges: ["A1:D1"],
        charts: [{ id: "chart1", type: "bar", title: "Total por produto", at: "A8", width: 440, height: 220, categories: "A4:A6", series: [{ nameFrom: "C3", values: "C4:C6", color: "#C55A11" }], labels: true }],
      },
    ],
  };
}

function quote(day: (offset: number) => string): WorkbookInput {
  const ink = "#3B3F46";
  const bold: CellStyle = { bold: true };
  return {
    version: 1,
    sheets: [
      {
        name: "Proposta",
        cells: {
          ...banner("Proposta comercial", ink),
          A3: text("Cliente", LABEL), B3: text("Nome do cliente", bold), D3: text("Número", LABEL), E3: { value: 1, style: { align: "right" } },
          A4: text("Contato", LABEL), B4: text("contato@cliente.com.br"), D4: text("Data", LABEL), E4: { value: day(0), format: { type: "date" }, style: { align: "right" } },
          A5: text("Validade", LABEL), B5: text("15 dias"),
          ...headerRow("ABCDE", 7, ink),
          D13: text("Subtotal", LABEL), E13: formula("SUM(E8:E11)"),
          D14: text("Desconto", LABEL), E14: { value: 0.05, format: PERCENT },
          D15: text("Total", { ...bold, borders: ["top"] }), E15: formula("E13*(1-E14)", MONEY, { ...bold, borders: ["top"] }),
          A17: text("Condições", bold),
          A18: text("Pagamento de 50% na aprovação e 50% na entrega. O prazo começa a contar da assinatura.", { wrap: true, verticalAlign: "top" }),
        },
        blocks: [
          {
            id: "itens", type: "table", at: "A7",
            columns: [
              { key: "item", header: "Item", type: "text" },
              { key: "descricao", header: "Descrição", type: "text" },
              { key: "qtd", header: "Qtd.", type: "number" },
              { key: "valor", header: "Valor", type: "currency", currency: "BRL" },
              { key: "total", header: "Total", type: "formula", formula: "{qtd}*{valor}", format: MONEY },
            ],
            rows: [
              { item: "Projeto", descricao: "Levantamento e desenho", qtd: 1, valor: 2400 },
              { item: "Execução", descricao: "Hora técnica", qtd: 36, valor: 145 },
              { item: "Material", descricao: "Conforme lista anexa", qtd: 1, valor: 1870 },
              { item: "Suporte", descricao: "Mês de acompanhamento", qtd: 2, valor: 390 },
            ],
          },
        ],
        columnWidths: { A: 13, B: 28, C: 8, D: 14, E: 15 },
        rowHeights: { 1: 36, 18: 34 },
        merges: ["A1:E1", "A18:E18"],
      },
    ],
  };
}

function stock(): WorkbookInput {
  const purple = "#4B3F72";
  const rows = [
    ["P-001", "Parafuso 6 mm", 420, 200, 0.18], ["P-002", "Porca 6 mm", 150, 200, 0.12], ["P-003", "Arruela lisa", 610, 300, 0.05], ["F-010", "Fita isolante", 34, 20, 6.9],
    ["F-011", "Fita dupla face", 9, 15, 14.5], ["T-020", "Tinta branca 3,6 L", 12, 8, 89.9], ["T-021", "Rolo de pintura", 18, 10, 17.4],
  ] as const;
  return {
    version: 1,
    sheets: [
      {
        name: "Estoque",
        cells: {
          ...banner("Controle de estoque", purple),
          A3: text("Itens para repor", LABEL), C3: formula('COUNTIF(G6:G12,"Repor")', null, { bold: true }),
          ...headerRow("ABCDEFG", 5, purple),
        },
        blocks: [
          {
            id: "estoque", type: "table", at: "A5",
            columns: [
              { key: "codigo", header: "Código", type: "text" },
              { key: "produto", header: "Produto", type: "text" },
              { key: "quantidade", header: "Quantidade", type: "number" },
              { key: "minimo", header: "Mínimo", type: "number" },
              { key: "custo", header: "Custo", type: "currency", currency: "BRL" },
              { key: "valor", header: "Valor", type: "formula", formula: "{quantidade}*{custo}", format: MONEY },
              { key: "situacao", header: "Situação", type: "formula", formula: 'IF({quantidade}<{minimo},"Repor","Em dia")' },
            ],
            rows: rows.map(([codigo, produto, quantidade, minimo, custo]) => ({ codigo, produto, quantidade, minimo, custo })),
          },
          { id: "valor_total", type: "summary", below: "estoque", column: "valor", fn: "sum", label: "Total" },
        ],
        columnWidths: { A: 10, B: 20, C: 12, D: 10, E: 11, F: 13, G: 11 },
        rowHeights: { 1: 36 },
        merges: ["A1:G1"],
        frozen: { rows: 5, cols: 2 },
      },
    ],
  };
}

function bills(day: (offset: number) => string): WorkbookInput {
  const red = "#8A2C2C";
  const rows = [
    ["Aluguel", 4, 2350, true], ["Energia", 9, 412.77, true], ["Internet", 9, 119.9, true], ["Contador", 14, 480, false], ["Fornecedor de embalagens", 17, 1268.4, false], ["Impostos", 19, 936.12, false],
  ] as const;
  return {
    version: 1,
    sheets: [
      {
        name: "Contas",
        cells: {
          ...banner("Contas a pagar", red),
          A3: text("Pago", LABEL), B3: formula("SUMIF(D7:D12,TRUE,C7:C12)", MONEY, { bold: true }),
          A4: text("Em aberto", LABEL), B4: formula("SUM(C7:C12)-B3", MONEY, { bold: true, color: red }),
          ...headerRow("ABCD", 6, red),
        },
        blocks: [
          {
            id: "contas", type: "table", at: "A6",
            columns: [
              { key: "conta", header: "Conta", type: "text" },
              { key: "vencimento", header: "Vencimento", type: "date" },
              { key: "valor", header: "Valor", type: "currency", currency: "BRL" },
              { key: "pago", header: "Pago", type: "boolean" },
            ],
            rows: rows.map(([conta, offset, valor, pago]) => ({ conta, vencimento: day(offset), valor, pago })),
          },
          { id: "total", type: "summary", below: "contas", column: "valor", fn: "sum", label: "Total" },
        ],
        columnWidths: { A: 26, B: 14, C: 14, D: 13 },
        rowHeights: { 1: 36 },
        merges: ["A1:D1"],
        frozen: { rows: 6, cols: 0 },
      },
    ],
  };
}

function schedule(day: (offset: number) => string): WorkbookInput {
  const teal = "#17616B";
  const rows = [
    ["Definir escopo", "Marina", 0, 3, 1], ["Desenhar telas", "Rafael", 3, 5, 1], ["Aprovar com o cliente", "Marina", 8, 2, 0.5],
    ["Desenvolver", "Equipe", 10, 12, 0.2], ["Testar", "Joana", 20, 4, 0], ["Entregar", "Marina", 24, 1, 0],
  ] as const;
  return {
    version: 1,
    sheets: [
      {
        name: "Cronograma",
        cells: {
          ...banner("Cronograma do projeto", teal),
          A3: text("Andamento", LABEL), B3: formula("SUMPRODUCT(D6:D11,F6:F11)/SUM(D6:D11)", PERCENT, { bold: true, align: "left" }),
          ...headerRow("ABCDEF", 5, teal),
        },
        blocks: [
          {
            id: "tarefas", type: "table", at: "A5",
            columns: [
              { key: "tarefa", header: "Tarefa", type: "text" },
              { key: "responsavel", header: "Responsável", type: "text" },
              { key: "inicio", header: "Início", type: "date" },
              { key: "dias", header: "Dias", type: "number" },
              { key: "fim", header: "Fim", type: "formula", formula: "{inicio}+{dias}-1", format: { type: "date" } },
              { key: "concluido", header: "Concluído", type: "percent", decimals: 0 },
            ],
            rows: rows.map(([tarefa, responsavel, offset, dias, concluido]) => ({ tarefa, responsavel, inicio: day(offset), dias, concluido })),
          },
        ],
        columnWidths: { A: 24, B: 14, C: 12, D: 8, E: 12, F: 12 },
        rowHeights: { 1: 36 },
        merges: ["A1:F1"],
        frozen: { rows: 5, cols: 1 },
      },
    ],
  };
}

/** Completa os valores padrão. Um modelo inválido é defeito nosso, e os testes conferem todos. */
function check(input: WorkbookInput): WorkbookSpec {
  const result = parseSpec(input);
  if (!result.ok) throw new Error(`Modelo inválido: ${JSON.stringify(result.problems)}`);
  return result.spec;
}

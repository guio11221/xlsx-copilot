import { EXCEL, type Position } from "@xlsx-copilot/core";

export interface LossCell extends Position {
  /** Posição da aba no documento. */
  sheet: number;
}

/** Algo do arquivo que não coube no nosso formato. */
export interface Loss {
  code: LossCode;
  message: string;
  /** As primeiras células afetadas, quando faz sentido apontá-las. */
  cells: LossCell[];
  count: number;
}

const formulas = (count: number) => (count === 1 ? "1 fórmula" : `${count} fórmulas`);
const cells = (count: number) => (count === 1 ? "1 célula" : `${count} células`);
const became = (count: number) => (count === 1 ? "virou o valor que mostrava" : "viraram os valores que mostravam");

/** Uma mensagem por tipo. A ordem é a de importância, e é a mostrada ao usuário. */
const MESSAGES = {
  formulaResult: (count: number) => `${formulas(count)} ${count === 1 ? "dá" : "dão"} aqui um resultado diferente do gravado no arquivo. Confira antes de usar.`,
  textCode: (count: number) => `${formulas(count)} com TEXTO ${count === 1 ? "tinha" : "tinham"} o formato em inglês, que o Excel em português não entende. ${count === 1 ? "Foi traduzida" : "Foram traduzidas"}.`,
  formulaExternal: (count: number) => `${formulas(count)} com referência a outro arquivo ou a várias abas de uma vez ${became(count)}.`,
  formulaFunction: (count: number, details: string) => `${formulas(count)} com funções ainda não disponíveis (${details}) ${became(count)}.`,
  formulaOther: (count: number) => `${formulas(count)} com recursos ainda não disponíveis ${became(count)}.`,
  formulaCircular: (count: number) => `${formulas(count)} em referência circular ${became(count)}. As outras do mesmo círculo continuam.`,
  formulaNoResult: (count: number) => `${formulas(count)} sem resultado gravado no arquivo ${count === 1 ? "ficou" : "ficaram"} como texto.`,
  errorValue: (count: number) => `${cells(count)} com erro, como #N/D, ${count === 1 ? "ficou" : "ficaram"} com o erro como texto.`,
  textCut: (count: number) => `${cells(count)} com texto maior que o limite do Excel, de 32.767 caracteres, ${count === 1 ? "foi cortada" : "foram cortadas"}.`,
  chart: (count: number) => `${count === 1 ? "1 gráfico não foi trazido" : `${count} gráficos não foram trazidos`}: o tipo ainda não existe aqui ou os dados não vêm de células.`,
  chartBinary: (count: number) => `${count === 1 ? "1 gráfico não foi trazido" : `${count} gráficos não foram trazidos`}. Os de arquivos .xls ainda não são lidos.`,
  chartLook: (count: number) => `${count === 1 ? "1 gráfico foi simplificado" : `${count} gráficos foram simplificados`}. Compare com o original antes de usar.`,
  pivot: () => "As tabelas dinâmicas ficaram só com os valores.",
  image: () => "As imagens e os desenhos não foram trazidos.",
  macro: () => "As macros não foram trazidas.",
  merge: (count: number) => `${count === 1 ? "1 área mesclada foi separada" : `${count} áreas mescladas foram separadas`}, por estar sobre outra ou ser grande demais.`,
  mergedContent: (count: number) => `${cells(count)} com conteúdo escondido por uma área mesclada ${count === 1 ? "ficou" : "ficaram"} de fora.`,
  hidden: () => "As abas ocultas agora aparecem.",
  table: () => "As tabelas do Excel viraram células comuns. Para voltar a ter uma tabela, selecione e use Ctrl+T.",
  dataValidation: () => "Uma ou mais listas e regras de validação não foram trazidas.",
  conditionalFormatting: () => "Uma ou mais regras de formatação condicional não foram trazidas.",
  conditionalLook: () => "Uma ou mais regras de formatação condicional foram simplificadas. Compare com o original antes de usar.",
  autoFilter: () => "Um ou mais filtros não foram trazidos. As linhas que eles escondiam continuam ocultas.",
  hyperlink: () => "Os links ficaram só com o texto.",
  comment: () => "Os comentários não foram trazidos.",
  numberFormat: (count: number) => `${cells(count)} com um formato de número que não entendemos ${count === 1 ? "mostra" : "mostram"} o número puro.`,
  richText: (count: number) => `${cells(count)} com formatação em só parte do texto ${count === 1 ? "ficou" : "ficaram"} com o texto simples.`,
  appearance: (count: number) => `${cells(count)} com bordas de traço e ponto ${count === 1 ? "usa" : "usam"} o tracejado comum.`,
} as const satisfies Record<string, (count: number, details: string) => string>;

export type LossCode = keyof typeof MESSAGES;

/** O bastante para achar o problema sem guardar a planilha inteira de novo. */
const MAX_CELLS = 20;
const MAX_DETAILS = 6;

/** Junta as perdas iguais em uma só. */
export class LossList {
  readonly #found = new Map<LossCode, { count: number; cells: LossCell[]; details: Set<string> }>();

  add(code: LossCode, cell?: LossCell, detail?: string): void {
    let loss = this.#found.get(code);
    if (!loss) this.#found.set(code, (loss = { count: 0, cells: [], details: new Set() }));
    loss.count++;
    if (cell && loss.cells.length < MAX_CELLS) loss.cells.push({ sheet: cell.sheet, row: cell.row, col: cell.col });
    if (detail) loss.details.add(PORTUGUESE[detail] ?? detail);
  }

  get items(): Loss[] {
    return (Object.keys(MESSAGES) as LossCode[]).flatMap((code) => {
      const loss = this.#found.get(code);
      if (!loss) return [];
      const details = [...loss.details];
      const shown = details.length > MAX_DETAILS ? [...details.slice(0, MAX_DETAILS), "…"] : details;
      return [{ code, message: MESSAGES[code](loss.count, shown.join(", ")), cells: loss.cells, count: loss.count }];
    });
  }
}

/** Outros programas aceitam textos maiores que os do Excel, que se recusaria a abrir o arquivo. */
export function cutText(text: string, cell: LossCell, losses: LossList): string {
  if (text.length <= EXCEL.maxCellText) return text;
  losses.add("textCut", cell);
  // Cortar um emoji ao meio deixaria um caractere inválido.
  return text.slice(0, EXCEL.maxCellText).replace(/[\ud800-\udbff]$/, "");
}

/** Nomes que o usuário conhece das funções que mais aparecem e ainda não temos. */
const PORTUGUESE: Record<string, string> = {
  AGGREGATE: "AGREGAR", "CEILING.MATH": "TETO.MAT", FILTER: "FILTRO", "FLOOR.MATH": "ARREDMULTB.MAT", HYPERLINK: "HIPERLINK", INDIRECT: "INDIRETO", LET: "LET",
  NUMBERVALUE: "VALORNUMÉRICO", OFFSET: "DESLOC", SEQUENCE: "SEQUÊNCIA", SORT: "CLASSIFICAR", TIMEVALUE: "VALOR.TEMPO", TRANSPOSE: "TRANSPOR", UNIQUE: "ÚNICO",
};

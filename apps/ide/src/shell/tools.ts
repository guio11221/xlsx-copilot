import type { FunctionName } from "@xlsx-copilot/core";
import type { MenuCommand } from "../../shared/desktop-api.ts";
import type { ChartActions } from "../chart/chart-actions.ts";
import { CHART_TYPE_LIST, CHART_TYPES } from "../chart/types.tsx";
import type { StyleChange } from "../document/style.ts";
import type { ConditionType } from "../rules/drafts.ts";
import type { IconName } from "../icons/Icon.tsx";
import { DEFAULT_FONT_SIZE, fontSizeOf, verticalAlignOf } from "../grid/text.ts";
import type { SheetActions } from "../sheet-actions.ts";
import type { Anchor } from "./Menu.tsx";

/** Um comando do aplicativo. A faixa de opções, os menus e a pesquisa mostram estes mesmos. */
export interface Tool {
  /** O nome completo, que aparece na dica e na pesquisa. */
  label: string;
  /** O nome curto, para o botão. Sem ele, o botão mostra só o ícone. */
  text?: string;
  icon?: IconName;
  shortcut?: string;
  pressed?: boolean;
  disabled?: boolean;
  /** Outras palavras com que alguém procuraria este comando. */
  words?: string;
  /** `anchor` é de onde o comando foi chamado, para abrir um painel ali. */
  run: (anchor: Anchor) => void;
}

/** O que está à vista, além da planilha. */
export interface ViewState {
  gridlines: boolean;
  formulaBar: boolean;
  panel: boolean;
  problems: boolean;
  /** Mostra as fórmulas no lugar dos resultados. */
  formulas: boolean;
  /** Destaca as células que a fórmula selecionada usa. */
  sources: boolean;
  /** Só os nomes das guias, para sobrar espaço para a planilha. */
  collapsed: boolean;
}

export type PanelKind = "borders" | "fill" | "color" | "styles" | "symbols" | "formats";
export type DialogKind = "rowHeight" | "columnWidth" | "sort" | "split" | "validation" | "goal";

export interface ToolContext {
  actions: SheetActions;
  charts: ChartActions;
  view: ViewState;
  onView: (change: Partial<ViewState>) => void;
  zoom: number;
  onZoom: (zoom: number) => void;
  onZoomToSelection: () => void;
  onFullScreen: () => void;
  isPainting: boolean;
  /** Liga ou desliga o pincel, que leva a aparência da seleção para a próxima. */
  onPainter: () => void;
  onEdit: (action: "cut" | "copy" | "paste") => void;
  onFile: (command: MenuCommand) => void;
  canExport: boolean;
  canUndo: boolean;
  canRedo: boolean;
  onFind: (replaces: boolean) => void;
  onGoTo: () => void;
  onAddSheet: () => void;
  onPanel: (kind: PanelKind, anchor: Anchor) => void;
  onDialog: (kind: DialogKind) => void;
  /** Abre as regras de formatação condicional, ou já uma nova, do tipo dado. */
  onCondition: (start: ConditionType | null) => void;
  /** Começa a digitar na célula. */
  onType: (text: string) => void;
}

export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];

const group = <Id extends string>(tools: Record<Id, Tool>) => tools;

/**
 * Todos os comandos, já com o estado de cada um para a seleção atual. É um hook
 * porque recebe funções que usam referências da tela, e elas só podem ser chamadas depois do desenho.
 */
export function useTools(context: ToolContext) {
  const { actions, charts, view, onView, zoom, onZoom, onEdit, onFile, onPanel, onDialog, onCondition } = context;
  const cell = actions.activeCell;
  const style = cell?.style;
  const role = cell?.role;
  const isBold = style?.bold ?? (role === "title" || role === "header" || role === "summary");
  const isItalic = style?.italic ?? role === "note";
  const fontSize = cell ? fontSizeOf(cell) : DEFAULT_FONT_SIZE;
  const vertical = cell ? verticalAlignOf(cell) : "bottom";
  const { table, filter } = actions;
  const isFiltering = Object.keys(actions.filterCriteria).length > 0;

  const restyle = (change: StyleChange) => () => void actions.styleCells(change);
  const stepSize = (next: number | undefined) => () => void (next && actions.styleCells({ fontSize: next }));
  const align = (value: "left" | "center" | "right") => restyle({ align: style?.align === value ? null : value });
  // Embaixo já é o padrão, a não ser no título de uma tabela.
  const alignVertical = (value: "top" | "middle" | "bottom") => restyle({ verticalAlign: value === "bottom" && role !== "header" ? null : value });
  const sum = (name: FunctionName) => () => actions.autoSum(name);
  const toggle = (name: keyof ViewState) => () => onView({ [name]: !view[name] });

  const file = group({
    new: { label: "Nova planilha", shortcut: "Ctrl+N", icon: "projectFile", words: "criar documento em branco", run: () => onFile("new") },
    open: { label: "Abrir planilha", shortcut: "Ctrl+O", icon: "open", words: "arquivo importar xls csv", run: () => onFile("open") },
    save: { label: "Salvar", shortcut: "Ctrl+S", icon: "save", words: "gravar xlsx excel", run: () => onFile("save") },
    saveAs: { label: "Salvar como", shortcut: "Ctrl+Shift+S", icon: "saveAs", words: "gravar copia outro nome", run: () => onFile("saveAs") },
    export: { label: "Exportar uma cópia", shortcut: "Ctrl+E", icon: "exportFile", disabled: !context.canExport, words: "excel gerar arquivo xlsx json api modelo", run: () => onFile("export") },
    undo: { label: "Desfazer", shortcut: "Ctrl+Z", icon: "undo", disabled: !context.canUndo, words: "voltar", run: () => onFile("undo") },
    redo: { label: "Refazer", shortcut: "Ctrl+Y", icon: "redo", disabled: !context.canRedo, words: "repetir", run: () => onFile("redo") },
  });

  const home = group({
    paste: { label: "Colar", text: "Colar", shortcut: "Ctrl+V", icon: "paste", run: () => onEdit("paste") },
    pasteValues: { label: "Colar só os valores", shortcut: "Ctrl+Shift+V", icon: "pasteValues", disabled: !actions.canPasteSpecial, words: "especial resultado sem formula", run: () => actions.pasteSpecial("values") },
    pasteFormulas: { label: "Colar só as fórmulas", icon: "pasteFormulas", disabled: !actions.canPasteSpecial, words: "especial sem formatacao", run: () => actions.pasteSpecial("formulas") },
    pasteLooks: { label: "Colar só a formatação", icon: "pasteLooks", disabled: !actions.canPasteSpecial, words: "especial formatos aparencia", run: () => actions.pasteSpecial("looks") },
    pasteTransposed: { label: "Colar valores trocando linhas e colunas", icon: "transpose", disabled: !actions.canPasteSpecial, words: "especial transpor", run: () => actions.pasteSpecial("transpose") },
    cut: { label: "Recortar", shortcut: "Ctrl+X", icon: "cut", run: () => onEdit("cut") },
    copy: { label: "Copiar", shortcut: "Ctrl+C", icon: "copy", run: () => onEdit("copy") },
    painter: { label: "Pincel: repetir a aparência em outras células", text: "Pincel", icon: "painter", pressed: context.isPainting, words: "copiar formatacao", run: context.onPainter },

    bold: { label: "Negrito", shortcut: "Ctrl+B", icon: "bold", pressed: isBold, run: restyle({ bold: !isBold }) },
    italic: { label: "Itálico", shortcut: "Ctrl+I", icon: "italic", pressed: isItalic, run: restyle({ italic: !isItalic }) },
    underline: { label: "Sublinhado", shortcut: "Ctrl+U", icon: "underline", pressed: style?.underline === true, run: restyle({ underline: !style?.underline }) },
    strike: { label: "Tachado", shortcut: "Ctrl+5", icon: "strikethrough", pressed: style?.strike === true, words: "riscado", run: restyle({ strike: style?.strike ? null : true }) },
    fontGrow: { label: "Aumentar fonte", icon: "fontGrow", words: "letra maior tamanho", run: stepSize(FONT_SIZES.find((size) => size > fontSize)) },
    fontShrink: { label: "Diminuir fonte", icon: "fontShrink", words: "letra menor tamanho", run: stepSize(FONT_SIZES.findLast((size) => size < fontSize)) },
    borders: { label: "Bordas", icon: "borderAll", words: "linhas contorno grade espessura", run: (anchor) => onPanel("borders", anchor) },
    fill: { label: "Cor de preenchimento", icon: "fillColor", words: "fundo pintar celula", run: (anchor) => onPanel("fill", anchor) },
    color: { label: "Cor da fonte", icon: "fontColor", words: "letra texto", run: (anchor) => onPanel("color", anchor) },
    styles: { label: "Estilos de célula", text: "Estilos", icon: "cellStyles", words: "titulo total bom ruim destaque galeria", run: (anchor) => onPanel("styles", anchor) },

    ruleCompare: { label: "Destacar por valor…", icon: "conditional", words: "formatacao condicional realcar maior menor entre igual regra", run: () => onCondition("compare") },
    ruleText: { label: "Destacar textos…", words: "formatacao condicional realcar contem comeca termina regra", run: () => onCondition("text") },
    ruleTop: { label: "Destacar os maiores ou os menores…", words: "formatacao condicional realcar top 10 primeiros ultimos regra", run: () => onCondition("top") },
    ruleAverage: { label: "Destacar acima ou abaixo da média…", words: "formatacao condicional realcar regra", run: () => onCondition("average") },
    ruleDuplicate: { label: "Destacar valores repetidos…", words: "formatacao condicional realcar duplicados duplicatas unicos regra", run: () => onCondition("duplicate") },
    ruleBlank: { label: "Destacar células vazias…", words: "formatacao condicional realcar em branco preenchidas regra", run: () => onCondition("blank") },
    ruleFormula: { label: "Destacar com uma fórmula…", words: "formatacao condicional realcar linha inteira regra", run: () => onCondition("formula") },
    ruleScale: { label: "Escala de cores…", icon: "colorScale", words: "formatacao condicional mapa de calor gradiente regra", run: () => onCondition("scale") },
    ruleBar: { label: "Barras de dados…", icon: "dataBar", words: "formatacao condicional grafico na celula regra", run: () => onCondition("bar") },
    rules: { label: "Gerenciar as regras de formatação…", words: "formatacao condicional editar apagar ordem", run: () => onCondition(null) },
    clearRules: { label: "Tirar as regras da seleção", icon: "eraser", words: "formatacao condicional limpar apagar", run: () => actions.clearConditionalFormats(false) },
    clearSheetRules: { label: "Tirar as regras da aba", words: "formatacao condicional limpar apagar todas", run: () => actions.clearConditionalFormats(true) },

    alignTop: { label: "Alinhar em cima", icon: "alignTop", pressed: vertical === "top", run: alignVertical("top") },
    alignMiddle: { label: "Alinhar no meio", icon: "alignMiddle", pressed: vertical === "middle", words: "vertical", run: alignVertical("middle") },
    alignBottom: { label: "Alinhar embaixo", icon: "alignBottom", pressed: vertical === "bottom", run: alignVertical("bottom") },
    alignLeft: { label: "Alinhar à esquerda", icon: "alignLeft", pressed: style?.align === "left", run: align("left") },
    alignCenter: { label: "Centralizar", icon: "alignCenter", pressed: style?.align === "center", words: "alinhar centro", run: align("center") },
    alignRight: { label: "Alinhar à direita", icon: "alignRight", pressed: style?.align === "right", run: align("right") },
    wrap: { label: "Quebrar texto automaticamente", text: "Quebrar texto", icon: "wrapText", pressed: style?.wrap === true, words: "linha", run: restyle({ wrap: style?.wrap ? null : true }) },
    merge: { label: "Mesclar e centralizar", text: "Mesclar", icon: "merge", pressed: actions.isMerged, words: "juntar unir celulas", run: () => (actions.isMerged ? actions.unmerge() : actions.merge("center")) },
    mergeAcross: { label: "Mesclar cada linha", words: "juntar unir celulas", run: () => actions.merge("across") },
    mergeAll: { label: "Mesclar células", words: "juntar unir", run: () => actions.merge("all") },
    unmerge: { label: "Desfazer mesclagem", icon: "unmerge", disabled: !actions.isMerged, words: "separar celulas", run: actions.unmerge },

    currency: { label: "Formato de moeda", icon: "currency", words: "real dinheiro r$", run: () => actions.formatCells({ type: "currency", currency: "BRL" }) },
    percent: { label: "Formato de porcentagem", icon: "percent", words: "%", run: () => actions.formatCells({ type: "percent", decimals: 0 }) },
    thousands: { label: "Separador de milhares", icon: "thousands", words: "numero ponto", run: () => actions.formatCells({ type: "custom", code: "#,##0.00" }) },
    moreDecimals: { label: "Aumentar casas decimais", icon: "moreDecimals", run: () => actions.changeDecimals(1) },
    fewerDecimals: { label: "Diminuir casas decimais", icon: "fewerDecimals", words: "arredondar", run: () => actions.changeDecimals(-1) },
    formats: { label: "Mais formatos de número", shortcut: "Ctrl+1", words: "personalizado codigo cpf cnpj telefone hora data", run: (anchor) => onPanel("formats", anchor) },

    insertRows: { label: "Inserir linhas", text: "Linhas", icon: "insertRow", words: "nova linha", run: () => actions.insertLines("row") },
    insertColumns: { label: "Inserir colunas", text: "Colunas", icon: "insertColumn", words: "nova coluna", run: () => actions.insertLines("col") },
    deleteRows: { label: "Excluir linhas", icon: "deleteRow", words: "apagar remover", run: () => actions.deleteLines("row") },
    deleteColumns: { label: "Excluir colunas", icon: "deleteColumn", words: "apagar remover", run: () => actions.deleteLines("col") },
    rowHeight: { label: "Altura da linha…", icon: "rowHeight", words: "tamanho", run: () => onDialog("rowHeight") },
    fitRows: { label: "Ajustar a altura ao conteúdo", words: "autoajuste linha automatica", run: () => actions.resizeRows(actions.selectedLines("row"), null) },
    columnWidth: { label: "Largura da coluna…", icon: "columnWidth", words: "tamanho", run: () => onDialog("columnWidth") },
    fitColumns: { label: "Ajustar a largura ao conteúdo", words: "autoajuste coluna automatica", run: () => actions.resizeColumns(actions.selectedLines("col"), null) },
    hideRows: { label: "Ocultar linhas", icon: "hide", shortcut: "Ctrl+9", words: "esconder", run: () => actions.setHidden("row", true) },
    hideColumns: { label: "Ocultar colunas", icon: "hide", shortcut: "Ctrl+0", words: "esconder", run: () => actions.setHidden("col", true) },
    showRows: { label: "Reexibir linhas", icon: "show", shortcut: "Ctrl+Shift+9", words: "mostrar ocultas escondidas", run: () => actions.setHidden("row", false) },
    showColumns: { label: "Reexibir colunas", icon: "show", words: "mostrar ocultas escondidas", run: () => actions.setHidden("col", false) },

    fillDown: { label: "Preencher para baixo", icon: "fillDown", shortcut: "Ctrl+D", words: "repetir copiar", run: () => actions.repeat("row") },
    fillRight: { label: "Preencher para a direita", shortcut: "Ctrl+R", words: "repetir copiar", run: () => actions.repeat("col") },
    fillUp: { label: "Preencher para cima", words: "repetir copiar", run: () => actions.repeat("row", true) },
    fillLeft: { label: "Preencher para a esquerda", words: "repetir copiar", run: () => actions.repeat("col", true) },
    clearAll: { label: "Limpar tudo", icon: "eraser", words: "apagar", run: actions.clearAll },
    clearStyles: { label: "Limpar formatos", words: "apagar aparencia", run: () => actions.clearStyles() },
    clearContents: { label: "Limpar conteúdo", shortcut: "Delete", words: "apagar", run: () => actions.clearContents() },
    find: { label: "Localizar", text: "Localizar", shortcut: "Ctrl+F", icon: "search", words: "procurar buscar", run: () => context.onFind(false) },
    replace: { label: "Substituir", text: "Substituir", shortcut: "Ctrl+H", icon: "replace", words: "trocar", run: () => context.onFind(true) },
    goTo: { label: "Ir para uma célula", shortcut: "Ctrl+G", words: "endereco navegar", run: context.onGoTo },
  });

  const insert = group({
    createTable: { label: "Transformar em tabela", text: "Tabela", shortcut: "Ctrl+T", icon: "addTable", disabled: table !== null, words: "criar lista", run: actions.createTable },
    addSheet: { label: "Nova aba", text: "Nova aba", icon: "addSheet", words: "planilha inserir folha", run: context.onAddSheet },
    date: { label: "Data de hoje", text: "Data", shortcut: "Ctrl+;", icon: "date", words: "inserir dia", run: () => context.onType(today()) },
    time: { label: "Hora atual", text: "Hora", shortcut: "Ctrl+Shift+;", icon: "time", words: "inserir agora", run: () => context.onType(now()) },
    symbols: { label: "Inserir símbolo", text: "Símbolo", icon: "symbol", words: "caractere especial seta grau", run: (anchor) => onPanel("symbols", anchor) },
  });
  const chartTools = Object.fromEntries(
    CHART_TYPE_LIST.map((type): [string, Tool] => {
      const name = CHART_TYPES[type].label;
      return [`chart-${type}`, { label: `Gráfico de ${name.toLowerCase()}`, text: name, words: "inserir grafico", run: () => charts.insert(type) }];
    }),
  ) as Record<`chart-${(typeof CHART_TYPE_LIST)[number]}`, Tool>;

  const formulas = group({
    insertFunction: { label: "Escrever uma fórmula", text: "Fórmula", icon: "showFormulas", words: "inserir funcao", run: () => context.onType("=") },
    sum: { label: "AutoSoma", text: "Soma", shortcut: "Alt+=", icon: "sum", words: "somar total", run: sum("SUM") },
    average: { label: "Média", words: "calcular", run: sum("AVERAGE") },
    count: { label: "Contar números", words: "quantidade", run: sum("COUNT") },
    max: { label: "Máximo", words: "maior", run: sum("MAX") },
    min: { label: "Mínimo", words: "menor", run: sum("MIN") },
    showFormulas: { label: "Mostrar as fórmulas no lugar dos resultados", text: "Mostrar fórmulas", icon: "showFormulas", pressed: view.formulas, words: "exibir", run: toggle("formulas") },
    traceSources: { label: "Destacar as células que a fórmula usa", text: "Células de origem", icon: "traceSources", pressed: view.sources, words: "rastrear precedentes", run: toggle("sources") },
    nextError: { label: "Ir para o próximo erro da aba", text: "Próximo erro", icon: "nextError", words: "verificar #n/d #valor #ref", run: actions.nextError },
  });

  const data = group({
    sortAscending: { label: "Classificar em ordem crescente", text: "Crescente", icon: "sortAscending", words: "ordenar a z menor", run: () => actions.sort(false) },
    sortDescending: { label: "Classificar em ordem decrescente", text: "Decrescente", icon: "sortDescending", words: "ordenar z a maior", run: () => actions.sort(true) },
    sortCustom: { label: "Classificar por várias colunas…", text: "Classificar…", icon: "sortCustom", words: "ordenar personalizada niveis", run: () => onDialog("sort") },
    filter: { label: filter ? "Tirar o filtro" : "Filtrar a lista", text: "Filtro", shortcut: "Ctrl+Shift+L", icon: "filter", pressed: filter !== null, words: "autofiltro filtrar", run: actions.toggleFilter },
    clearFilter: { label: "Limpar o filtro e mostrar todas as linhas", text: "Limpar filtro", icon: "clearFilter", disabled: !isFiltering, words: "tirar", run: () => actions.clearFilter() },
    filterByValue: { label: "Filtrar pelo valor da célula", text: "Filtrar pelo valor", icon: "filterValue", words: "igual selecionada", run: actions.filterByValue },
    removeDuplicates: { label: "Remover linhas repetidas", text: "Remover repetidas", icon: "removeDuplicates", words: "duplicatas duplicadas", run: actions.removeDuplicates },
    splitText: { label: "Dividir o texto em colunas…", text: "Texto em colunas", icon: "splitText", words: "separar delimitador virgula", run: () => onDialog("split") },
    toNumbers: { label: "Converter texto em número", text: "Texto em número", icon: "toNumber", words: "transformar", run: actions.toNumbers },
    validation: { label: "Validação de dados…", text: "Validação de dados", icon: "validation", pressed: actions.activeValidation !== null, words: "lista suspensa opcoes restringir regra permitir", run: () => onDialog("validation") },
    nextInvalid: { label: "Ir para o próximo valor inválido da aba", text: "Próximo inválido", icon: "nextInvalid", words: "validacao circular verificar", run: actions.nextInvalid },
    goalSeek: { label: "Atingir meta…", text: "Atingir meta", icon: "goal", words: "teste de hipoteses resultado objetivo simular descobrir valor", run: () => onDialog("goal") },
    trimText: { label: "Tirar espaços sobrando", text: "Tirar espaços", icon: "trimText", words: "arrumar limpar", run: () => actions.transformText("trim") },
    upperCase: { label: "Passar para maiúsculas", text: "Maiúsculas", icon: "upperCase", words: "caixa alta texto", run: () => actions.transformText("upper") },
    lowerCase: { label: "Passar para minúsculas", text: "Minúsculas", icon: "lowerCase", words: "caixa baixa texto", run: () => actions.transformText("lower") },
    titleCase: { label: "Primeira letra de cada nome em maiúscula", text: "Nomes Próprios", icon: "titleCase", words: "iniciais capitalizar texto", run: () => actions.transformText("title") },
  });

  const window = group({
    gridlines: { label: "Linhas de grade", text: "Linhas de grade", icon: "gridlines", pressed: view.gridlines, words: "mostrar", run: toggle("gridlines") },
    formulaBar: { label: "Barra de fórmulas", text: "Barra de fórmulas", icon: "formulaBar", pressed: view.formulaBar, words: "mostrar", run: toggle("formulaBar") },
    panel: { label: "Painel de propriedades", text: "Propriedades", icon: "panel", pressed: view.panel, words: "mostrar lateral", run: toggle("panel") },
    collapse: { label: view.collapsed ? "Mostrar a faixa de opções" : "Recolher a faixa de opções", text: "Recolher faixa", icon: "collapseRibbon", shortcut: "Ctrl+F1", pressed: view.collapsed, words: "esconder menu ribbon", run: toggle("collapsed") },
    zoomIn: { label: "Aumentar zoom", text: "Aumentar", icon: "zoomIn", words: "ampliar", run: () => onZoom(zoom + 0.1) },
    zoomOut: { label: "Diminuir zoom", text: "Diminuir", icon: "zoomOut", words: "reduzir", run: () => onZoom(zoom - 0.1) },
    zoomNormal: { label: "Zoom de 100%", text: "100%", icon: "actualSize", words: "tamanho normal", run: () => onZoom(1) },
    zoomSelection: { label: "Ajustar o zoom à seleção", text: "Na seleção", icon: "zoomSelection", words: "ampliar", run: context.onZoomToSelection },
    fullScreen: { label: "Tela cheia", text: "Tela cheia", icon: "fullScreen", shortcut: "F11", words: "maximizar", run: context.onFullScreen },
    freezeCell: { label: "Congelar até a célula selecionada", icon: "freezeBoth", words: "paineis fixar", run: () => actions.freeze("cell") },
    freezeRow: { label: "Congelar a primeira linha", icon: "freezeRow", words: "paineis fixar titulo cabecalho", run: () => actions.freeze("row") },
    freezeColumn: { label: "Congelar a primeira coluna", icon: "freezeColumn", words: "paineis fixar", run: () => actions.freeze("col") },
    unfreeze: { label: "Descongelar painéis", disabled: !actions.isFrozen, words: "soltar", run: () => actions.freeze("none") },
  });

  const noTable = table === null;
  const tables = group({
    tableRow: { label: "Inserir linhas na tabela, acima", disabled: noTable, run: () => actions.onTable("insertRow") },
    tableRowAtEnd: { label: "Nova linha no fim da tabela", text: "Linha no fim", icon: "insertRow", disabled: noTable, run: () => actions.onTable("appendRow") },
    tableColumn: { label: "Inserir coluna na tabela, à esquerda", text: "Coluna à esquerda", icon: "insertColumn", disabled: noTable, run: () => actions.onTable("insertColumn") },
    deleteTableRow: { label: "Excluir linhas da tabela", text: "Excluir linhas", icon: "deleteRow", disabled: noTable, run: () => actions.onTable("deleteRow") },
    deleteTableColumn: { label: "Excluir coluna da tabela", text: "Excluir coluna", icon: "deleteColumn", disabled: noTable, run: () => actions.onTable("deleteColumn") },
    totals: { label: "Linha de totais da tabela", text: "Linha de totais", icon: "sum", disabled: noTable, words: "soma", run: () => actions.onTable("toggleTotals") },
    convertToRange: { label: "Converter a tabela em intervalo", text: "Converter em intervalo", icon: "removeTable", disabled: noTable, words: "desfazer", run: actions.convertToRange },
  });

  const inserting = { ...insert, ...chartTools };
  return {
    all: { ...file, ...home, ...inserting, ...formulas, ...data, ...window, ...tables },
    /** Onde cada comando fica, para a pesquisa dizer. */
    places: [
      ["Página Inicial", home],
      ["Inserir", inserting],
      ["Fórmulas", formulas],
      ["Dados", data],
      ["Exibir", window],
      ["Tabela", tables],
      ["Arquivo", file],
    ] as [string, Record<string, Tool>][],
  };
}

export type Tools = ReturnType<typeof useTools>["all"];
export type ToolId = keyof Tools;

const pad = (part: number) => String(part).padStart(2, "0");
const today = (date = new Date()) => `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()}`;
const now = (date = new Date()) => `${pad(date.getHours())}:${pad(date.getMinutes())}`;

export interface FoundTool {
  id: string;
  place: string;
  tool: Tool;
}

/** Procura comandos por palavras em qualquer ordem, sem ligar para acentos. Os que começam pelo que foi escrito vêm antes. */
export function searchTools(places: readonly [string, Record<string, Tool>][], text: string): FoundTool[] {
  const words = plain(text).split(/\s+/).filter(Boolean);
  if (words.length === 0) return [];
  const found = places.flatMap(([place, tools]) =>
    Object.entries(tools).flatMap(([id, tool]) => {
      const name = plain(`${tool.label} ${tool.text ?? ""}`);
      const parts = `${name} ${plain(tool.words ?? "")} ${plain(place)}`.split(/[\s:]+/);
      if (!words.every((word) => parts.some((part) => part.startsWith(word)))) return [];
      const rank = name.startsWith(words.join(" ")) ? 0 : words.every((word) => name.split(" ").some((part) => part.startsWith(word))) ? 1 : 2;
      return [{ id, place, tool, rank }];
    }),
  );
  return found.sort((a, b) => a.rank - b.rank || Number(a.tool.disabled ?? false) - Number(b.tool.disabled ?? false));
}

const plain = (text: string) => text.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();

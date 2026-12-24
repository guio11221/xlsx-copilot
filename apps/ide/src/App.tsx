import { formatAddress, isSameSheet, previewWorkbook, printSheetPrefix, toPortuguese, type Position, type PreviewSheet, type WorkbookSpec } from "@xlsx-copilot/core";
import { flushSync } from "react-dom";
import { useCallback, useEffect, useEffectEvent, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent } from "react";
import type { MenuCommand } from "../shared/desktop-api.ts";
import { createChartActions, type CopiedChart } from "./chart/chart-actions.ts";
import { ChartMenu } from "./chart/ChartMenu.tsx";
import { findChartReferences } from "./chart/references.ts";
import type { Look } from "./document/clip.ts";
import { useConversions } from "./convert/useConversions.ts";
import type { BorderLine } from "./document/style.ts";
import { useDocument } from "./document/useDocument.ts";
import { EditorInput } from "./editing/EditorInput.tsx";
import { FormulaHelp } from "./editing/FormulaHelp.tsx";
import { cycleReference, describeArea, findReferences, suggestFunctions } from "./editing/references.ts";
import { useCellEditor, type EditorField } from "./editing/useCellEditor.ts";
import { indexCells, type SheetCells } from "./grid/cells.ts";
import { withLooks } from "./grid/looks.ts";
import { Grid } from "./grid/Grid.tsx";
import { measureText } from "./grid/measure.ts";
import { createMetrics, pixelsToPoints, pixelsToWidth } from "./grid/metrics.ts";
import { clampPosition, fitSelection, isOneCell, isWholeColumns, isWholeRows, jump, selectCell, selectLines, selectRange, step, stepInsideVisible, toShown, type Selection } from "./grid/selection.ts";
import { DEFAULT_FONT_SIZE, fontFamilyOf, fontSizeOf, verticalAlignOf } from "./grid/text.ts";
import { wrapLines } from "./grid/wrap.ts";
import { Icon } from "./icons/Icon.tsx";
import { Inspector } from "./inspector/Inspector.tsx";
import { locateProblem, type ProblemLocation } from "./problems/locate.ts";
import { ProblemPanel } from "./problems/ProblemPanel.tsx";
import { ImportPanel } from "./project/ImportPanel.tsx";
import { LoadingDialog } from "./project/LoadingDialog.tsx";
import { SaveDialog } from "./project/SaveDialog.tsx";
import { useFileDrop } from "./project/useFileDrop.ts";
import { useProject, type ImportReport, type Notice } from "./project/useProject.ts";
import { ConditionDialog } from "./rules/ConditionDialog.tsx";
import type { ConditionType } from "./rules/drafts.ts";
import { GoalDialog } from "./rules/GoalDialog.tsx";
import { ValidationDialog } from "./rules/ValidationDialog.tsx";
import { createSheetActions, type Copied, type SheetActions } from "./sheet-actions.ts";
import { ContextMenu } from "./shell/ContextMenu.tsx";
import { FindBar } from "./shell/FindBar.tsx";
import { FormulaBar } from "./shell/FormulaBar.tsx";
import type { Anchor } from "./shell/Menu.tsx";
import { Ribbon } from "./shell/ribbon/Ribbon.tsx";
import { SheetTabs } from "./shell/SheetTabs.tsx";
import { SizeDialog } from "./shell/SizeDialog.tsx";
import { SortDialog } from "./shell/SortDialog.tsx";
import { SplitDialog } from "./shell/SplitDialog.tsx";
import { StatusBar, ZOOM } from "./shell/StatusBar.tsx";
import { TitleBar } from "./shell/TitleBar.tsx";
import { ToolPanel, type OpenPanel } from "./shell/ToolPanel.tsx";
import { useTools, type DialogKind, type Tool, type ViewState } from "./shell/tools.ts";
import { StartScreen } from "./start/StartScreen.tsx";

const START = selectCell({ row: 1, col: 1 });
const ARROWS: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

const ignore = () => undefined;

/** As teclas que chamam o mesmo comando com ou sem Shift têm a letra só uma vez. */
const TOOL_KEYS: Record<string, string> = {
  b: "bold", i: "italic", u: "underline", d: "fillDown", r: "fillRight", g: "goTo",
  Digit1: "formats", Digit5: "strike", Digit9: "hideRows", Digit0: "hideColumns", "shift+Digit9": "showRows",
  "shift+l": "filter", ";": "date", "shift+:": "time", "shift+;": "time",
};

const FILE_KEYS: Record<string, MenuCommand> = { n: "new", o: "open", s: "save", e: "export" };

type OpenDialog =
  | { kind: "rowHeight" | "columnWidth"; value: number }
  | { kind: "validation" | "goal" }
  | { kind: "condition"; start: ConditionType | null }
  | { kind: "sort"; source: NonNullable<ReturnType<SheetActions["sortSource"]>> }
  | { kind: "split"; source: NonNullable<ReturnType<SheetActions["splitSource"]>> };

/** Onde abre um painel chamado pelo teclado, que não tem um botão por perto. */
const centre = (): Anchor => ({ x: Math.max(window.innerWidth / 2 - 190, 0), y: 160 });

/** Tira a célula ativa de uma linha que o filtro escondeu. */
function leaveFiltered(selection: Selection, cells: SheetCells): Selection {
  const { active, area } = selection;
  if (!cells.filteredRows.has(active.row)) return selection;
  if (isOneCell(selection, cells)) return selectCell(toShown(active, 1, 0, cells));
  return { ...selection, active: stepInsideVisible(area, active, 1, 0, cells) };
}

/** A aba com as fórmulas escritas nas células, no lugar dos resultados. */
function withFormulas(sheet: PreviewSheet): PreviewSheet {
  return {
    ...sheet,
    cells: sheet.cells.map(({ format, ...cell }) =>
      cell.formula === undefined ? { ...cell, ...(format && { format }) } : { ...cell, value: `=${toPortuguese(cell.formula)}`, style: { ...cell.style, align: "left" } },
    ),
  };
}

/** Junta as partes do aplicativo: o documento, a seleção, a edição e as barras. */
export function App() {
  const [notice, setNotice] = useState<Notice | null>(null);
  const reportError = useCallback((text: string) => setNotice({ kind: "error", text }), []);
  const inform = useCallback((text: string) => setNotice({ kind: "info", text }), []);
  const { spec, canUndo, canRedo, run, undo, redo, load } = useDocument(reportError);

  const [sheet, setSheet] = useState(0);
  /** Aba mostrada enquanto se escolhe uma célula dela para uma fórmula escrita em `sheet`. */
  const [peeked, setPeeked] = useState<number | null>(null);
  /** Cada aba lembra a própria seleção. */
  const [selections, setSelections] = useState<Record<number, Selection>>({});
  const [copied, setCopied] = useState<Copied | null>(null);
  /** O painel de um comando: cores, bordas, filtro, símbolos. */
  const [panel, setPanel] = useState<OpenPanel | null>(null);
  const [borderLine, setBorderLine] = useState<BorderLine>({});
  /** A janela de um comando, com o que ela precisa saber do momento em que abriu. */
  const [dialog, setDialog] = useState<OpenDialog | null>(null);
  /** Conta os documentos abertos, para cada um começar com a grade no topo, e não na rolagem do anterior. */
  const [opened, setOpened] = useState(0);
  /** O gráfico selecionado. Um novo precisa aparecer na tela. */
  const [chosenChart, setChosenChart] = useState<{ sheet: number; id: string; isNew: boolean } | null>(null);
  const [copiedChart, setCopiedChart] = useState<CopiedChart | null>(null);
  const [view, setView] = useState<ViewState>({ gridlines: true, formulaBar: true, panel: false, problems: false, formulas: false, sources: false, collapsed: false });
  const changeView = (change: Partial<ViewState>) => setView((now) => ({ ...now, ...change }));
  const [findBar, setFindBar] = useState<"closed" | "find" | "replace">("closed");
  /** O pincel ligado: a aparência copiada e a seleção de onde ela veio. */
  const [painter, setPainter] = useState<{ looks: Look[][]; from: Selection } | null>(null);
  const [zoom, setZoom] = useState(1);
  /** Diferenças da planilha aberta em relação ao arquivo original. */
  const [imported, setImported] = useState<ImportReport | null>(null);
  /** `first` é a tela inicial ao abrir o aplicativo, antes de haver um documento em uso. */
  const [start, setStart] = useState<"first" | "open" | "closed">("first");
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null);
  const [highlighted, setHighlighted] = useState(0);
  const cellInput = useRef<HTMLTextAreaElement>(null);
  const barInput = useRef<HTMLTextAreaElement>(null);
  const nameBox = useRef<HTMLInputElement>(null);
  const toolSearch = useRef<HTMLInputElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const workspace = useRef<HTMLElement>(null);
  /** Coluna em que o usuário começou a andar com Tab. Enter volta a ela, como no Excel. */
  const tabStart = useRef<number | null>(null);

  const preview = useMemo(() => previewWorkbook(spec), [spec]);
  // Desfazer pode remover a aba em que o usuário estava.
  const sheetIndex = Math.min(sheet, spec.sheets.length - 1);
  const current = preview.sheets[sheetIndex]!;
  const cells = useMemo(() => indexCells(current), [current]);
  const sheetNames = useMemo(() => spec.sheets.map(({ name }) => name), [spec.sheets]);
  const chosen = selections[sheetIndex] ?? START;
  const selection = useMemo(() => leaveFiltered(fitSelection(chosen, cells), cells), [chosen, cells]);
  const oneCell = isOneCell(selection, cells);
  const { active, area } = selection;

  const select = useCallback(
    (next: Selection) => {
      setChosenChart(null);
      setSelections((all) => ({ ...all, [sheetIndex]: next }));
    },
    [sheetIndex],
  );
  const focusGrid = useCallback(() => cellInput.current?.focus({ preventScroll: true }), []);
  const closePanel = useCallback(() => {
    setPanel(null);
    focusGrid();
  }, [focusGrid]);
  const changeZoom = (next: number) => setZoom(Math.round(Math.min(Math.max(next, ZOOM.min), ZOOM.max) * 10) / 10);

  // As ações dependem do editor, e o editor grava por meio delas.
  const writeText = useRef<(text: string) => boolean>(() => false);
  const editor = useCellEditor({ onCommit: useCallback((text: string) => writeText.current(text), []), sheetNames });
  const { editing } = editor;
  const actions = createSheetActions({
    spec, sheetIndex, sheets: preview.sheets, cells, selection, copied, editor, run,
    onSelect: select, onCopied: setCopied, onError: reportError, onInfo: inform,
  });
  const selectedChart = chosenChart?.sheet === sheetIndex ? chosenChart.id : null;
  const charts = createChartActions({
    spec, sheetIndex, sheets: preview.sheets, selected: selectedChart, actions, ready: () => editor.commit(), run,
    onSelect: (id, isNew = false) => setChosenChart(id === null ? null : { sheet: sheetIndex, id, isNew }),
    onError: reportError,
  });
  useLayoutEffect(() => {
    writeText.current = (text) => {
      // Depois de uma edição, colar repetiria um conteúdo que já pode ter mudado.
      setCopied(null);
      return actions.writeText(active, text);
    };
  });

  // Concluir ou cancelar a fórmula já traz de volta a aba em que ela está.
  const shownIndex = editing && peeked !== null && peeked < spec.sheets.length ? peeked : sheetIndex;
  const isPeeking = shownIndex !== sheetIndex;
  const shown = preview.sheets[shownIndex]!;
  const shownCells = useMemo(() => (shown === current ? cells : indexCells(shown)), [shown, current, cells]);
  const shownChoice = selections[shownIndex] ?? START;
  const shownSelection = useMemo(() => fitSelection(shownChoice, shownCells), [shownChoice, shownCells]);
  const showsFormulas = view.formulas;
  // Só a grade vê as fórmulas como texto. O resto continua com os resultados.
  const drawn = useMemo(() => withLooks(showsFormulas ? withFormulas(shown) : shown), [showsFormulas, shown]);
  const drawnCells = useMemo(() => (drawn === shown ? shownCells : indexCells(drawn)), [drawn, shown, shownCells]);
  const metrics = useMemo(() => createMetrics(drawn, zoom), [drawn, zoom]);

  const loadProject = useCallback(
    (next: WorkbookSpec) => {
      load(next);
      setOpened((count) => count + 1);
      setSheet(0);
      setSelections({});
      setCopied(null);
      setChosenChart(null);
      setCopiedChart(null);
      setImported(null);
      setStart("closed");
    },
    [load],
  );
  const { execute, name, unsaved, question, loading, saving } = useProject({ spec, onLoad: loadProject, onUndo: undo, onRedo: redo, onNotice: setNotice, onImport: setImported });

  // A planilha que acabou de abrir entra no lugar da outra, para a troca ser percebida.
  useLayoutEffect(() => {
    if (opened === 0 || matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    workspace.current?.animate([{ opacity: 0, transform: "translateY(12px)" }, {}], { duration: 320, easing: "cubic-bezier(0.2, 0.7, 0.2, 1)" });
  }, [opened]);

  const isDropping = useFileDrop((dropped) => editor.commit() && void execute({ dropped }));

  const conversions = useConversions();

  // O pincel age quando o botão do mouse é solto, com a área de destino completa.
  const paint = useEffectEvent(() => {
    if (!painter || selection === painter.from) return;
    setPainter(null);
    actions.paintLooks(painter.looks);
  });
  useEffect(() => {
    if (!painter) return;
    // A última mudança da seleção pode ainda não ter chegado à tela.
    const onPointerUp = () => setTimeout(paint, 30);
    window.addEventListener("pointerup", onPointerUp);
    return () => window.removeEventListener("pointerup", onPointerUp);
  }, [painter]);

  const problems = useMemo(
    () => preview.problems.map((problem) => ({ ...problem, location: locateProblem(problem.path, spec, preview.sheets) })),
    [preview, spec],
  );
  const problemCells = useMemo(
    () => new Set(problems.flatMap(({ location: { sheet, cell } }) => (cell && sheet === shownIndex ? [formatAddress(cell)] : []))),
    [problems, shownIndex],
  );
  const selectedCells = useMemo(() => (oneCell ? [] : cells.within(area).filter(cells.isShown)), [cells, area, oneCell]);

  // Uma edição pode fazer a linha deixar de atender ao filtro. Sem um aviso, pareceria que ela se perdeu.
  const criteria = JSON.stringify(spec.sheets[sheetIndex]!.filter ?? null);
  const lastFiltered = useRef({ sheetIndex, criteria, rows: cells.filteredRows });
  useEffect(() => {
    const before = lastFiltered.current;
    lastFiltered.current = { sheetIndex, criteria, rows: cells.filteredRows };
    if (before.sheetIndex !== sheetIndex || before.criteria !== criteria || before.rows === cells.filteredRows) return;
    const gone = [...cells.filteredRows].filter((row) => !before.rows.has(row));
    if (gone.length > 0) inform(gone.length === 1 ? `A linha ${gone[0]} não atende mais ao filtro e foi escondida.` : `${gone.length} linhas não atendem mais ao filtro e foram escondidas.`);
  }, [sheetIndex, criteria, cells, inform]);

  const { latest: latestEditing } = editor;
  // Uma janela aberta prende o foco. Quando ela fecha, o teclado volta para a planilha.
  const isWaiting = Boolean(question) || Boolean(loading);
  useEffect(() => {
    if (!latestEditing.current && start === "closed" && !isWaiting) focusGrid();
  }, [focusGrid, latestEditing, opened, shownIndex, start, isWaiting]);
  // Um aviso some sozinho; um erro também, mas dá tempo de ler.
  useEffect(() => {
    if (!notice) return;
    const timer = setTimeout(() => setNotice(null), notice.kind === "error" ? 9000 : 4000);
    return () => clearTimeout(timer);
  }, [notice]);

  // Edição

  const suggestions = useMemo(() => (editing ? suggestFunctions(editing.text, editor.caret) : null), [editing, editor.caret]);
  const names = suggestions?.names ?? [];
  /** A fórmula da célula selecionada, quando é para mostrar de onde vêm os dados dela. */
  const sourceFormula = view.sources && actions.activeCell?.formula !== undefined ? actions.editTextAt(active) : null;
  const references = useMemo(
    () =>
      editing
        ? findReferences(editing.text).filter(({ sheet: name }) => (name === null ? !isPeeking : isSameSheet(name, sheetNames[shownIndex]!)))
        : selectedChart === null && sourceFormula !== null
          ? findReferences(sourceFormula).filter(({ sheet: name }) => name === null || isSameSheet(name, sheetNames[shownIndex]!))
          : findChartReferences(preview.sheets[sheetIndex]!.charts.find(({ id }) => id === selectedChart), sheetNames[shownIndex]!),
    [editing, isPeeking, sheetNames, shownIndex, preview, sheetIndex, selectedChart, sourceFormula],
  );

  const startEditing = (field: EditorField = "cell") => {
    const text = actions.editTextAt(active);
    setChosenChart(null);
    setPeeked(null);
    editor.start(text, text, "edit", field);
    editor.placeCaret(text.length);
  };
  const startTyping = (field: EditorField) => (text: string, caret: number) => {
    setHighlighted(0);
    setNotice(null);
    setChosenChart(null);
    setPeeked(null);
    editor.start(text, actions.editTextAt(active), field === "cell" ? "enter" : "edit", field);
    editor.moveCaret(caret);
  };
  /** Escreve na célula como se fosse digitado, para poder continuar ou desistir com Esc. */
  const type = (text: string) => {
    focusGrid();
    startTyping("cell")(text, text.length);
    editor.placeCaret(text.length);
  };
  const typeSymbol = (symbol: string) => {
    if (actions.activeCell?.formula !== undefined) return inform("A célula tem uma fórmula. Escolha outra para o símbolo, ou edite a fórmula com F2.");
    type(actions.editTextAt(active) + symbol);
  };
  const move = (position: Position) => select(selectCell(clampPosition(position)));

  /** Conclui a edição e anda. Dentro de uma seleção, dá a volta nela. */
  const advance = (rows: number, cols: number, byTab: boolean) => {
    if (!editor.commit()) return;
    if (!oneCell && !isWholeColumns(area) && !isWholeRows(area)) {
      const next = stepInsideVisible(area, active, rows, cols, cells);
      return select({ active: next, head: next, area });
    }
    if (byTab) {
      tabStart.current ??= active.col;
      const { table } = actions;
      // Tab na última célula de uma tabela cria outra linha.
      if (cols === 1 && table && active.row === table.area.bottom && active.col === table.area.right) {
        tabStart.current = table.area.left;
        return actions.onTable("appendRow");
      }
      return move(step(active, 0, cols, cells));
    }
    const col = tabStart.current ?? active.col;
    tabStart.current = null;
    move({ row: step(active, rows, 0, cells).row, col });
  };

  /** Teclas durante a digitação. Devolve verdadeiro se tratou a tecla. */
  const onEditingKey = (event: KeyboardEvent): boolean => {
    const { key } = event;
    if (names.length > 0) {
      if (key === "ArrowDown" || key === "ArrowUp") {
        setHighlighted((index) => (index + (key === "ArrowDown" ? 1 : -1) + names.length) % names.length);
        return true;
      }
      if (key === "Tab") {
        editor.insertFunction(names[highlighted % names.length]!, suggestions!.start);
        return true;
      }
    }
    if (key === "Escape") {
      editor.cancel();
      setNotice(null);
      focusGrid();
      return true;
    }
    if (key === "Enter") {
      if (event.altKey) {
        const { text } = editor.latest.current!;
        const { selectionStart, selectionEnd } = event.currentTarget as HTMLTextAreaElement;
        editor.setText(`${text.slice(0, selectionStart)}\n${text.slice(selectionEnd)}`, selectionStart + 1);
        return true;
      }
      if (event.ctrlKey) {
        const text = editor.latest.current!.text;
        editor.cancel();
        actions.writeAll(text);
      } else advance(event.shiftKey ? -1 : 1, 0, false);
      if (!editor.latest.current) focusGrid();
      return true;
    }
    if (key === "Tab") {
      advance(0, event.shiftKey ? -1 : 1, true);
      if (!editor.latest.current) focusGrid();
      return true;
    }
    if (key === "F2") {
      const now = editor.latest.current!;
      editor.start(now.text, actions.editTextAt(active), now.mode === "edit" ? "enter" : "edit", now.field);
      return true;
    }
    if (key === "F4") {
      const next = cycleReference(editor.latest.current!.text, editor.caret);
      editor.setText(next.text, next.caret);
      return true;
    }
    if (event.ctrlKey && (key === "PageUp" || key === "PageDown")) {
      selectSheet(shownIndex + (key === "PageUp" ? -1 : 1));
      return true;
    }
    const arrow = ARROWS[key];
    if (!arrow || editing?.mode !== "enter" || event.ctrlKey) return false;
    // Em uma fórmula, as setas também escolhem células, a partir da atual.
    if (editing.text.startsWith("=")) {
      const from = editing.pointed ? pointedAt.current : active;
      const next = clampPosition(step(from, arrow[0], arrow[1], shownCells));
      if (!editor.point(selectCell(next).area, !editing.pointed)) return false;
      pointedAt.current = next;
      return true;
    }
    tabStart.current = null;
    if (editor.commit()) move(step(active, arrow[0], arrow[1], cells));
    return true;
  };
  const pointedAt = useRef<Position>(active);
  const hasList = actions.activeValidation?.type === "list";

  /** Teclas com um gráfico selecionado. As outras valem para a planilha. */
  const onChartKey = (event: KeyboardEvent): boolean => {
    const ctrl = event.ctrlKey || event.metaKey;
    const arrow = ARROWS[event.key];
    if (arrow && !ctrl && !event.altKey) return (charts.nudge(arrow[0], arrow[1]), true);
    if (event.key === "Delete" || event.key === "Backspace") return (charts.remove(), true);
    if (event.key === "Escape") return (setChosenChart(null), true);
    if (event.key === "Enter") return (changeView({ panel: true }), true);
    if (ctrl && event.key.toLowerCase() === "d") return (charts.duplicate(), true);
    return false;
  };

  /** Abre a lista de opções da célula ativa, embaixo dela. */
  const openList = () => {
    if (!editor.commit()) return;
    // O botão fica no canto da célula, e o campo de digitação tem o tamanho dela.
    const anchor = cellInput.current!.getBoundingClientRect();
    setPanel({ kind: "list", anchor });
  };

  /** Teclas com a célula só selecionada. */
  const onSelectionKey = (event: KeyboardEvent): boolean => {
    const { key, shiftKey } = event;
    const ctrl = event.ctrlKey || event.metaKey;
    const from = shiftKey ? selection.head : active;
    const go = (position: Position) => {
      tabStart.current = null;
      const down = Math.sign(position.row - from.row) || 1;
      const next = toShown(clampPosition(position), down, Math.sign(position.col - from.col) || 1, cells);
      select(shiftKey ? selectRange(active, next) : selectCell(next));
      return true;
    };
    const arrow = ARROWS[key];
    if (arrow && !event.altKey) {
      const [rows, cols] = arrow;
      if (shiftKey && isWholeColumns(area) && cols !== 0) return (select(selectLines("col", active.col, clampPosition({ row: 1, col: selection.head.col + cols }).col)), true);
      if (shiftKey && isWholeRows(area) && rows !== 0) return (select(selectLines("row", active.row, clampPosition({ row: selection.head.row + rows, col: 1 }).row)), true);
      return go(ctrl ? jump(from, rows, cols, cells) : step(from, rows, cols, cells));
    }
    if (event.altKey && !ctrl && key === "ArrowDown" && hasList) return (openList(), true);
    const pageRows = Math.max(Math.floor((scroller.current?.clientHeight ?? 600) / metrics.rows.sizeOf(active.row)) - 3, 1);
    switch (key) {
      case "Enter":
        return (advance(shiftKey ? -1 : 1, 0, false), true);
      case "Tab":
        if (ctrl) return false;
        return (advance(0, shiftKey ? -1 : 1, true), true);
      case "Home":
        return go({ row: ctrl ? 1 : from.row, col: 1 });
      case "End":
        return ctrl ? go({ row: cells.used.bottom, col: cells.used.right }) : false;
      case "PageUp":
      case "PageDown":
        if (ctrl) return (selectSheet(sheetIndex + (key === "PageUp" ? -1 : 1)), true);
        return go({ row: from.row + (key === "PageUp" ? -pageRows : pageRows), col: from.col });
      case "F2":
        return (startEditing(), true);
      case "Delete":
        return (actions.clearContents(), true);
      case "Backspace":
        startTyping("cell")("", 0);
        return true;
      case "Escape":
        setCopied(null);
        setPainter(null);
        setNotice(null);
        return true;
      case " ":
        if (ctrl) return (select(selectLines("col", area.left, area.right)), true);
        if (shiftKey) return (select(selectLines("row", area.top, area.bottom)), true);
        return false;
    }
    if (event.altKey && !ctrl && (key === "=" || event.code === "Equal")) return (actions.autoSum("SUM"), true);
    // AltGr chega como Ctrl+Alt e serve para digitar símbolos.
    if (!ctrl || event.altKey) return false;
    const shift = shiftKey ? "shift+" : "";
    const tool = TOOL_KEYS[shift + key.toLowerCase()] ?? TOOL_KEYS[shift + event.code];
    if (tool) return (toolsById[tool]!.run(centre()), true);
    switch (key.toLowerCase()) {
      case "a":
        return (actions.selectRegion(), true);
      case "t":
        if (!actions.table) actions.createTable();
        return true;
      case "v":
        if (!shiftKey) return false;
        // Sem nada copiado daqui, o texto de fora já vem sem formatação.
        if (actions.canPasteSpecial) actions.pasteSpecial("values");
        else editClipboard("paste");
        return true;
      case "+":
      case "=":
        return (actions.insertLines(isWholeColumns(area) ? "col" : "row"), true);
      case "-":
        return (actions.deleteLines(isWholeColumns(area) ? "col" : "row"), true);
    }
    return false;
  };

  const onKeyDown = (event: KeyboardEvent) => {
    // Durante a composição de um caractere acentuado, as teclas pertencem ao sistema.
    if (event.nativeEvent.isComposing) return;
    // Enquanto edita, Ctrl+Z desfaz a digitação, e não o documento.
    if (editor.latest.current && event.ctrlKey && /^[zy]$/i.test(event.key)) return event.stopPropagation();
    const isHandled = editor.latest.current ? onEditingKey(event) : (charts.current !== null && onChartKey(event)) || onSelectionKey(event);
    if (isHandled) event.preventDefault();
  };

  // Navegação

  /** Quem precisa de um campo da barra de fórmulas precisa dela na tela já. */
  const showFormulaBar = () => {
    if (!view.formulaBar) flushSync(() => changeView({ formulaBar: true }));
  };
  const selectSheet = (index: number) => {
    if (index < 0 || index >= spec.sheets.length) return;
    if (editor.canPoint()) {
      // O campo da célula some junto com a aba, então a digitação segue na barra de fórmulas.
      const { caret } = editor;
      showFormulaBar();
      barInput.current!.focus();
      editor.placeCaret(caret);
      setPeeked(index);
      return;
    }
    if (!editor.commit()) return;
    setSheet(index);
    focusGrid();
  };
  const goToProblem = ({ sheet: problemSheet, cell }: Pick<ProblemLocation, "sheet" | "cell">) => {
    setSheet(problemSheet);
    if (cell) setSelections((all) => ({ ...all, [problemSheet]: selectCell(cell) }));
    focusGrid();
  };
  const addSheet = () => {
    if (!editor.commit() || !run({ type: "addSheet" })) return;
    setSelections((all) => ({ ...all, [spec.sheets.length]: START }));
    setSheet(spec.sheets.length);
  };
  /** Depois de mexer nas abas, as seleções lembradas seriam de outras. */
  const changeSheets = (command: Parameters<typeof run>[0], next: number) => {
    if (!editor.commit() || !run(command)) return;
    setSelections({});
    setCopied(null);
    setChosenChart(null);
    setCopiedChart(null);
    setSheet(Math.max(next, 0));
  };
  /** Leva a seleção, ou o gráfico selecionado, para a área de transferência. */
  const copyToClipboard = (clipboard: DataTransfer, cut: boolean) => {
    const chart = charts.copy(cut);
    if (chart) {
      setCopied(null);
      setCopiedChart(chart);
    }
    const text = chart ? chart.text : actions.copy(cut);
    if (text !== null) clipboard.setData("text/plain", text);
  };
  const editClipboard = (action: "cut" | "copy" | "paste") => {
    focusGrid();
    window.desktop.edit(action);
  };

  /** O maior zoom em que a seleção cabe inteira na tela. */
  const zoomToSelection = () => {
    const box = scroller.current;
    if (!box) return;
    const last = { row: Math.min(area.bottom, Math.max(cells.used.bottom, area.top)), col: Math.min(area.right, Math.max(cells.used.right, area.left)) };
    const width = metrics.cols.endOf(last.col) - metrics.cols.startOf(area.left);
    const height = metrics.rows.endOf(last.row) - metrics.rows.startOf(area.top);
    // Os cabeçalhos das linhas e das colunas ocupam uma parte.
    changeZoom(Math.floor(Math.min((box.clientWidth - 60) / width, (box.clientHeight - 40) / height) * zoom * 10) / 10);
  };
  const openDialog = (kind: DialogKind) => {
    if (!editor.commit()) return;
    if (kind === "sort") {
      const source = actions.sortSource();
      if (source) setDialog({ kind, source });
    } else if (kind === "split") {
      const source = actions.splitSource();
      if (source) setDialog({ kind, source });
    } else if (kind === "validation" || kind === "goal") setDialog({ kind });
    else if (kind === "rowHeight") setDialog({ kind, value: current.rowHeights.get(active.row) ?? pixelsToPoints(Math.round(metrics.rows.sizeOf(active.row) / zoom)) });
    else setDialog({ kind, value: current.columnWidths.get(active.col) ?? pixelsToWidth(Math.round(metrics.cols.sizeOf(active.col) / zoom)) });
  };
  const closeDialog = () => {
    setDialog(null);
    focusGrid();
  };

  const { all: tools, places } = useTools({
    actions,
    charts,
    view,
    onView: changeView,
    zoom,
    onZoom: changeZoom,
    onZoomToSelection: zoomToSelection,
    onFullScreen: () => void (document.fullscreenElement ? document.exitFullscreen() : document.documentElement.requestFullscreen()),
    isPainting: painter !== null,
    onPainter: () => editor.commit() && setPainter(painter ? null : { looks: actions.copyLooks(), from: selection }),
    onEdit: editClipboard,
    onFile: (command) => {
      if (command === "undo") undo();
      else if (command === "redo") redo();
      else if (editor.commit()) void execute(command);
    },
    canExport: problems.length === 0,
    canUndo,
    canRedo,
    onFind: (replaces) => editor.commit() && setFindBar(replaces ? "replace" : "find"),
    onGoTo: () => {
      showFormulaBar();
      nameBox.current?.focus();
    },
    onAddSheet: addSheet,
    onPanel: (kind, anchor) => editor.commit() && setPanel({ kind, anchor }),
    onDialog: openDialog,
    onCondition: (start) => editor.commit() && setDialog({ kind: "condition", start }),
    onType: (text) => {
      if (!editor.latest.current) type(text);
    },
  });
  const toolsById: Record<string, Tool> = tools;

  const onWindowKey = useEffectEvent((event: globalThis.KeyboardEvent) => {
    if (event.defaultPrevented) return;
    const windowTool = event.key === "F11" ? tools.fullScreen : event.key === "F1" && event.ctrlKey ? tools.collapse : null;
    if (windowTool && start === "closed") {
      event.preventDefault();
      return windowTool.run(centre());
    }
    if (event.altKey && !event.ctrlKey && event.key.toLowerCase() === "q" && start === "closed") {
      event.preventDefault();
      if (editor.commit()) toolSearch.current?.focus();
      return;
    }
    if ( !(event.ctrlKey || event.metaKey) || event.altKey) return;
    const key = event.key.toLowerCase();
    // Na tela inicial, a planilha está escondida: só valem os atalhos de arquivo.
    if (start !== "closed" && !(key in FILE_KEYS)) return;
    const isUndo = key === "z" && !event.shiftKey;
    if (isUndo || key === "y" || key === "z") {
      // Impede o desfazer do próprio campo de texto, que brigaria com o nosso.
      event.preventDefault();
      if (isUndo) undo();
      else redo();
    } else if (key in FILE_KEYS) {
      // Com o evento cancelado, o atalho igual do menu do aplicativo não dispara.
      event.preventDefault();
      if (editor.commit()) void execute(event.shiftKey && key === "s" ? "saveAs" : FILE_KEYS[key]!);
    } else if (key === "f" || key === "h") {
      event.preventDefault();
      if (editor.commit()) setFindBar(key === "f" ? "find" : "replace");
    }
  });
  useEffect(() => {
    const listener = (event: globalThis.KeyboardEvent) => onWindowKey(event);
    window.addEventListener("keydown", listener);
    return () => window.removeEventListener("keydown", listener);
  }, []);

  const listed = current.filter ? actions.lastFilteredRow() - current.filter.area.top : 0;
  const { activeCell, target, activeValidation } = actions;
  const hint = activeValidation?.prompt;
  const fontSize = (activeCell ? fontSizeOf(activeCell) : DEFAULT_FONT_SIZE) * (4 / 3) * zoom;
  const fontFamily = fontFamilyOf(activeCell?.style);
  const inputProps = {
    editor,
    onKeyDown,
    onBlur: (event: React.FocusEvent) => {
      // Passar da célula para a barra de fórmulas continua a mesma edição.
      if (event.relatedTarget === barInput.current || event.relatedTarget === cellInput.current) return;
      editor.commit(true);
    },
  };

  return (
    <>
      <div className="app" inert={start !== "closed"}>
        <TitleBar name={name} status={saving ? "Salvando…" : unsaved ? "Não salvo" : "xlsx-copilot"} tools={tools} places={places} searchRef={toolSearch} onLeave={focusGrid} />
        <Ribbon tools={tools} actions={actions} charts={charts} view={view} onFile={() => editor.commit() && setStart("open")} onLeave={focusGrid} />
        {panel && <ToolPanel panel={panel} actions={actions} line={borderLine} onLine={setBorderLine} onSymbol={typeSymbol} onClose={closePanel} />}
        {(dialog?.kind === "rowHeight" || dialog?.kind === "columnWidth") && (
          <SizeDialog
            title={dialog.kind === "rowHeight" ? "Altura da linha" : "Largura da coluna"}
            label={dialog.kind === "rowHeight" ? "Altura, em pontos" : "Largura, em caracteres"}
            value={dialog.value}
            max={dialog.kind === "rowHeight" ? 409 : 255}
            onApply={(size) => (dialog.kind === "rowHeight" ? actions.resizeRows(actions.selectedLines("row"), size) : actions.resizeColumns(actions.selectedLines("col"), size))}
            onClose={closeDialog}
          />
        )}
        {dialog?.kind === "sort" && (
          <SortDialog columns={dialog.source.columns} current={dialog.source.current} onSort={(keys) => actions.sortRows(dialog.source.part, keys)} onClose={closeDialog} />
        )}
        {dialog?.kind === "condition" && <ConditionDialog actions={actions} start={dialog.start} range={actions.selectedRange} onClose={closeDialog} />}
        {dialog?.kind === "validation" && <ValidationDialog actions={actions} range={actions.selectedRange} onClose={closeDialog} />}
        {dialog?.kind === "goal" && <GoalDialog actions={actions} formula={activeCell?.formula === undefined ? "" : formatAddress(active)} onClose={closeDialog} />}
        {dialog?.kind === "split" && (
          <SplitDialog
            texts={dialog.source.texts}
            col={dialog.source.col}
            overwrites={(parts) => actions.splitOverwrites(dialog.source, parts)}
            onSplit={(separator) => actions.splitColumn(dialog.source, separator)}
            onClose={closeDialog}
          />
        )}
        {view.formulaBar && (
          <FormulaBar
            nameRef={nameBox}
            address={oneCell ? formatAddress(active) : describeArea(area)}
            editing={editing !== null}
            onGoTo={actions.goTo}
            onCancel={() => {
              editor.cancel();
              focusGrid();
            }}
            onConfirm={() => editor.commit() && focusGrid()}
            onInsertFunction={() => {
              if (!editor.latest.current) type("=");
            }}
            onLeave={focusGrid}
          >
            <EditorInput
              {...inputProps}
              field="bar"
              inputRef={barInput}
              className="formula-input"
              aria-label="Barra de fórmulas"
              idleText={actions.editTextAt(active)}
              onStart={startTyping("bar")}
              onFocus={(event) => {
                const at = event.currentTarget.selectionStart ?? 0;
                if (editor.latest.current) editor.setField("bar");
                else {
                  const text = actions.editTextAt(active);
                  setPeeked(null);
                  editor.start(text, text, "edit", "bar");
                }
                editor.moveCaret(at);
              }}
            />
          </FormulaBar>
        )}
        {notice?.kind === "error" && (
          <div className="message-bar" role="alert">
            <span>{notice.text}</span>
            <button type="button" className="plain" onClick={() => setNotice(null)}>
              Fechar
            </button>
          </div>
        )}
        <main ref={workspace} className={painter ? "painting" : undefined}>
          {findBar !== "closed" && (
            <FindBar
              replaces={findBar === "replace"}
              onReplaces={(replaces) => setFindBar(replaces ? "replace" : "find")}
              onFind={actions.find}
              onReplace={actions.replace}
              onReplaceAll={actions.replaceAll}
              onClose={() => {
                setFindBar("closed");
                focusGrid();
              }}
            />
          )}
          <Grid
            key={`${opened}:${shownIndex}`}
            sheet={drawn}
            cells={drawnCells}
            metrics={metrics}
            gridlines={view.gridlines}
            selection={shownSelection}
            onSelect={(next) => {
              tabStart.current = null;
              select(next);
            }}
            onPoint={(pointed, begin) => {
              pointedAt.current = { row: pointed.top, col: pointed.left };
              return editor.point(pointed, begin, isPeeking ? printSheetPrefix(shown.name) : "");
            }}
            onLeaveCell={() => {
              const done = editor.commit();
              if (done) focusGrid();
              // Concluir volta para a aba da fórmula, e o clique foi em outra.
              return done && !isPeeking;
            }}
            onEdit={() => editor.latest.current || startEditing()}
            // Estas ações valem para a aba da fórmula, e não para a que está sendo consultada.
            onFill={isPeeking ? ignore : actions.fill}
            onFillDown={isPeeking ? ignore : actions.fillDown}
            onResizeColumns={isPeeking ? ignore : actions.resizeColumns}
            onResizeRows={isPeeking ? ignore : actions.resizeRows}
            onFilter={(col, anchor) => !isPeeking && editor.commit() && setPanel({ kind: "filter", anchor, col })}
            onContextMenu={isPeeking ? ignore : setMenu}
            onZoom={(direction) => changeZoom(zoom + direction * ZOOM.step)}
            charts={{
              selected: isPeeking ? null : selectedChart,
              revealed: chosenChart?.isNew ? selectedChart : null,
              onSelect: (id) => {
                const done = editor.commit();
                if (done) focusGrid();
                if (!done || isPeeking) return false;
                setChosenChart({ sheet: sheetIndex, id, isNew: false });
                return true;
              },
              onPlace: charts.place,
              onOpen: () => changeView({ panel: true }),
            }}
            copied={copied?.sheet === shownIndex ? copied.area : null}
            references={references}
            problemCells={problemCells}
            scrollerRef={scroller}
            editor={({ style, cellWidth }) => {
              if (isPeeking) return null;
              const measure = (text: string) => measureText(text, `${fontSize}px ${fontFamily}`);
              const wraps = activeCell?.style?.wrap === true && !editing?.text.startsWith("=");
              const lines = !editing ? [""] : wraps ? wrapLines(editing.text, cellWidth - 8, measure) : editing.text.split("\n");
              const needed = wraps ? 0 : Math.max(...lines.map(measure)) + 14;
              // O campo cresce para baixo, mas o texto começa onde a célula o mostra.
              const lineHeight = Math.min(Math.round(fontSize * 1.32), Number(style.height) - 4);
              const height = Math.max(Number(style.height), lines.length * lineHeight + 4);
              const free = height - 4 - lines.length * lineHeight;
              const vertical = activeCell ? verticalAlignOf(activeCell) : "bottom";
              return (
                <>
                <EditorInput
                  {...inputProps}
                  field="cell"
                  inputRef={cellInput}
                  className={editing ? "cell-input editing" : "cell-input"}
                  aria-label={`Célula ${formatAddress(active)}`}
                  idleText=""
                  onStart={startTyping("cell")}
                  onFocus={() => editor.setField("cell")}
                  onCopy={(event) => {
                    if (editing) return;
                    event.preventDefault();
                    copyToClipboard(event.clipboardData, false);
                  }}
                  onCut={(event) => {
                    if (editing) return;
                    event.preventDefault();
                    copyToClipboard(event.clipboardData, true);
                  }}
                  onPaste={(event) => {
                    // Em edição, o texto entra no ponto do cursor, como em qualquer campo.
                    if (editing) return;
                    event.preventDefault();
                    const text = event.clipboardData.getData("text/plain");
                    if (copiedChart?.text === text) charts.paste(copiedChart, formatAddress(active));
                    else actions.paste(text);
                  }}
                  wrap={wraps ? "soft" : "off"}
                  style={{
                    ...style,
                    width: Math.max(needed, cellWidth + 1),
                    height,
                    fontSize,
                    fontFamily,
                    lineHeight: `${lineHeight}px`,
                    paddingTop: { top: 0, middle: Math.floor(free / 2), bottom: free }[vertical],
                    whiteSpace: wraps ? "pre-wrap" : "pre",
                  }}
                />
                {hasList && !editing && (
                  <button
                    type="button"
                    tabIndex={-1}
                    className="list-button"
                    aria-label="Escolher da lista"
                    title="Escolher da lista (Alt+↓)"
                    style={{ left: Number(style.left) + Number(style.width) + 1, top: Number(style.top) + Number(style.height) - 20 }}
                    onPointerDown={(event) => event.preventDefault()}
                    onDoubleClick={(event) => event.stopPropagation()}
                    onClick={openList}
                  >
                    <Icon name="chevronDownSmall" />
                  </button>
                )}
                {hint && (
                  <div className="cell-hint" role="note" style={{ left: Number(style.left) + 12, top: Number(style.top) + height + 6 }}>
                    {hint.title && <strong>{hint.title}</strong>}
                    {hint.text}
                  </div>
                )}
                </>
              );
            }}
          />
          {view.panel && (
            <Inspector
              spec={spec}
              sheetIndex={sheetIndex}
              sheet={current}
              target={target}
              charts={charts}
              cell={active}
              problems={problems}
              run={run}
              runAndFollow={(command, _block, mergeKey) => run(command, mergeKey)}
              onSelectCell={(position) => select(selectCell(position))}
              onClose={() => changeView({ panel: false })}
            />
          )}
        </main>
        {view.problems && problems.length > 0 && (
          <ProblemPanel
            problems={problems}
            truncated={preview.truncated}
            sheetNames={sheetNames}
            onSelect={goToProblem}
            onClose={() => changeView({ problems: false })}
          />
        )}
        {imported && imported.losses.length > 0 && (
          <ImportPanel report={imported} sheetNames={sheetNames} onSelect={goToProblem} onClose={() => setImported(null)} />
        )}
        <SheetTabs
          names={sheetNames}
          selected={shownIndex}
          problemSheets={new Set(problems.map(({ location }) => location.sheet))}
          onSelect={selectSheet}
          onAdd={addSheet}
          onRename={(index, newName) => {
            // O gráfico copiado cita a aba pelo nome antigo.
            if (editor.commit() && run({ type: "renameSheet", sheet: index, name: newName })) setCopiedChart(null);
          }}
          onDuplicate={(index) => changeSheets({ type: "duplicateSheet", sheet: index }, index + 1)}
          onMove={(index, to) => changeSheets({ type: "moveSheet", sheet: index, to }, to)}
          onRemove={(index) => changeSheets({ type: "removeSheet", sheet: index }, index - 1)}
          onLeave={focusGrid}
        />
        <StatusBar
          mode={!editing ? (painter ? "Selecione onde aplicar a aparência" : copied ? "Escolha o destino e cole" : "Pronto") : editing.pointed ? "Aponte" : editing.mode === "enter" ? "Digite" : "Edite"}
          notice={notice?.kind === "info" ? notice.text : null}
          cells={selectedCells}
          filtered={view.formulas || !current.filter || Object.keys(actions.filterCriteria).length === 0 ? null : { shown: listed - current.filter.hiddenRows.size, total: listed }}
          problems={problems.length}
          onShowProblems={() => changeView({ problems: !view.problems })}
          zoom={zoom}
          onZoom={changeZoom}
          onLeave={focusGrid}
        />
        {editing && (editing.text.startsWith("=") || editing.error) && (
          <FormulaHelp
            text={editing.text}
            caret={editor.caret}
            error={editing.error}
            suggestions={names}
            highlighted={highlighted % Math.max(names.length, 1)}
            onPick={(picked) => editor.insertFunction(picked, suggestions!.start)}
            anchor={editing.field === "cell" ? getCellInput : getBarInput}
          />
        )}
        {menu && charts.current && (
          <ChartMenu
            anchor={menu}
            charts={charts}
            onEdit={editClipboard}
            onProperties={() => changeView({ panel: true })}
            onClose={() => {
              setMenu(null);
              focusGrid();
            }}
          />
        )}
        {menu && !charts.current && (
          <ContextMenu
            anchor={menu}
            tools={tools}
            whole={isWholeRows(area) ? "row" : isWholeColumns(area) ? "col" : null}
            isTable={actions.table !== null}
            onClose={() => {
              setMenu(null);
              focusGrid();
            }}
          />
        )}
      </div>
      {start !== "closed" && (
        <StartScreen
          hasDocument={start === "open"}
          canExport={problems.length === 0}
          notice={notice}
          onCommand={(command) => {
            // Quem salva ou exporta quer continuar na planilha, e é nela que o resultado aparece.
            if (command !== "open" && command !== "close") setStart("closed");
            void execute(command);
          }}
          onTemplate={(template) => void execute({ template })}
          onRecent={(recent) => void execute({ recent })}
          conversions={conversions}
          onClose={() => setStart("closed")}
        />
      )}
      {isDropping && <div className="drop-target">Solte para abrir</div>}
      {loading && <LoadingDialog {...loading} />}
      {question && <SaveDialog {...question} />}
    </>
  );

  function getCellInput() {
    return cellInput.current;
  }
  function getBarInput() {
    return barInput.current;
  }
}

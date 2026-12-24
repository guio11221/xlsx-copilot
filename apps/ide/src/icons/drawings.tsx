import type { ReactNode } from "react";

/*
 * Os ícones da IDE, desenhados para ela.
 *
 * Cada um é feito para um tamanho só, sem escalar: os traços retos ficam em
 * meias unidades (`2.5`), para um traço de 1 pixel cair em cima de um pixel
 * inteiro e sair nítido.
 *
 * O desenho é em tinta, e só a parte que a ação muda tem cor. As classes, em
 * `styles.css`:
 *   (nenhuma)  traço de tinta
 *   bold       traço mais grosso
 *   mark       traço verde
 *   soft       traço verde com fundo claro
 *   tint       só o fundo claro
 *   solid      preenchido de verde
 *   ink        preenchido de tinta
 *   remove     traço vermelho
 *   faint      pontilhado, para o que não existe
 */

const AXES = <path d="M2.5 2.5v15h15" />;
const FRAME = "M2.5 3.5h15v13h-15z";
const LETTER_S = "M13.4 5c-.8-1.1-2-1.6-3.4-1.6-2 0-3.3 1-3.3 2.5 0 3.5 7 1.8 7 5.3 0 1.7-1.5 2.7-3.6 2.7-1.7 0-3-.6-3.8-1.9";

const at12 = {
  chevronDownSmall: <path d="M3 4.5l3 3 3-3" />,
  filterSmall: <path className="ink" d="M1.5 2.5h9l-3.5 4v4l-2-1v-3z" />,
};

const at16 = {
  add: <path d="M7.5 2.5v10M2.5 7.5h10" />,
  subtract: <path d="M2.5 7.5h10" />,
  close: <path d="M3.5 3.5l8 8M11.5 3.5l-8 8" />,
  moveUp: <path className="bold" d="M7.5 12.5v-9M3.5 7.5l4-4 4 4" />,
  moveDown: <path className="bold" d="M7.5 2.5v9M3.5 7.5l4 4 4-4" />,
  check: <path className="bold" d="M2.5 8.5l3.5 3.5 7-8.5" />,
  chevronDown: <path d="M4 6l4 4 4-4" />,
  chevronRight: <path d="M6 4l4 4-4 4" />,
  arrowUp: <path d="M7.5 13.5v-11M3.5 6.5l4-4 4 4" />,
  arrowDown: <path d="M7.5 2.5v11M3.5 9.5l4 4 4-4" />,
  matchCase: (
    <>
      <path d="M1.5 12.5l3.5-9 3.5 9M2.7 9.5h4.6" />
      <path className="mark" d="M14.5 7.5v5M14.5 10a2.2 2.5 0 1 1-4.4 0 2.2 2.5 0 0 1 4.4 0z" />
    </>
  ),
  formula: (
    <>
      <path d="M8.5 2.9c-1.7-.7-2.7.1-3 1.9l-1.2 6.6c-.3 1.6-1.1 2.3-2.4 1.8M3 6.5h4.5" />
      <path className="mark" d="M9 8l4.5 5M13.5 8l-4.5 5" />
    </>
  ),
  warning: (
    <>
      <path d="M8 2.5l6 11h-12z" />
      <path d="M8 6.5v3.5M8 11v1" />
    </>
  ),
  searchSmall: (
    <>
      <circle cx="6.5" cy="6.5" r="4" />
      <path d="M9.5 9.5l4 4" />
    </>
  ),
  pin: <path d="M4.5 2.5h6M5.5 2.5v4l-2 3h8l-2-3v-4M7.5 9.5v4" />,
  pinned: (
    <>
      <path className="ink" d="M5 2h5v4.3l2 3.7h-9l2-3.7z" />
      <path d="M4.5 2.5h6M7.5 9.5v4" />
    </>
  ),
};

const at20 = {
  // Arquivo e edição
  back: <path d="M17 9.5h-13.5M8.5 4.5l-5 5 5 5" />,
  home: (
    <>
      <path className="soft" d="M8.5 16.5v-5h3v5" />
      <path d="M2 10l8-7.5 8 7.5M4.5 8v8.5h11v-8.5" />
    </>
  ),
  open: (
    <>
      <path d="M2.5 15.5v-12h5l2 2h6v3" />
      <path className="soft" d="M2.5 16.5l3-8h13l-3 8z" />
    </>
  ),
  save: (
    <>
      <path className="soft" d="M6.5 16.5v-6h7v6" />
      <path d="M3.5 3.5h11l2 2v11h-13zM6.5 3.5v3h6v-3" />
    </>
  ),
  saveAs: (
    <>
      <path d="M8.5 16.5h-5v-13h11l2 2v2M6.5 3.5v3h6v-3" />
      <path className="soft" d="M10.5 17.5l.8-3 5.2-5.2 2.2 2.2-5.2 5.2z" />
    </>
  ),
  convert: (
    <>
      <path d="M9.5 16.5h-7v-14h7v3" />
      <path className="soft" d="M10.5 8.5h7v9h-7zM10.5 11.5h7M10.5 14.5h7M13.5 11.5v6" />
      <path className="mark" d="M4.5 6.5h9M11 4l2.5 2.5" />
    </>
  ),
  exportFile: (
    <>
      <path d="M2.5 11.5v5h14v-5" />
      <path className="mark" d="M9.5 13v-10.5M5.5 6.5l4-4 4 4" />
    </>
  ),
  projectFile: (
    <>
      <path d="M4.5 2.5h7l4 4v11h-11zM11.5 2.5v4h4" />
      <path className="soft" d="M7.5 9.5h5v5h-5zM7.5 12h5" />
    </>
  ),
  undo: <path d="M3 7.5h9a4.5 4.5 0 0 1 0 9h-4.5M7 3.5l-4 4 4 4" />,
  redo: <path d="M17 7.5h-9a4.5 4.5 0 0 0 0 9h4.5M13 3.5l4 4-4 4" />,
  cut: (
    <>
      <path d="M6.6 12.8l6.9-10.8M13.4 12.8l-6.9-10.8" />
      <circle className="mark" cx="5.5" cy="15" r="2.5" />
      <circle className="mark" cx="14.5" cy="15" r="2.5" />
    </>
  ),
  copy: (
    <>
      <path d="M6.5 14.5h-3v-12h9v3M6.5 5.5h10v12h-10z" />
      <path className="mark" d="M9 9.5h5M9 12.5h5" />
    </>
  ),
  paste: (
    <>
      <path d="M6.5 3.5h-3v14h13v-14h-3M6.5 2.5h7v3h-7z" />
      <path className="mark" d="M6.5 9.5h7M6.5 12.5h7" />
    </>
  ),
  duplicate: (
    <>
      <path d="M7.5 12.5h-5v-10h10v5M7.5 7.5h10v10h-10z" />
      <path className="mark" d="M12.5 9.5v6M9.5 12.5h6" />
    </>
  ),
  trash: (
    <>
      <path d="M3 5.5h14M7.5 5.5v-3h5v3M5.5 5.5l1 12h7l1-12" />
      <path className="remove" d="M8.5 8.5v6M11.5 8.5v6" />
    </>
  ),
  painter: (
    <>
      <path className="soft" d="M4.5 2.5h11v5h-11z" />
      <path d="M4.5 7.5v3h11v-3M8.5 10.5v7h3v-7" />
    </>
  ),
  eraser: (
    <>
      <path className="tint" d="M7.5 7.5l5 5-4 4-5-5z" />
      <path d="M11.5 3.5l5 5-8 8-5-5zM7.5 7.5l5 5" />
      <path className="mark" d="M11.5 16.5h6" />
    </>
  ),
  search: (
    <>
      <circle cx="8.5" cy="8.5" r="5.5" />
      <path className="mark bold" d="M12.8 12.8l4.7 4.7" />
    </>
  ),
  replace: (
    <>
      <path d="M3 6.5h13M12.5 3l3.5 3.5-3.5 3.5" />
      <path className="mark" d="M17 13.5h-13M7.5 10l-3.5 3.5 3.5 3.5" />
    </>
  ),
  panel: (
    <>
      <path d={FRAME} />
      <path className="soft" d="M11.5 3.5h6v13h-6zM13.5 7.5h2M13.5 10.5h2" />
    </>
  ),
  actualSize: (
    <>
      <path d="M3 6.5l2.5-2v11M13 6.5l2.5-2v11" />
      <path className="solid" d="M9 7h2v2h-2zM9 12h2v2h-2z" />
    </>
  ),

  // Letra
  bold: <path className="ink" d="M4.5 16v-12h3l5 7.4v-7.4h3v12h-3l-5-7.4v7.4z" />,
  italic: <path className="bold" d="M8.5 4.5h6M5.5 15.5h6M11.8 4.5l-3.6 11" />,
  underline: (
    <>
      <path className="bold" d={LETTER_S} />
      <path className="mark" d="M5 17.5h10" />
    </>
  ),
  strikethrough: (
    <>
      <path d="M8.5 7.5v7M11.5 3.5v11" />
      <circle cx="6" cy="11.5" r="2.5" />
      <circle cx="14" cy="11.5" r="2.5" />
      <path className="mark" d="M2 9.5h16" />
    </>
  ),
  fontGrow: (
    <>
      <path className="bold" d="M2.5 15.5l4.5-11 4.5 11M4.2 11.5h5.6" />
      <path className="solid" d="M12.5 8.5l3-4 3 4z" />
    </>
  ),
  fontShrink: (
    <>
      <path className="bold" d="M3.5 15.5l3.5-8.5 3.5 8.5M4.8 12.5h4.4" />
      <path className="solid" d="M12.5 4.5h6l-3 4z" />
    </>
  ),
  // Os dois de cor deixam os 5 pixels de baixo para a faixa com a cor atual.
  fontColor: <path className="bold" d="M5.5 13.5l4.5-11 4.5 11M7.2 9.5h5.6" />,
  fillColor: (
    <>
      <path className="tint" d="M4 8.5h11l-5.5 5.5z" />
      <path d="M9 2.5l6 6-5.5 5.5-6-6zM9 2.5l-2-2M4 8.5h11" />
      <path className="solid" d="M17 9.5c1 1.4 1.5 2.1 1.5 2.9a1.5 1.5 0 0 1-3 0c0-.8.5-1.5 1.5-2.9z" />
    </>
  ),

  // Bordas
  borderAll: <path className="mark" d="M2.5 2.5h14v14h-14zM2.5 9.5h14M9.5 2.5v14" />,
  borderOuter: (
    <>
      <path className="faint" d="M4 9.5h12M9.5 4v12" />
      <path className="mark" d="M2.5 2.5h14v14h-14z" />
    </>
  ),
  borderBottom: (
    <>
      <path className="faint" d="M2 2.5h15M2 9.5h15M2.5 4v12M9.5 4v12M16.5 4v12" />
      <path className="mark bold" d="M2 16.5h15" />
    </>
  ),
  borderInner: (
    <>
      <path className="faint" d="M2 2.5h15M2 16.5h15M2.5 4v12M16.5 4v12" />
      <path className="mark" d="M2 9.5h15M9.5 2v15" />
    </>
  ),
  borderTop: (
    <>
      <path className="faint" d="M2 16.5h15M2 9.5h15M2.5 4v12M9.5 4v12M16.5 4v12" />
      <path className="mark bold" d="M2 2.5h15" />
    </>
  ),
  borderLeft: (
    <>
      <path className="faint" d="M4 2.5h13M4 9.5h13M4 16.5h13M9.5 4v12M16.5 4v12" />
      <path className="mark bold" d="M2.5 2v15" />
    </>
  ),
  borderRight: (
    <>
      <path className="faint" d="M2 2.5h13M2 9.5h13M2 16.5h13M2.5 4v12M9.5 4v12" />
      <path className="mark bold" d="M16.5 2v15" />
    </>
  ),
  borderNone: <path className="faint" d="M2 2.5h15M2 9.5h15M2 16.5h15M2.5 4v12M9.5 4v12M16.5 4v12" />,

  // Alinhamento
  alignTop: (
    <>
      <path d="M2.5 2.5h15M2.5 17.5h15" />
      <path className="mark" d="M5.5 5.5h9M5.5 8.5h9" />
    </>
  ),
  alignMiddle: (
    <>
      <path d="M2.5 2.5h15M2.5 17.5h15" />
      <path className="mark" d="M5.5 8.5h9M5.5 11.5h9" />
    </>
  ),
  alignBottom: (
    <>
      <path d="M2.5 2.5h15M2.5 17.5h15" />
      <path className="mark" d="M5.5 11.5h9M5.5 14.5h9" />
    </>
  ),
  alignLeft: (
    <>
      <path d="M2.5 4.5h15M2.5 12.5h15" />
      <path className="mark" d="M2.5 8.5h9M2.5 16.5h9" />
    </>
  ),
  alignCenter: (
    <>
      <path d="M2.5 4.5h15M2.5 12.5h15" />
      <path className="mark" d="M5.5 8.5h9M5.5 16.5h9" />
    </>
  ),
  alignRight: (
    <>
      <path d="M2.5 4.5h15M2.5 12.5h15" />
      <path className="mark" d="M8.5 8.5h9M8.5 16.5h9" />
    </>
  ),
  wrapText: (
    <>
      <path d="M2.5 4.5h15M2.5 14.5h4" />
      <path className="mark" d="M2.5 9.5h12.5a2.5 2.5 0 0 1 0 5h-5.5M12 12l-2.5 2.5 2.5 2.5" />
    </>
  ),
  merge: (
    <>
      <path d="M2.5 3.5h15v12h-15z" />
      <path className="mark" d="M3 9.5h5.5M6 7l2.5 2.5-2.5 2.5M17 9.5h-5.5M14 7l-2.5 2.5 2.5 2.5" />
    </>
  ),
  unmerge: (
    <>
      <path d="M2.5 3.5h15v12h-15zM10 3.5v12" />
      <path className="mark" d="M9 9.5h-4.5M7 7l-2.5 2.5 2.5 2.5M11 9.5h4.5M13 7l2.5 2.5-2.5 2.5" />
    </>
  ),

  // Número
  currency: (
    <>
      <path d="M2.5 14.5v-9h3a2.5 2.5 0 0 1 0 5h-3M5.5 10.5l3 4" />
      <path className="mark" d="M16.6 7.3c-.4-1.1-1.4-1.7-2.6-1.7-1.5 0-2.5.8-2.5 2 0 2.8 5.3 1.6 5.3 4.6 0 1.3-1.2 2.2-2.8 2.2-1.4 0-2.5-.6-2.9-1.8M14 3.5v13" />
    </>
  ),
  percent: (
    <>
      <circle cx="5.5" cy="6.5" r="2.5" />
      <circle cx="14.5" cy="13.5" r="2.5" />
      <path className="mark" d="M14.5 4l-9 12" />
    </>
  ),
  moreDecimals: (
    <>
      <path d="M3.5 14.5v1.5l-1 1.5" />
      <rect x="6.5" y="9.5" width="4" height="7" rx="2" />
      <rect className="mark" x="13.5" y="9.5" width="4" height="7" rx="2" />
      <path className="mark" d="M6.5 4.5h11M14.5 1.5l3 3-3 3" />
    </>
  ),
  fewerDecimals: (
    <>
      <path d="M3.5 14.5v1.5l-1 1.5" />
      <rect x="6.5" y="9.5" width="4" height="7" rx="2" />
      <rect className="faint" x="13.5" y="9.5" width="4" height="7" rx="2" />
      <path className="remove" d="M17.5 4.5h-11M9.5 1.5l-3 3 3 3" />
    </>
  ),
  sum: <path className="bold" d="M15 6.5v-3h-10.5l6 6.5-6 6.5h10.5v-3" />,

  // Colagem e preenchimento
  pasteValues: (
    <>
      <path d="M6.5 3.5h-3v14h13v-14h-3M6.5 2.5h7v3h-7z" />
      <path className="mark" d="M6 9.5l1.5-1v6M10.5 9.5c.3-.7.8-1 1.5-1 1 0 1.6.6 1.6 1.5 0 1.5-3.1 2.7-3.1 4.5h3.5" />
    </>
  ),
  pasteFormulas: (
    <>
      <path d="M6.5 3.5h-3v14h13v-14h-3M6.5 2.5h7v3h-7z" />
      <path className="mark" d="M9.5 8.5c-1.3-.3-1.8.3-2 1.5l-.8 5M6 11.5h3M10.5 11.5l3.5 4M14 11.5l-3.5 4" />
    </>
  ),
  pasteLooks: (
    <>
      <path d="M6.5 3.5h-3v14h13v-14h-3M6.5 2.5h7v3h-7z" />
      <path className="soft" d="M6.5 8.5h7v3h-7z" />
      <path className="mark" d="M10 11.5v4" />
    </>
  ),
  transpose: (
    <>
      <path className="soft" d="M2.5 7.5h4v10h-4z" />
      <path d="M7.5 2.5h10v4h-10z" />
      <path className="mark" d="M10 15.5c3 0 4.5-1.5 4.5-5M12 13l2.5-3 2.5 3" />
    </>
  ),
  fillDown: (
    <>
      <path className="solid" d="M5 2h10v4h-10z" />
      <path className="faint" d="M5.5 7v10.5M14.5 7v10.5M6 17.5h9" />
      <path className="mark" d="M10 7.5v7M7.5 12l2.5 2.5 2.5-2.5" />
    </>
  ),

  // Tamanho e visibilidade
  rowHeight: (
    <>
      <path d="M2.5 4.5h8v11h-8zM2.5 10h8" />
      <path className="mark" d="M15.5 3v14M13 5.5l2.5-2.5 2.5 2.5M13 14.5l2.5 2.5 2.5-2.5" />
    </>
  ),
  columnWidth: (
    <>
      <path d="M4.5 2.5h11v8h-11zM10 2.5v8" />
      <path className="mark" d="M3 15.5h14M5.5 13l-2.5 2.5 2.5 2.5M14.5 13l2.5 2.5-2.5 2.5" />
    </>
  ),
  hide: (
    <>
      <path d="M2 10c2-3.3 4.7-5 8-5s6 1.7 8 5c-2 3.3-4.7 5-8 5s-6-1.7-8-5z" />
      <path className="remove bold" d="M4 16.5l12-13" />
    </>
  ),
  show: (
    <>
      <path d="M2 10c2-3.3 4.7-5 8-5s6 1.7 8 5c-2 3.3-4.7 5-8 5s-6-1.7-8-5z" />
      <circle className="soft" cx="10" cy="10" r="2.5" />
    </>
  ),
  conditional: (
    <>
      <path className="solid" d="M2 3h8v4h-8z" />
      <path className="soft" d="M2.5 7.5h15v4h-15z" />
      <path className="remove" d="M10 13.5h5M10 5.5h7" />
      <path d="M2.5 3.5h15v13h-15zM2.5 11.5h15M2.5 7.5h15" />
    </>
  ),
  colorScale: (
    <>
      <path className="solid" d="M2 3h16v4.5h-16z" />
      <path className="soft" d="M2.5 7.5h15v4.5h-15z" />
      <path d="M2.5 12h15v4.5h-15z" />
    </>
  ),
  dataBar: (
    <>
      <path className="solid" d="M3 4h13v3h-13zM3 13h9v3h-9z" />
      <path className="soft" d="M3.5 8.5h5v3h-5z" />
      <path d="M2.5 2.5v15" />
    </>
  ),
  cellStyles: (
    <>
      <path className="solid" d="M2 3h7v6h-7z" />
      <path className="soft" d="M11.5 3.5h6v5h-6z" />
      <path d="M2.5 11.5h6v5h-6zM11.5 11.5h6v5h-6z" />
    </>
  ),

  // Filtro
  filter: <path className="soft" d="M2.5 3.5h15l-6 7v6l-3-1.5v-4.5z" />,
  clearFilter: (
    <>
      <path d="M11.5 11v5.5l-3-1.5v-4.5l-6-7h15l-3 3.5" />
      <path className="remove" d="M13.5 11.5l5 5M18.5 11.5l-5 5" />
    </>
  ),
  filterValue: (
    <>
      <path d="M10.5 11.5v5l-3-1.5v-4.5l-5-7h14l-3 4" />
      <path className="mark bold" d="M12.5 14.5l2 2 4-5" />
    </>
  ),
  sortCustom: (
    <>
      <path d="M2.5 4.5h8M2.5 9.5h6M2.5 14.5h4" />
      <path className="mark" d="M13.5 3v14M11 5.5l2.5-2.5 2.5 2.5M11 14.5l2.5 2.5 2.5-2.5" />
    </>
  ),

  // Textos, datas e símbolos
  validation: (
    <>
      <path d="M2.5 3.5h9v4h-9zM2.5 11.5h9v4h-9z" />
      <path className="mark bold" d="M13.5 6l1.5 1.5 3-4" />
      <path className="remove" d="M14 11.5l4 4M18 11.5l-4 4" />
    </>
  ),
  nextInvalid: (
    <>
      <path className="remove" d="M3 5.5l5 5M8 5.5l-5 5" />
      <path className="mark" d="M4 14.5h12M12.5 11l3.5 3.5-3.5 3.5" />
    </>
  ),
  goal: (
    <>
      <circle className="soft" cx="9" cy="11" r="6.5" />
      <circle cx="9" cy="11" r="3" />
      <path className="mark" d="M9 11l7.5-7.5M13.5 3.5h3v3" />
    </>
  ),
  splitText: (
    <>
      <path d="M2.5 3.5h15v13h-15z" />
      <path className="mark" d="M10 2v16M6.5 8l-2 2 2 2M4.5 10h3.5M13.5 8l2 2-2 2M15.5 10h-3.5" />
    </>
  ),
  upperCase: <path className="bold" d="M1.5 15l3.5-10 3.5 10M2.7 11.5h4.6M11 15l3.5-10 3.5 10M12.2 11.5h4.6" />,
  lowerCase: <path className="bold" d="M8.5 8v7M8.5 11.5a3 3.5 0 1 1-6 0 3 3.5 0 0 1 6 0zM17.5 8v7M17.5 11.5a3 3.5 0 1 1-6 0 3 3.5 0 0 1 6 0z" />,
  titleCase: (
    <>
      <path className="bold" d="M1.5 15l4-10 4 10M2.9 11.5h5.2" />
      <path className="mark bold" d="M17.5 8v7M17.5 11.5a3 3.5 0 1 1-6 0 3 3.5 0 0 1 6 0z" />
    </>
  ),
  trimText: (
    <>
      <path d="M6.5 6.5h7M6.5 10h7M6.5 13.5h4" />
      <path className="mark" d="M2.5 3v14M17.5 3v14" />
    </>
  ),
  toNumber: (
    <>
      <path d="M1.5 12.5l2.5-7 2.5 7M2.3 10.5h3.4" />
      <path className="mark" d="M8 9.5h3.5M10 7.5l2 2-2 2" />
      <path className="bold" d="M14 7l2-1.5v7M14 12.5h4" />
    </>
  ),
  date: (
    <>
      <path d="M2.5 4.5h15v13h-15zM6.5 2v4M13.5 2v4" />
      <path className="solid" d="M2 7h16v2.5h-16z" />
      <path className="mark bold" d="M9 12.5l1.5-1v4.5" />
    </>
  ),
  time: (
    <>
      <circle cx="10" cy="10" r="7.5" />
      <path className="mark bold" d="M10 5.5v4.5l3 2" />
    </>
  ),
  symbol: <path className="mark bold" d="M3.5 16h4v-2c-1.7-1-2.5-2.6-2.5-4.5 0-3.2 2-5.5 5-5.5s5 2.3 5 5.5c0 1.9-.8 3.5-2.5 4.5v2h4" />,

  // Conferência e exibição
  showFormulas: (
    <>
      <path d={FRAME} />
      <path className="mark" d="M9.5 6.5c-1.3-.3-1.9.3-2.1 1.6l-.8 5.5M6 9.5h3M10.5 9.5l3.5 4M14 9.5l-3.5 4" />
    </>
  ),
  traceSources: (
    <>
      <path className="soft" d="M2.5 2.5h5v4h-5zM2.5 13.5h5v4h-5z" />
      <path d="M12.5 8.5h5v4h-5z" />
      <path className="mark" d="M7.5 4.5l4 4.5M7.5 15.5l4-4M11.5 6v3h-3M8.5 11.5h3v3" />
    </>
  ),
  nextError: (
    <>
      <path className="remove" d="M9 3l6.5 12h-13z" />
      <path d="M9 7.5v3.5M9 12.5v1" />
      <path className="mark" d="M13.5 5.5h4M16 3.5l2 2-2 2" />
    </>
  ),
  formulaBar: (
    <>
      <path d="M2.5 9.5h15v8h-15zM2.5 13.5h15M7.5 9.5v8M12.5 9.5v8" />
      <path className="soft" d="M2.5 2.5h15v4h-15z" />
    </>
  ),
  zoomIn: (
    <>
      <circle cx="8.5" cy="8.5" r="5.5" />
      <path d="M12.8 12.8l4.7 4.7" />
      <path className="mark" d="M8.5 6v5M6 8.5h5" />
    </>
  ),
  zoomOut: (
    <>
      <circle cx="8.5" cy="8.5" r="5.5" />
      <path d="M12.8 12.8l4.7 4.7" />
      <path className="mark" d="M6 8.5h5" />
    </>
  ),
  zoomSelection: (
    <>
      <path className="faint" d="M2 2.5h15.5M2 17.5h15.5M2.5 3v14M17.5 3v14" />
      <path className="soft" d="M6.5 6.5h7v7h-7z" />
    </>
  ),
  fullScreen: (
    <>
      <path className="faint" d="M5.5 6.5h9v7h-9z" />
      <path className="mark bold" d="M2.5 7v-3.5h4M13.5 3.5h4v3.5M17.5 13v3.5h-4M6.5 16.5h-4v-3.5" />
    </>
  ),
  collapseRibbon: (
    <>
      <path d={`${FRAME}M2.5 7.5h15`} />
      <path className="mark" d="M7 13l3-3 3 3" />
    </>
  ),
  thousands: (
    <>
      <path className="bold" d="M4.5 13.5v-8M2.5 7l2-1.5M8 7.5c0-1.2.8-2 2-2s2 .8 2 2v4c0 1.2-.8 2-2 2s-2-.8-2-2zM14 7.5c0-1.2.8-2 2-2s2 .8 2 2v4c0 1.2-.8 2-2 2s-2-.8-2-2z" />
      <path className="mark bold" d="M6.5 13v2.5" />
    </>
  ),

  // Linhas, colunas e tabela
  insertRow: (
    <>
      <path d="M2.5 2.5h15v3h-15zM2.5 14.5h15v3h-15z" />
      <path className="solid" d="M2 8h16v4h-16z" />
    </>
  ),
  deleteRow: (
    <>
      <path d="M2.5 2.5h15v3h-15zM2.5 14.5h15v3h-15z" />
      <path className="remove" d="M7.5 7.5l5 5M12.5 7.5l-5 5" />
    </>
  ),
  insertColumn: (
    <>
      <path d="M2.5 2.5h3v15h-3zM14.5 2.5h3v15h-3z" />
      <path className="solid" d="M8 2h4v16h-4z" />
    </>
  ),
  deleteColumn: (
    <>
      <path d="M2.5 2.5h3v15h-3zM14.5 2.5h3v15h-3z" />
      <path className="remove" d="M7.5 7.5l5 5M12.5 7.5l-5 5" />
    </>
  ),
  table: (
    <>
      <path d={`${FRAME}M2.5 10.5h15M2.5 13.5h15M7.5 7v9.5`} />
      <path className="solid" d="M2 3h16v4h-16z" />
    </>
  ),
  addTable: (
    <>
      <path d="M11.5 16.5h-9v-13M17.5 7v4M2.5 11.5h9M7.5 7v9.5" />
      <path className="solid" d="M2 3h16v4h-16z" />
      <path className="mark" d="M15.5 12.5v6M12.5 15.5h6" />
    </>
  ),
  removeTable: (
    <>
      <path d="M11.5 16.5h-9v-13h15v7M2.5 7.5h15M2.5 11.5h9M7.5 3.5v13" />
      <path className="remove" d="M13 13l5 5M18 13l-5 5" />
    </>
  ),
  addSheet: (
    <>
      <path d="M11.5 13.5h-9v-11h15v8M2.5 6.5h15M2.5 10.5h9M7.5 2.5v11" />
      <path className="solid" d="M2 14h7v3h-7z" />
      <path className="mark" d="M15.5 12.5v6M12.5 15.5h6" />
    </>
  ),
  removeDuplicates: (
    <>
      <path d="M2.5 13.5h10v3h-10z" />
      <path className="soft" d="M2.5 3.5h10v3h-10zM2.5 8.5h10v3h-10z" />
      <path className="remove" d="M14.5 8l4 4M18.5 8l-4 4" />
    </>
  ),
  switchLines: (
    <>
      <path d="M7.5 2.5h10v4h-10zM2.5 7.5h4v10h-4z" />
      <path className="mark" d="M8.5 14.5h6v-6M11 12l-2.5 2.5 2.5 2.5M12 11l2.5-2.5 2.5 2.5" />
    </>
  ),
  sortAscending: (
    <>
      <path d="M2.5 8.5l2.5-6 2.5 6M3.5 6.5h3M2.5 11.5h5l-5 6h5.5" />
      <path className="mark" d="M13.5 2.5v14M10 13l3.5 3.5 3.5-3.5" />
    </>
  ),
  sortDescending: (
    <>
      <path d="M2.5 2.5h5l-5 6h5.5M2.5 17.5l2.5-6 2.5 6M3.5 15.5h3" />
      <path className="mark" d="M13.5 2.5v14M10 13l3.5 3.5 3.5-3.5" />
    </>
  ),
  gridlines: <path d="M2.5 2.5h15v15h-15zM7.5 2.5v15M12.5 2.5v15M2.5 7.5h15M2.5 12.5h15" />,
  freezeBoth: (
    <>
      <path className="tint" d="M3 4h14v4h-10v8h-4z" />
      <path d={`${FRAME}M7.5 12.5h10M12.5 8.5v8`} />
      <path className="mark" d="M2.5 8.5h15M7.5 3.5v13" />
    </>
  ),
  freezeRow: (
    <>
      <path className="tint" d="M3 4h14v4h-14z" />
      <path d={`${FRAME}M2.5 12.5h15`} />
      <path className="mark" d="M2.5 8.5h15" />
    </>
  ),
  freezeColumn: (
    <>
      <path className="tint" d="M3 4h4v12h-4z" />
      <path d={`${FRAME}M12.5 3.5v13`} />
      <path className="mark" d="M7.5 3.5v13" />
    </>
  ),

  // Gráficos
  columnChart: (
    <>
      {AXES}
      <path className="solid" d="M5 10h3v6h-3zM9 4h3v12h-3zM13 7h3v9h-3z" />
    </>
  ),
  barChart: (
    <>
      {AXES}
      <path className="solid" d="M4 4h6v3h-6zM4 8h12v3h-12zM4 12h9v3h-9z" />
    </>
  ),
  lineChart: (
    <>
      {AXES}
      <path className="mark bold" d="M5 13l3.5-4.5 3 2.5 5-7" />
    </>
  ),
  areaChart: (
    <>
      <path className="soft" d="M4.5 15.5v-4.5l4-4 3 3 5-6v11.5z" />
      {AXES}
    </>
  ),
  pieChart: (
    <>
      <path d="M8.5 4.5a6.5 6.5 0 1 0 7 7h-7z" />
      <path className="solid" d="M11 9v-7a7 7 0 0 1 7 7z" />
    </>
  ),
  doughnutChart: (
    <>
      <circle cx="10" cy="10" r="7.5" />
      <circle cx="10" cy="10" r="3.5" />
      <path className="solid" d="M10 2a8 8 0 0 1 8 8h-5a3 3 0 0 0-3-3z" />
    </>
  ),
  scatterChart: (
    <>
      {AXES}
      <path className="solid" d="M5 11h3v3h-3zM8 6h3v3h-3zM11 10h3v3h-3zM14 4h3v3h-3z" />
    </>
  ),
  stack: (
    <>
      <path d="M5.5 2.5h9v5h-9z" />
      <path className="solid" d="M5 7h10v5h-10z" />
      <path className="soft" d="M5.5 12.5h9v5h-9z" />
    </>
  ),
  legend: (
    <>
      <path className="solid" d="M2 3h3v3h-3zM2 8h3v3h-3zM2 13h3v3h-3z" />
      <path d="M7.5 4.5h10M7.5 9.5h10M7.5 14.5h10" />
    </>
  ),
  valueLabels: (
    <>
      <path d="M3.5 2.5h13v6h-4.5l-2 2-2-2h-4.5zM6.5 5.5h7" />
      <path className="solid" d="M7 12h6v6h-6z" />
    </>
  ),
};

const at32 = {
  pasteLarge: (
    <>
      <path d="M10.5 5.5h-5v22h6M20.5 5.5h5v5M10.5 3.5h10v5h-10z" />
      <path className="soft" d="M13.5 12.5h14v16h-14zM16.5 17.5h8M16.5 20.5h8M16.5 23.5h5" />
    </>
  ),
  tableLarge: (
    <>
      <path d="M3.5 5.5h25v21h-25zM3.5 15.5h25M3.5 21.5h25M11.5 10v16.5M20.5 10v16.5" />
      <path className="solid" d="M3 5h26v6h-26z" />
    </>
  ),
  columnChartLarge: (
    <>
      <path d="M4.5 3.5v24h24" />
      <path className="solid" d="M8 17h5v9h-5zM15 7h5v19h-5zM22 12h5v14h-5z" />
    </>
  ),
  filterLarge: <path className="soft" d="M4.5 5.5h23l-9 11v10l-5-2.5v-7.5z" />,
  functionLarge: (
    <>
      <path className="bold" d="M17 5.5c-3.5-1.2-5.3.4-6 4l-2.5 13.5c-.6 3-2 4.2-4.5 3.5M6 13.5h10" />
      <path className="mark bold" d="M17.5 15.5l9.5 11M27 15.5l-9.5 11" />
    </>
  ),
  addSheetLarge: (
    <>
      <path d="M18.5 23.5h-15v-19h25v14M3.5 10.5h25M3.5 16.5h15M11.5 4.5v19" />
      <path className="solid" d="M3 24h13v4h-13z" />
      <path className="mark bold" d="M24.5 20.5v9M20 25h9" />
    </>
  ),
  freezeLarge: (
    <>
      <path className="tint" d="M4 5h24v6h-24zM4 11h7v16h-7z" />
      <path d="M3.5 4.5h25v23h-25zM3.5 19.5h25M20.5 4.5v23" />
      <path className="mark bold" d="M3.5 11h25M11 4.5v23" />
    </>
  ),
  stylesLarge: (
    <>
      <path className="solid" d="M3 5h12v10h-12z" />
      <path className="soft" d="M17.5 5.5h11v9h-11z" />
      <path d="M3.5 17.5h11v9h-11zM17.5 17.5h11v9h-11zM6 22.5h6M20 22.5h6" />
    </>
  ),
  conditionalLarge: (
    <>
      <path className="solid" d="M3 5h15v7h-15z" />
      <path className="soft" d="M3.5 12.5h25v7h-25z" />
      <path className="remove" d="M20 8.5h6M15 23.5h11" />
      <path d="M3.5 5.5h25v21h-25zM3.5 12.5h25M3.5 19.5h25M12.5 5.5v21" />
    </>
  ),
  splitLarge: (
    <>
      <path d="M3.5 5.5h25v21h-25zM3.5 11.5h25" />
      <path className="mark bold" d="M16 3v26" />
      <path className="mark" d="M12.5 19.5h-6M9 16.5l-3 3 3 3M19.5 19.5h6M23 16.5l3 3-3 3" />
    </>
  ),
  sumLarge: (
    <>
      <path className="faint" d="M3 3.5h26M3 28.5h26M3.5 5v23M28.5 5v23" />
      <path className="mark bold" d="M22.5 12v-3.5h-13l7 7.5-7 7.5h13v-3.5" />
    </>
  ),
};

export type IconName = keyof typeof at12 | keyof typeof at16 | keyof typeof at20 | keyof typeof at32;

const sized = (size: number, drawings: Record<string, ReactNode>) => Object.entries(drawings).map(([name, drawing]) => [name, { size, drawing }]);

export const DRAWINGS = Object.fromEntries([...sized(12, at12), ...sized(16, at16), ...sized(20, at20), ...sized(32, at32)]) as Record<IconName, { size: number; drawing: ReactNode }>;

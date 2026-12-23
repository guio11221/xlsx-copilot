import { columnLetter, filterKey } from "@xlsx-copilot/core";
import { useMemo, useRef, useState } from "react";
import { Icon } from "../icons/Icon.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { Popover, type Anchor } from "./Menu.tsx";

/** Mais que isto não ajuda a escolher, e deixaria a lista lenta. A pesquisa acha o resto. */
const MAX_SHOWN = 500;

interface FilterPanelProps {
  anchor: Anchor;
  col: number;
  actions: SheetActions;
  onClose: () => void;
}

/** O que uma coluna do filtro mostra: ordem, pesquisa e a lista dos valores. */
export function FilterPanel({ anchor, col, actions, onClose }: FilterPanelProps) {
  // A lista é a do momento em que o painel abriu: ela não muda enquanto se escolhe.
  const [options] = useState(() => actions.filterList(col));
  const [checked, setChecked] = useState<ReadonlySet<string>>(() => new Set(options.filter(({ isAccepted }) => isAccepted).map(({ text }) => text)));
  const [search, setSearch] = useState("");
  const allBox = useRef<HTMLInputElement>(null);
  const isFiltered = actions.filterCriteria[columnLetter(col)] !== undefined;

  const listed = useMemo(() => {
    const key = filterKey(search);
    return key === "" ? options : options.filter(({ text }) => filterKey(text).includes(key));
  }, [options, search]);
  const chosen = listed.filter(({ text }) => checked.has(text)).length;

  const apply = () => {
    // Com uma pesquisa, valem só os resultados dela: o resto da lista não está à vista.
    const final = search.trim() === "" ? checked : new Set(listed.filter(({ text }) => checked.has(text)).map(({ text }) => text));
    onClose();
    actions.applyFilter(col, options, final);
  };
  const sort = (descending: boolean) => {
    onClose();
    const { area } = actions.filter!;
    actions.sortRows({ ...area, top: area.top + 1, bottom: actions.lastFilteredRow() }, [{ column: col - area.left, descending }]);
  };

  return (
    <Popover anchor={anchor} onClose={onClose} className="menu filter-panel">
      <button type="button" onClick={() => sort(false)}>
        <span className="menu-icon"><Icon name="sortAscending" /></span>
        Classificar em ordem crescente
      </button>
      <button type="button" onClick={() => sort(true)}>
        <span className="menu-icon"><Icon name="sortDescending" /></span>
        Classificar em ordem decrescente
      </button>
      <button
        type="button"
        disabled={!isFiltered}
        onClick={() => {
          onClose();
          actions.applyFilter(col, options, new Set(options.map(({ text }) => text)));
        }}
      >
        <span className="menu-icon"><Icon name="clearFilter" /></span>
        Mostrar tudo desta coluna
      </button>
      <hr />
      <form
        onSubmit={(event) => {
          event.preventDefault();
          if (chosen > 0) apply();
        }}
      >
        <label className="filter-search">
          <Icon name="searchSmall" />
          <input
            type="text"
            autoFocus
            aria-label="Pesquisar na lista"
            placeholder="Pesquisar"
            value={search}
            onChange={(event) => {
              const key = filterKey(event.target.value);
              setSearch(event.target.value);
              // Quem pesquisa quer o que achou. Apagar a pesquisa volta à escolha que valia antes.
              setChecked(new Set(options.filter(({ text, isAccepted }) => (key === "" ? isAccepted : filterKey(text).includes(key))).map(({ text }) => text)));
            }}
          />
        </label>
        <div className="filter-list">
          {listed.length > 0 ? (
            <label>
              <input
                ref={(element) => {
                  allBox.current = element;
                  if (element) element.indeterminate = chosen > 0 && chosen < listed.length;
                }}
                type="checkbox"
                checked={chosen === listed.length}
                onChange={(event) => {
                  const next = new Set(checked);
                  for (const { text } of listed) {
                    if (event.target.checked) next.add(text);
                    else next.delete(text);
                  }
                  setChecked(next);
                }}
              />
              <span>{search.trim() === "" ? "Selecionar tudo" : "Selecionar os resultados"}</span>
              <small>{listed.length.toLocaleString("pt-BR")}</small>
            </label>
          ) : (
            <p className="hint">Nenhum valor com este texto.</p>
          )}
          {listed.slice(0, MAX_SHOWN).map(({ text, count }) => (
            <label key={text}>
              <input
                type="checkbox"
                checked={checked.has(text)}
                onChange={(event) => {
                  const next = new Set(checked);
                  if (event.target.checked) next.add(text);
                  else next.delete(text);
                  setChecked(next);
                }}
              />
              <span className={text === "" ? "hint" : undefined}>{text === "" ? "(vazias)" : text}</span>
              <small>{count.toLocaleString("pt-BR")}</small>
            </label>
          ))}
          {listed.length > MAX_SHOWN && <p className="hint">Mostrando {MAX_SHOWN} de {listed.length.toLocaleString("pt-BR")}. Pesquise para achar os outros.</p>}
        </div>
        <footer>
          <button type="button" onClick={onClose}>Cancelar</button>
          <button type="submit" className="primary" disabled={chosen === 0}>Aplicar</button>
        </footer>
      </form>
    </Popover>
  );
}

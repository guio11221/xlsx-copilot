import { useState } from "react";
import type { SortKey } from "../document/rows.ts";
import { Icon } from "../icons/Icon.tsx";
import { Dialog } from "./Dialog.tsx";

const MAX_KEYS = 5;

interface SortDialogProps {
  /** Os títulos das colunas da lista. */
  columns: readonly string[];
  /** A coluna da célula selecionada, que é o primeiro critério. */
  current: number;
  onSort: (keys: SortKey[]) => void;
  onClose: () => void;
}

/** Classifica por várias colunas: cada uma decide entre as linhas que a anterior deixou iguais. */
export function SortDialog({ columns, current, onSort, onClose }: SortDialogProps) {
  const [keys, setKeys] = useState<SortKey[]>([{ column: Math.max(current, 0), descending: false }]);
  const change = (index: number, next: Partial<SortKey>) => setKeys(keys.with(index, { ...keys[index]!, ...next }));
  const unused = columns.findIndex((_, column) => !keys.some((key) => key.column === column));

  return (
    <Dialog
      title="Classificar"
      className="sort-dialog"
      onClose={onClose}
      onSubmit={() => {
        onClose();
        onSort(keys);
      }}
      footer={
        <>
          <button type="submit" className="primary">Classificar</button>
          <button type="button" onClick={onClose}>Cancelar</button>
        </>
      }
    >
      <ol>
        {keys.map((key, index) => (
          <li key={index}>
            <span>{index === 0 ? "Por" : "Depois por"}</span>
            <select aria-label={`Coluna do critério ${index + 1}`} value={key.column} autoFocus onChange={(event) => change(index, { column: Number(event.target.value) })}>
              {columns.map((name, column) => (
                <option key={column} value={column} disabled={column !== key.column && keys.some((other) => other.column === column)}>{name}</option>
              ))}
            </select>
            <select aria-label={`Ordem do critério ${index + 1}`} value={String(key.descending)} onChange={(event) => change(index, { descending: event.target.value === "true" })}>
              <option value="false">Crescente (A a Z, 0 a 9)</option>
              <option value="true">Decrescente (Z a A, 9 a 0)</option>
            </select>
            <button type="button" className="icon-button" aria-label={`Tirar o critério ${index + 1}`} disabled={keys.length === 1} onClick={() => setKeys(keys.toSpliced(index, 1))}>
              <Icon name="close" />
            </button>
          </li>
        ))}
      </ol>
      <button type="button" className="link plain" disabled={unused < 0 || keys.length >= MAX_KEYS} onClick={() => setKeys([...keys, { column: unused, descending: false }])}>
        Acrescentar coluna
      </button>
    </Dialog>
  );
}

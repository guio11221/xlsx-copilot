import { Add16Regular } from "@fluentui/react-icons";
import { useEffect, useRef, useState } from "react";
import { Menu, type Anchor } from "./Menu.tsx";

interface SheetTabsProps {
  names: readonly string[];
  selected: number;
  problemSheets: ReadonlySet<number>;
  onSelect: (sheet: number) => void;
  onAdd: () => void;
  onRename: (sheet: number, name: string) => void;
  onDuplicate: (sheet: number) => void;
  onMove: (sheet: number, to: number) => void;
  onRemove: (sheet: number) => void;
  onLeave: () => void;
}

/** Abas no rodapé. Duplo clique renomeia, e o botão direito mostra o resto. */
export function SheetTabs(props: SheetTabsProps) {
  const { names, selected, problemSheets, onSelect, onAdd, onRename, onDuplicate, onMove, onRemove, onLeave } = props;
  const [renaming, setRenaming] = useState<{ sheet: number; name: string } | null>(null);
  const [menu, setMenu] = useState<{ sheet: number; anchor: Anchor } | null>(null);
  const strip = useRef<HTMLElement>(null);

  useEffect(() => {
    strip.current?.querySelector('[aria-current="true"]')?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [selected, names.length]);

  const finish = (save: boolean) => {
    // Esc e Enter tiram o campo da tela, o que dispara este mesmo aviso de novo.
    if (!renaming) return;
    setRenaming(null);
    if (save && renaming.name.trim() && renaming.name !== names[renaming.sheet]) onRename(renaming.sheet, renaming.name.trim());
    onLeave();
  };

  return (
    <nav className="sheet-tabs" aria-label="Abas" ref={strip}>
      {names.map((name, index) =>
        renaming?.sheet === index ? (
          <input
            key={index}
            aria-label="Nome da aba"
            autoFocus
            value={renaming.name}
            maxLength={31}
            size={Math.max(renaming.name.length, 4)}
            onFocus={(event) => event.target.select()}
            onChange={(event) => setRenaming({ sheet: index, name: event.target.value })}
            onBlur={() => finish(true)}
            onKeyDown={(event) => {
              if (event.key === "Enter") finish(true);
              if (event.key === "Escape") finish(false);
            }}
          />
        ) : (
          <button
            key={index}
            type="button"
            className={problemSheets.has(index) ? "has-problem" : ""}
            aria-current={index === selected}
            onPointerDown={(event) => event.preventDefault()}
            onClick={() => onSelect(index)}
            onDoubleClick={() => setRenaming({ sheet: index, name })}
            onContextMenu={(event) => {
              event.preventDefault();
              onSelect(index);
              setMenu({ sheet: index, anchor: { x: event.clientX, y: event.clientY } });
            }}
          >
            {name || "(sem nome)"}
          </button>
        ),
      )}
      <button type="button" className="add" aria-label="Nova aba" title="Nova aba" onPointerDown={(event) => event.preventDefault()} onClick={onAdd}>
        <Add16Regular />
      </button>
      {menu && (
        <Menu
          anchor={menu.anchor}
          onClose={() => {
            setMenu(null);
            onLeave();
          }}
          items={[
            { label: "Renomear", onSelect: () => setRenaming({ sheet: menu.sheet, name: names[menu.sheet]! }) },
            { label: "Duplicar", onSelect: () => onDuplicate(menu.sheet) },
            "separator",
            { label: "Mover para a esquerda", disabled: menu.sheet === 0, onSelect: () => onMove(menu.sheet, menu.sheet - 1) },
            { label: "Mover para a direita", disabled: menu.sheet === names.length - 1, onSelect: () => onMove(menu.sheet, menu.sheet + 1) },
            "separator",
            { label: "Excluir", disabled: names.length === 1, onSelect: () => onRemove(menu.sheet) },
          ]}
        />
      )}
    </nav>
  );
}

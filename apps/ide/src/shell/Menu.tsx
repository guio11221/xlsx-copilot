import { Checkmark16Regular } from "@fluentui/react-icons";
import { useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent, type ReactNode } from "react";

export type MenuItem =
  | "separator"
  | {
      label: string;
      icon?: ReactNode;
      shortcut?: string | undefined;
      checked?: boolean;
      disabled?: boolean;
      onSelect: () => void;
    };

/** Ponto da tela, ou o retângulo de um botão, sob o qual abrir. */
export type Anchor = { x: number; y: number } | DOMRect;

interface PopoverProps {
  anchor: Anchor;
  onClose: () => void;
  className?: string;
  onKeyDown?: (event: KeyboardEvent) => void;
  children: ReactNode;
}

/** Janelinha flutuante. Fecha com Esc, com um clique fora ou ao perder o foco. */
export function Popover({ anchor, onClose, className = "", onKeyDown, children }: PopoverProps) {
  const element = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ left: number; top: number } | null>(null);

  useLayoutEffect(() => {
    const { width, height } = element.current!.getBoundingClientRect();
    const [x, y, above] = "width" in anchor ? [anchor.left, anchor.bottom + 2, anchor.top - 2] : [anchor.x, anchor.y, anchor.y];
    const overflows = y + height > window.innerHeight - 4;
    setPlace({ left: Math.max(Math.min(x, window.innerWidth - width - 4), 4), top: Math.max(overflows ? above - height : y, 4) });
  }, [anchor]);

  // Só depois de posicionado: enquanto está invisível, o navegador ignora o foco,
  // e o Esc e as setas não chegariam aqui.
  const isPlaced = place !== null;
  useLayoutEffect(() => {
    if (isPlaced && !element.current!.contains(document.activeElement)) element.current!.focus({ preventScroll: true });
  }, [isPlaced]);

  useEffect(() => {
    const onPointerDown = (event: PointerEvent) => {
      if (!element.current?.contains(event.target as Node)) onClose();
    };
    // Na captura, para valer mesmo quando a grade interrompe o evento.
    window.addEventListener("pointerdown", onPointerDown, true);
    window.addEventListener("blur", onClose);
    return () => {
      window.removeEventListener("pointerdown", onPointerDown, true);
      window.removeEventListener("blur", onClose);
    };
  }, [onClose]);

  return (
    <div
      ref={element}
      tabIndex={-1}
      className={`popover ${className}`}
      style={place ?? { visibility: "hidden" }}
      onKeyDown={(event) => {
        event.stopPropagation();
        if (event.key === "Escape") onClose();
        else onKeyDown?.(event);
      }}
      onContextMenu={(event) => event.preventDefault()}
    >
      {children}
    </div>
  );
}

export function Menu({ items, anchor, onClose }: { items: readonly MenuItem[]; anchor: Anchor; onClose: () => void }) {
  const list = useRef<HTMLDivElement>(null);

  const onKeyDown = (event: KeyboardEvent) => {
    const buttons = [...list.current!.querySelectorAll<HTMLButtonElement>("button:enabled")];
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = { ArrowDown: current + 1, ArrowUp: current < 0 ? -1 : current - 1, Home: 0, End: -1 }[event.key];
    if (next === undefined) return;
    event.preventDefault();
    buttons.at(next % buttons.length)?.focus();
  };

  return (
    <Popover anchor={anchor} onClose={onClose} className="menu" onKeyDown={onKeyDown}>
      <div role="menu" ref={list}>
        {items.map((item, index) =>
          item === "separator" ? (
            <hr key={index} />
          ) : (
            <button
              key={index}
              type="button"
              role={item.checked === undefined ? "menuitem" : "menuitemradio"}
              aria-checked={item.checked}
              disabled={item.disabled}
              onPointerEnter={(event) => event.currentTarget.focus({ preventScroll: true })}
              onClick={() => {
                onClose();
                item.onSelect();
              }}
            >
              <span className="menu-icon">{item.checked ? <Checkmark16Regular /> : item.icon}</span>
              <span>{item.label}</span>
              {item.shortcut && <kbd>{item.shortcut}</kbd>}
            </button>
          ),
        )}
      </div>
    </Popover>
  );
}

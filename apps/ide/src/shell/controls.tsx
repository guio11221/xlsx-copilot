import { ChevronDown12Regular } from "@fluentui/react-icons";
import { useCallback, useState, type MouseEvent, type ReactNode } from "react";
import { Menu, Popover, type Anchor, type MenuItem } from "./Menu.tsx";

interface ToolButtonProps {
  label: string;
  /** Aparece na dica, junto com o nome. */
  shortcut?: string;
  icon?: ReactNode;
  /** Mostra o nome ao lado ou, em botões grandes, abaixo do ícone. */
  text?: ReactNode;
  size?: "small" | "large";
  pressed?: boolean;
  disabled?: boolean;
  drop?: boolean;
  onClick: (event: MouseEvent<HTMLButtonElement>) => void;
}

/** Botão das barras. Não tira o foco da planilha, para o teclado continuar nela. */
export function ToolButton({ label, shortcut, icon, text, size = "small", pressed, disabled, drop, onClick }: ToolButtonProps) {
  return (
    <button
      type="button"
      className={`tool ${size}`}
      aria-label={label}
      aria-pressed={pressed}
      aria-haspopup={drop ? "menu" : undefined}
      title={shortcut ? `${label} (${shortcut})` : label}
      disabled={disabled}
      onPointerDown={(event) => event.preventDefault()}
      onClick={onClick}
    >
      {icon}
      {text && <span>{text}</span>}
      {drop && <ChevronDown12Regular className="chevron" />}
    </button>
  );
}

interface DropButtonProps extends Omit<ToolButtonProps, "onClick" | "drop"> {
  onClosed: () => void;
}

/** Botão que abre um menu. */
export function MenuButton({ items, onClosed, ...button }: DropButtonProps & { items: readonly MenuItem[] }) {
  const { anchor, open, close } = useAnchor(onClosed);
  return (
    <>
      <ToolButton {...button} drop onClick={open} />
      {anchor && <Menu items={items} anchor={anchor} onClose={close} />}
    </>
  );
}

/** Botão que abre um conteúdo qualquer, como a paleta de cores. */
export function PopoverButton({ children, onClosed, ...button }: DropButtonProps & { children: (close: () => void) => ReactNode }) {
  const { anchor, open, close } = useAnchor(onClosed);
  return (
    <>
      <ToolButton {...button} drop onClick={open} />
      {anchor && (
        <Popover anchor={anchor} onClose={close}>
          {children(close)}
        </Popover>
      )}
    </>
  );
}

function useAnchor(onClosed: () => void) {
  const [anchor, setAnchor] = useState<Anchor | null>(null);
  const close = useCallback(() => {
    setAnchor(null);
    onClosed();
  }, [onClosed]);
  return { anchor, open: (event: MouseEvent<HTMLButtonElement>) => setAnchor(event.currentTarget.getBoundingClientRect()), close };
}

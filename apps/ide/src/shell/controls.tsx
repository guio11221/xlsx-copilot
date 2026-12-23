import { useCallback, useState, type MouseEvent, type ReactNode } from "react";
import { Icon } from "../icons/Icon.tsx";
import { Menu, Popover, type Anchor, type MenuItem } from "./Menu.tsx";
import type { Tool } from "./tools.ts";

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
      {drop && <Icon name="chevronDownSmall" className="chevron" />}
    </button>
  );
}

interface CommandButtonProps {
  tool: Tool;
  /** Ícone, no lugar do que o comando já tem. Um botão grande precisa de um maior. */
  icon?: ReactNode;
  size?: "small" | "large";
  /** Mostra o nome curto ao lado do ícone. */
  named?: boolean;
  /** O comando abre um painel. */
  drop?: boolean;
}

/** O botão de um comando do aplicativo. */
export function CommandButton({ tool, icon, size = "small", named = size === "large", drop }: CommandButtonProps) {
  return (
    <ToolButton
      label={tool.label}
      size={size}
      icon={icon ?? (tool.icon && <Icon name={tool.icon} />)}
      onClick={(event) => tool.run(event.currentTarget.getBoundingClientRect())}
      {...(named && { text: tool.text ?? tool.label })}
      {...(tool.shortcut && { shortcut: tool.shortcut })}
      {...(tool.pressed !== undefined && { pressed: tool.pressed })}
      {...(tool.disabled !== undefined && { disabled: tool.disabled })}
      {...(drop && { drop })}
    />
  );
}

/** Comandos como itens de um menu. */
export const menuOf = (...tools: (Tool | "separator")[]): MenuItem[] =>
  tools.map((tool) =>
    tool === "separator"
      ? tool
      : { label: tool.label, icon: tool.icon && <Icon name={tool.icon} />, shortcut: tool.shortcut, disabled: tool.disabled ?? false, onSelect: () => tool.run({ x: globalThis.innerWidth / 2 - 190, y: 160 }) },
  );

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

function useAnchor(onClosed: () => void) {
  const [anchor, setAnchor] = useState<Anchor | null>(null);
  const close = useCallback(() => {
    setAnchor(null);
    onClosed();
  }, [onClosed]);
  return { anchor, open: (event: MouseEvent<HTMLButtonElement>) => setAnchor(event.currentTarget.getBoundingClientRect()), close };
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

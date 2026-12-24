import type { ComponentProps, Ref } from "react";
import { CommandButton } from "./controls.tsx";
import type { Tools } from "./tools.ts";
import { ToolSearch } from "./ToolSearch.tsx";

interface TitleBarProps {
  name: string;
  /** Ao lado do nome: se está salvo, por salvar ou sendo salvo. */
  status: string;
  tools: Tools;
  places: ComponentProps<typeof ToolSearch>["places"];
  searchRef: Ref<HTMLInputElement>;
  onLeave: () => void;
}

/** Barra de título da janela, com os comandos mais usados e a pesquisa. Arrastá-la move a janela. */
export function TitleBar({ name, status, tools, places, searchRef, onLeave }: TitleBarProps) {
  return (
    <header className="title-bar">
      <div className="quick-access" role="toolbar" aria-label="Acesso rápido">
        <CommandButton tool={tools.save} />
        <CommandButton tool={tools.undo} />
        <CommandButton tool={tools.redo} />
      </div>
      <p className="document-name">
        {name}
        <span role="status">{status}</span>
      </p>
      <ToolSearch places={places} inputRef={searchRef} onLeave={onLeave} />
    </header>
  );
}

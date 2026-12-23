import type { WorkbookSpec } from "@xlsx-copilot/core";
import { useCallback, useEffect, useRef, useState, type CSSProperties, type ReactNode } from "react";
import { Icon } from "../icons/Icon.tsx";
import type { MenuCommand, RecentFile } from "../../shared/desktop-api.ts";
import type { Notice } from "../project/useProject.ts";
import { ConvertPage } from "../convert/ConvertPage.tsx";
import type { useConversions } from "../convert/useConversions.ts";
import { createTemplates, type Template } from "./templates.ts";
import { Thumbnail } from "./Thumbnail.tsx";
import { formatWhen } from "./when.ts";

/** Quantos modelos cabem em uma linha da janela no tamanho inicial. */
const SHOWN_TEMPLATES = 5;

interface StartScreenProps {
  /** Já há um documento em uso, que pode ser salvo e ao qual dá para voltar. */
  hasDocument: boolean;
  canExport: boolean;
  notice: Notice | null;
  onCommand: (command: MenuCommand) => void;
  onTemplate: (spec: WorkbookSpec) => void;
  onRecent: (id: string) => void;
  conversions: ReturnType<typeof useConversions>;
  onClose: () => void;
}

/** Tela inicial, que também é a guia Arquivo: modelos, arquivos recentes e o que fazer com o atual. */
export function StartScreen({ hasDocument, canExport, notice, onCommand, onTemplate, onRecent, conversions, onClose }: StartScreenProps) {
  const [templates] = useState(() => createTemplates(new Date()));
  const [page, setPage] = useState<"home" | "convert">("home");
  const [showsAll, setShowsAll] = useState(false);
  const content = useRef<HTMLElement>(null);

  // O teclado começa aqui dentro, para Esc e Tab funcionarem.
  useEffect(() => content.current?.querySelector<HTMLElement>(".template")?.focus({ preventScroll: true }), []);

  return (
    <div
      className={hasDocument ? "start" : "start entering"}
      role="dialog"
      aria-label="Início"
      onKeyDown={(event) => {
        if (event.key === "Escape") onClose();
      }}
    >
      <nav className="start-rail" aria-label="Arquivo">
        {/* Ao abrir o aplicativo, ainda não há planilha para onde voltar. */}
        {hasDocument ? (
          <button type="button" className="back" aria-label="Voltar à planilha" title="Voltar à planilha (Esc)" onClick={onClose}>
            <Icon name="back" />
          </button>
        ) : (
          <p className="start-brand">xlsx-copilot</p>
        )}
        <RailButton icon={<Icon name="home" />} label="Início" current={page === "home"} onClick={() => setPage("home")} />
        <RailButton icon={<Icon name="open" />} label="Abrir" shortcut="Ctrl+O" onClick={() => onCommand("open")} />
        <RailButton icon={<Icon name="convert" />} label="Converter" current={page === "convert"} onClick={() => setPage("convert")} />
        {hasDocument && (
          <>
            <hr />
            <RailButton icon={<Icon name="save" />} label="Salvar" shortcut="Ctrl+S" onClick={() => onCommand("save")} />
            <RailButton icon={<Icon name="saveAs" />} label="Salvar como" shortcut="Ctrl+Shift+S" onClick={() => onCommand("saveAs")} />
            <RailButton
              icon={<Icon name="exportFile" />}
              label="Exportar .xlsx"
              shortcut={canExport ? "Ctrl+E" : "corrija os problemas primeiro"}
              disabled={!canExport}
              onClick={() => onCommand("export")}
            />
          </>
        )}
        <RailButton className="last" label="Sair" shortcut="Alt+F4" onClick={() => onCommand("close")} />
      </nav>
      <div className="start-strip" />
      <main className="start-content" ref={content}>
        {notice && (
          <p className={`start-notice ${notice.kind}`} role={notice.kind === "error" ? "alert" : "status"}>
            {notice.text}
          </p>
        )}
        {page === "convert" ? (
          <ConvertPage items={conversions.items} onChoose={() => void conversions.choose()} onClear={conversions.clear} />
        ) : (
          <>
            <section aria-labelledby="start-new">
              <header>
                <h2 id="start-new">Nova planilha</h2>
                <button type="button" className="plain link" aria-expanded={showsAll} onClick={() => setShowsAll(!showsAll)}>
                  {showsAll ? "Mostrar menos" : "Todos os modelos"}
                </button>
              </header>
              <div className="templates">
                {(showsAll ? templates : templates.slice(0, SHOWN_TEMPLATES)).map((template, index) => (
                  <TemplateButton key={template.name} template={template} at={index} onPick={onTemplate} />
                ))}
              </div>
            </section>
            <RecentList onOpen={onRecent} onBrowse={() => onCommand("open")} />
          </>
        )}
      </main>
    </div>
  );
}

interface RailButtonProps {
  label: string;
  icon?: ReactNode;
  shortcut?: string;
  current?: boolean;
  disabled?: boolean;
  className?: string;
  onClick: () => void;
}

function RailButton({ label, icon, shortcut, current, disabled, className, onClick }: RailButtonProps) {
  return (
    <button type="button" className={className} aria-current={current} disabled={disabled} title={shortcut ? `${label} (${shortcut})` : label} onClick={onClick}>
      <span className="menu-icon">{icon}</span>
      {label}
    </button>
  );
}

function TemplateButton({ template: { name, spec }, at, onPick }: { template: Template; at: number; onPick: (spec: WorkbookSpec) => void }) {
  return (
    <button type="button" className="template" style={{ "--at": at } as CSSProperties} onClick={() => onPick(spec)}>
      <Thumbnail spec={spec} />
      {name}
    </button>
  );
}

function RecentList({ onOpen, onBrowse }: { onOpen: (id: string) => void; onBrowse: () => void }) {
  const [files, setFiles] = useState<RecentFile[] | null>(null);
  const [search, setSearch] = useState("");
  const [now] = useState(Date.now);
  const reload = useCallback(() => window.desktop.listRecent().then(setFiles), []);
  useEffect(() => {
    void reload();
  }, [reload]);

  const wanted = fold(search.trim());
  const found = files?.filter(({ fileName, folder }) => fold(`${folder}\\${fileName}`).includes(wanted)) ?? [];

  return (
    <section aria-labelledby="start-recent">
      <header>
        <h2 id="start-recent">Recentes</h2>
        {files && files.length > 0 && (
          <label className="recent-search">
            <Icon name="searchSmall" />
            <input type="search" aria-label="Pesquisar nos recentes" placeholder="Pesquisar" value={search} onChange={(event) => setSearch(event.target.value)} />
          </label>
        )}
      </header>
      {files && files.length === 0 && (
        <p className="recent-empty">
          Os arquivos que você abrir ou salvar aparecem aqui.{" "}
          <button type="button" className="plain link" onClick={onBrowse}>
            Abrir um arquivo
          </button>
        </p>
      )}
      {files && files.length > 0 && found.length === 0 && <p className="recent-empty">Nenhum arquivo com “{search.trim()}”.</p>}
      <ul className="recent">
        {found.map(({ id, name, fileName, folder, kind, usedAt, pinned }) => (
          <li key={id}>
            <button type="button" className="recent-file" title={`${folder}\\${fileName}`} onClick={() => onOpen(id)}>
              <span className={`file-icon ${kind}`}>{kind === "xlsx" ? <Icon name="table" /> : <Icon name="projectFile" />}</span>
              <span className="recent-name">
                {name}
                <small>{folder}</small>
              </span>
              <span className="recent-kind">{kind === "xlsx" ? "Excel" : "Projeto"}</span>
              <span className="recent-when">{formatWhen(usedAt, now)}</span>
            </button>
            <button
              type="button"
              className="icon-button"
              aria-pressed={pinned}
              aria-label={`${pinned ? "Desafixar" : "Fixar"} ${name}`}
              title={pinned ? "Desafixar" : "Fixar no topo"}
              onClick={() => void window.desktop.pinRecent(id, !pinned).then(reload)}
            >
              {pinned ? <Icon name="pinned" /> : <Icon name="pin" />}
            </button>
            <button
              type="button"
              className="icon-button"
              aria-label={`Tirar ${name} da lista`}
              title="Tirar da lista (o arquivo não é apagado)"
              onClick={() => void window.desktop.removeRecent(id).then(reload)}
            >
              <Icon name="close" />
            </button>
          </li>
        ))}
      </ul>
    </section>
  );
}

/** Para a pesquisa ignorar maiúsculas e acentos. */
const fold = (text: string): string => text.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();

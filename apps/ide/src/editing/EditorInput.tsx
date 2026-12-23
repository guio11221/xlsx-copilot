import { useLayoutEffect, type ComponentProps, type RefObject } from "react";
import type { CellEditor, EditorField } from "./useCellEditor.ts";

interface EditorInputProps extends Omit<ComponentProps<"textarea">, "ref" | "value" | "onChange"> {
  editor: CellEditor;
  field: EditorField;
  /** Texto mostrado fora da edição. */
  idleText: string;
  /** Chamado quando a digitação começa sem ter havido um F2 ou clique. */
  onStart: (text: string, caret: number) => void;
  inputRef: RefObject<HTMLTextAreaElement | null>;
}

/**
 * Campo ligado à edição da célula. Há um na grade e outro na barra de fórmulas.
 * É de várias linhas porque um texto pode ter quebras, que um campo simples apagaria.
 */
export function EditorInput({ editor, field, idleText, onStart, inputRef, ...rest }: EditorInputProps) {
  const { editing, wantedCaret } = editor;
  const isCurrent = editing?.field === field;

  useLayoutEffect(() => {
    if (!wantedCaret || !isCurrent) return;
    inputRef.current!.focus({ preventScroll: true });
    inputRef.current!.setSelectionRange(wantedCaret.at, wantedCaret.at);
    // Só quando o cursor foi pedido de fora; digitar já o deixa no lugar certo.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [wantedCaret]);

  return (
    <textarea
      {...rest}
      ref={inputRef}
      rows={1}
      wrap={rest.wrap ?? "off"}
      value={editing ? editing.text : idleText}
      onChange={({ target }) => {
        const at = target.selectionStart ?? target.value.length;
        if (editing) editor.change(target.value, at);
        else onStart(target.value, at);
      }}
      onKeyPress={(event) => {
        // Quem trata o Enter é a planilha. Um que venha de outro campo, como a
        // caixa de nome, chega aqui já com o foco trocado e viraria uma quebra.
        if (event.key === "Enter") event.preventDefault();
      }}
      onSelect={({ currentTarget }) => {
        if (isCurrent) editor.moveCaret(currentTarget.selectionStart ?? 0);
      }}
      autoComplete="off"
      spellCheck={false}
    />
  );
}

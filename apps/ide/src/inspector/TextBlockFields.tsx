import type { TextBlock } from "@xlsx-copilot/core";
import { Field, TextField } from "./fields.tsx";

const STYLES: Record<TextBlock["style"], string> = { title: "Título", subtitle: "Subtítulo", note: "Observação" };

type TextCommand = { type: "setText"; text: string } | { type: "setTextStyle"; style: TextBlock["style"] };

interface TextBlockFieldsProps {
  block: TextBlock;
  error: string | undefined;
  edit: (command: TextCommand, mergeKey?: string) => void;
}

/** Propriedades de um bloco de texto. */
export function TextBlockFields({ block, error, edit }: TextBlockFieldsProps) {
  return (
    <>
      <h2>Texto</h2>
      <TextField label="Conteúdo" value={block.text} error={error} onChange={(text, mergeKey) => edit({ type: "setText", text }, mergeKey)} />
      <Field label="Estilo">
        {(props) => (
          <select
            {...props}
            value={block.style}
            onChange={(event) => edit({ type: "setTextStyle", style: event.target.value as TextBlock["style"] })}
          >
            {Object.entries(STYLES).map(([style, name]) => (
              <option key={style} value={style}>{name}</option>
            ))}
          </select>
        )}
      </Field>
    </>
  );
}

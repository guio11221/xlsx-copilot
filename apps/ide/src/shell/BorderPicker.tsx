import { useState } from "react";
import type { BorderKind, BorderLine } from "../document/style.ts";
import { Icon, type IconName } from "../icons/Icon.tsx";
import { ColorPicker } from "./ColorPicker.tsx";

const KINDS: { kind: BorderKind; label: string; icon: IconName }[] = [
  { kind: "all", label: "Todas as bordas", icon: "borderAll" },
  { kind: "outer", label: "Bordas externas", icon: "borderOuter" },
  { kind: "inner", label: "Bordas internas", icon: "borderInner" },
  { kind: "none", label: "Sem borda", icon: "borderNone" },
  { kind: "top", label: "Borda superior", icon: "borderTop" },
  { kind: "bottom", label: "Borda inferior", icon: "borderBottom" },
  { kind: "left", label: "Borda esquerda", icon: "borderLeft" },
  { kind: "right", label: "Borda direita", icon: "borderRight" },
];

const STROKES: { style: NonNullable<BorderLine["style"]>; label: string; css: string }[] = [
  { style: "thin", label: "Fina", css: "1px solid" },
  { style: "medium", label: "Média", css: "2px solid" },
  { style: "thick", label: "Grossa", css: "3px solid" },
  { style: "dashed", label: "Tracejada", css: "1px dashed" },
  { style: "dotted", label: "Pontilhada", css: "1px dotted" },
  { style: "double", label: "Dupla", css: "3px double" },
];

interface BorderPickerProps {
  line: BorderLine;
  onLine: (line: BorderLine) => void;
  onPick: (kind: BorderKind) => void;
}

/** Escolhe o traçado e onde desenhar. Fica aberto, porque é comum combinar mais de um. */
export function BorderPicker({ line, onLine, onPick }: BorderPickerProps) {
  const [showsColors, setShowsColors] = useState(false);
  const { style = "thin", color = "#000000" } = line;
  return (
    <>
      <div className="border-kinds">
        {KINDS.map(({ kind, label, icon }) => (
          <button key={kind} type="button" className="tool" aria-label={label} title={label} onClick={() => onPick(kind)}>
            <Icon name={icon} />
          </button>
        ))}
      </div>
      <h4>Traçado</h4>
      <div className="border-strokes">
        {STROKES.map(({ style: stroke, label, css }) => (
          <button key={stroke} type="button" aria-label={label} title={label} aria-pressed={stroke === style} onClick={() => onLine({ ...line, style: stroke })}>
            <i style={{ borderTop: `${css} ${color}` }} />
          </button>
        ))}
      </div>
      <button type="button" className="plain border-color" aria-expanded={showsColors} onClick={() => setShowsColors(!showsColors)}>
        <i style={{ backgroundColor: color }} />
        Cor da borda
        <Icon name="chevronDownSmall" />
      </button>
      {showsColors && (
        <ColorPicker
          value={color}
          noneLabel="Automática"
          onPick={(picked) => {
            onLine({ ...line, color: picked ?? "#000000" });
            setShowsColors(false);
          }}
        />
      )}
    </>
  );
}

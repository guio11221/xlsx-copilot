const BASE = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#1F4E78", "#C55A11", "#7F7F7F", "#BF9000", "#2E75B6", "#548235"];
/** Misturas de cada cor com branco (positivo) ou preto (negativo), de cima para baixo. */
const SHADES = [0, 0.8, 0.6, 0.4, -0.25, -0.5];
/** O branco só escurece e o preto só clareia. */
const WHITE_SHADES = [0, -0.05, -0.15, -0.25, -0.35, -0.5];
const BLACK_SHADES = [0, 0.5, 0.35, 0.25, 0.15, 0.05];
const THEME = SHADES.flatMap((shade, row) => BASE.map((color) => mix(color, { "#FFFFFF": WHITE_SHADES, "#000000": BLACK_SHADES }[color]?.[row] ?? shade)));
const STANDARD = ["#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0"];

interface ColorPickerProps {
  value: string | undefined;
  /** Nome da opção que volta ao padrão, como "Sem preenchimento". */
  noneLabel: string;
  onPick: (color: string | null) => void;
}

/** Paleta no formato do Office: tons por coluna, cores padrão e uma livre. */
export function ColorPicker({ value, noneLabel, onPick }: ColorPickerProps) {
  const swatch = (color: string, index: number) => (
    <button
      key={index}
      type="button"
      className="swatch"
      style={{ backgroundColor: color }}
      aria-label={color}
      aria-pressed={value?.toUpperCase() === color}
      title={color}
      onClick={() => onPick(color)}
    />
  );
  return (
    <div className="color-picker">
      <button type="button" className="plain" onClick={() => onPick(null)}>
        {noneLabel}
      </button>
      <p>Cores do tema</p>
      <div className="swatches">{THEME.map(swatch)}</div>
      <p>Cores padrão</p>
      <div className="swatches">{STANDARD.map(swatch)}</div>
      <label className="plain">
        Outra cor…
        <input type="color" defaultValue={value ?? "#1F4E78"} onBlur={(event) => event.target.value !== (value ?? "#1F4E78").toLowerCase() && onPick(event.target.value.toUpperCase())} />
      </label>
    </div>
  );
}

function mix(color: string, shade: number): string {
  const target = shade > 0 ? 255 : 0;
  const channel = (offset: number) => {
    const value = parseInt(color.slice(offset, offset + 2), 16);
    return Math.round(value + (target - value) * Math.abs(shade)).toString(16).padStart(2, "0");
  };
  return `#${channel(1)}${channel(3)}${channel(5)}`.toUpperCase();
}

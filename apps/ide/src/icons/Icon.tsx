import { DRAWINGS, type IconName } from "./drawings.tsx";

export type { IconName };

/** Um ícone. É decorativo: quem dá o nome ao botão é o texto ou o `aria-label` dele. */
export function Icon({ name, className }: { name: IconName; className?: string }) {
  const { size, drawing } = DRAWINGS[name];
  return (
    <svg className={className ? `icon ${className}` : "icon"} width={size} height={size} viewBox={`0 0 ${size} ${size}`} aria-hidden="true">
      {drawing}
    </svg>
  );
}

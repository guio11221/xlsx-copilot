/** Cores das séries, nesta ordem. Vizinhas continuam distintas para quem não diferencia certas cores. */
const COLORS = ["#257DE0", "#F47230", "#00B894", "#F2A600", "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"];

/** Cor de um texto escrito sobre outra cor: a que tiver mais contraste. */
export function inkOn(color: string): string {
  const light = [1, 3, 5].reduce((sum, at, index) => sum + [0.2126, 0.7152, 0.0722][index]! * (parseInt(color.slice(at, at + 2), 16) / 255) ** 2.2, 0);
  return light > 0.25 ? "#262626" : "#FFFFFF";
}

/** A cor da série ou da fatia em uma posição. Depois da oitava, elas voltam mais escuras. */
export function chartColor(index: number): string {
  const color = COLORS[index % COLORS.length]!;
  const shade = 1 - 0.3 * (Math.floor(index / COLORS.length) % 3);
  const channel = (at: number) => Math.round(parseInt(color.slice(at, at + 2), 16) * shade).toString(16).padStart(2, "0");
  return `#${channel(1)}${channel(3)}${channel(5)}`.toUpperCase();
}

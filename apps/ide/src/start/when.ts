const TIME: Intl.DateTimeFormatOptions = { hour: "2-digit", minute: "2-digit" };

/**
 * Quando algo aconteceu, do jeito que se fala.
 * @example formatWhen(ontemAsNove, agora) // "Ontem, 09:00"
 */
export function formatWhen(time: number, now: number): string {
  const date = new Date(time);
  const clock = date.toLocaleTimeString("pt-BR", TIME);
  const days = Math.round((startOfDay(now) - startOfDay(time)) / 86_400_000);
  if (days === 0) return `Hoje, ${clock}`;
  if (days === 1) return `Ontem, ${clock}`;
  const sameYear = date.getFullYear() === new Date(now).getFullYear();
  return date.toLocaleDateString("pt-BR", { day: "numeric", month: "long", ...(!sameYear && { year: "numeric" }) });
}

const startOfDay = (time: number): number => new Date(time).setHours(0, 0, 0, 0);

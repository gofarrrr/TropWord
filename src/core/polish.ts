/** Polish noun or adjective: one only for 1; few for a last digit 2–4 except 12–14; many otherwise. */
export function polishPlural(count: number, one: string, few: string, many: string): string {
  const value = Math.abs(Math.trunc(count));
  const mod10 = value % 10;
  const mod100 = value % 100;
  if (value === 1) return one;
  if (mod10 >= 2 && mod10 <= 4 && (mod100 < 12 || mod100 > 14)) return few;
  return many;
}

export function polishCount(count: number, one: string, few: string, many: string): string {
  return `${count} ${polishPlural(count, one, few, many)}`;
}

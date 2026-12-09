const localDateTime = new Intl.DateTimeFormat('pl-PL', {
  day: '2-digit',
  month: '2-digit',
  year: 'numeric',
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
});

export function formatLocalDateTime(iso: string | null): string {
  if (!iso) return 'brak';
  const date = new Date(iso);
  return Number.isNaN(date.getTime()) ? 'data niedostępna' : localDateTime.format(date);
}

// Use the operation's timezone regardless of the computer's timezone.
export function currentPeruPeriod(now = new Date()) {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: 'America/Lima', year: 'numeric', month: 'numeric'
  }).formatToParts(now);
  return {month: Number(parts.find(p => p.type === 'month').value),
    year: Number(parts.find(p => p.type === 'year').value)};
}

export function periodUpdate(selected, automatic, now = new Date()) {
  if (!automatic) return null;
  const current = currentPeruPeriod(now);
  return Number(selected.month) === current.month && Number(selected.year) === current.year ? null : current;
}

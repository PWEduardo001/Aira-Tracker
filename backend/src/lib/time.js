// Date/time helpers. The app speaks ISO dates (yyyy-mm-dd) internally and
// renders "pretty" dates (e.g. "August 31, 2026") for the legacy frontend.

export const nowIso = () => new Date().toISOString();

export const todayIso = () => new Date().toISOString().slice(0, 10);

export function addDays(date, days) {
  const d = date instanceof Date ? new Date(date) : new Date(date);
  d.setUTCDate(d.getUTCDate() + days);
  return d;
}

export const isoDate = (d) => d.toISOString().slice(0, 10);

const MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

// "2026-08-31" -> "August 31, 2026". Tolerant of already-pretty input.
export function prettyDate(iso) {
  if (!iso) return '';
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso));
  if (!m) return String(iso);
  const [, y, mo, d] = m;
  return `${MONTHS[Number(mo) - 1]} ${Number(d)}, ${y}`;
}

// Whole days between two ISO dates (b - a), can be negative.
export function daysBetween(aIso, bIso) {
  if (!aIso || !bIso) return null;
  const a = new Date(`${String(aIso).slice(0, 10)}T00:00:00Z`).getTime();
  const b = new Date(`${String(bIso).slice(0, 10)}T00:00:00Z`).getTime();
  if (Number.isNaN(a) || Number.isNaN(b)) return null;
  return Math.round((b - a) / 86400000);
}

// Progress (0..100) of "now" through a [start,end] window.
export function dateProgress(startIso, endIso, nowIsoDate = todayIso()) {
  const total = daysBetween(startIso, endIso);
  if (total == null || total <= 0) return startIso && nowIsoDate >= startIso ? 100 : 0;
  const elapsed = daysBetween(startIso, nowIsoDate);
  if (elapsed == null) return 0;
  return Math.max(0, Math.min(100, Math.round((elapsed / total) * 100)));
}

export const SEVERITY_ORDER = Object.freeze([
  'INFO',
  'DEBUG',
  'WARNING',
  'ERROR',
  'CRITICAL',
]);

export function normalizeSeverityToken(raw) {
  if (!raw) return null;
  const u = String(raw).toUpperCase().trim();
  if (u === 'WARN') return 'WARNING';
  if (SEVERITY_ORDER.includes(u)) return u;
  return null;
}

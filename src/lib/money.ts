// Money stored as integer centimes. Parse decimal strings without float error.
export function toCentimes(input: string | number): number {
  const s = String(input ?? '').trim().replace(/\s/g, '').replace(',', '.');
  if (!s) return 0;
  const m = s.match(/^(-?)(\d+)(?:\.(\d{0,2}))?$/);
  if (!m) { const n = Number(s); return isNaN(n) ? 0 : Math.round(n * 100); }
  const dinars = parseInt(m[2], 10) * 100;
  const cents = parseInt(((m[3] || '') + '00').slice(0, 2), 10) || 0;
  return (m[1] === '-' ? -1 : 1) * (dinars + cents);
}
export function fromCentimes(c: number): string { return ((Number(c) || 0) / 100).toFixed(2); }
export function fmtDZD(c: number): string {
  const v = (Number(c) || 0) / 100;
  return v.toLocaleString('fr-DZ', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' دج';
}
// المرحلة 1 — البند 5: التاريخ المحلي الفعلي لجهاز المستخدم (YYYY-MM-DD) بدل تاريخ UTC الخام —
// toISOString() كان يُرجع تاريخ الأمس أو الغد خطأً بالقرب من منتصف الليل لأي مستخدم شرق أو غرب
// غرينتش (الجزائر UTC+1 مثلاً)، فيُعبّأ حقل "تاريخ اليوم" الافتراضي بتاريخ خاطئ في هذه الساعات.
export function todayStr(): string {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}
export function fmtDateTime(iso?: string): string {
  if (!iso) return '—';
  const d = new Date(iso);
  return isNaN(d.getTime()) ? iso : d.toLocaleString('fr-DZ');
}

// Budget chapter/item codes (e.g. "01-02") must always display left-to-right and in their
// stored order, even though they sit inside RTL Arabic text ("{code} — {title}"). Without an
// explicit directional isolate, the Unicode BiDi algorithm can reorder the digits/hyphen when
// the code is adjacent to strong RTL characters, visually flipping e.g. "01-02" into "02-01" —
// a pure *display* artifact, never touching the value stored in the database. Wrapping the code
// in LRI (U+2066) ... PDI (U+2069) forces it into an isolated left-to-right run that keeps its
// internal order intact regardless of surrounding context, on every platform/browser/light-dark
// theme — this works in plain text nodes, <option>, exported strings, anywhere, not just HTML
// elements that support a `dir` attribute.
export function ltrCode(code: string | number | null | undefined): string {
  if (code === null || code === undefined || code === '') return '';
  return `\u2066${code}\u2069`;
}

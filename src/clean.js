// The cleaning rules. Each rule exists twice: here in JavaScript, and in build.js as
// Power Query. Running both and comparing totals is how the report checks itself.
import { isDate, isError } from './read.js';

const DIGITS = '٠١٢٣٤٥٦٧٨٩';
export const latinDigits = (s) => s.replace(/[٠-٩]/g, (c) => DIGITS.indexOf(c)).replace(/٫/g, '.');
export const tidy = (s) => s.replace(/[\u200e\u200f\ufeff]/g, '').replace(/\u00a0/g, ' ').trim();
export const EPOCH = Date.UTC(1899, 11, 30);
export const serialOf = (y, m, d) => { const t = Date.UTC(y, m - 1, d); const x = new Date(t); return x.getUTCMonth() === m - 1 && x.getUTCDate() === d ? (t - EPOCH) / 864e5 : null; };
export const dateOf = (serial) => new Date(EPOCH + serial * 864e5);
export const iso = (serial) => dateOf(serial).toISOString().slice(0, 10);

export function toNumber(v) {
  if (typeof v === 'number') return v;
  if (typeof v !== 'string') return null;
  const s = latinDigits(v).replace(/[^0-9.\-]/g, '').replace(/\.$/, '');
  return /^-?\d*\.?\d+$/.test(s) ? +s : null;
}
export const dateParts = (v) => { const p = latinDigits(tidy(v)).split(/[^0-9]+/).filter(Boolean).slice(0, 3).map(Number); return p.length === 3 ? p : null; };
export function toDate(v, order = 'dmy') {
  if (isDate(v)) return v.serial >= 1 ? Math.floor(v.serial) : null;
  if (typeof v === 'number') return v >= 3654 && v < 109575 ? Math.floor(v) : null; // 1910 to 2199
  if (typeof v !== 'string') return null;
  const p = dateParts(v); if (!p) return null;
  let [y, m, d] = p[0] > 999 ? p : order === 'mdy' ? [p[2], p[0], p[1]] : [p[2], p[1], p[0]];
  if (y < 100) y += 2000;
  return y >= 1910 && y < 2200 ? serialOf(y, m, d) : null;
}
export const toText = (v) => v === null || isError(v) ? null : isDate(v) ? iso(Math.floor(v.serial)) : tidy(String(v)) || null;

export function cleanValue(v, c) {
  if (isError(v)) v = null;
  if (c.type === 'date') return toDate(v, c.dateOrder);
  if (c.type === 'whole' || c.type === 'decimal') {
    let n = toNumber(v);
    if (n !== null && c.type === 'whole') n = Math.round(n);
    if (n !== null && c.abs) n = Math.abs(n);
    if (n !== null && c.blankAbove !== undefined && n > c.blankAbove) n = null;
    return n;
  }
  let t = toText(v);
  if (t !== null && c.upper) t = t.toUpperCase();
  if (t !== null && c.replace && Object.hasOwn(c.replace, t)) t = c.replace[t];
  return t === null && c.blankAs ? c.blankAs : t;
}

export const TOTAL_ROW = /^(grand total|sub-?total|total|[اإ]جمالي|ال[اإ]جمالي|المجموع|المجموع الكلي|[اإ]لإجمالي الكلي|المجموع العام)\s*:?$/i;

// Applies the plan for one table. Returns rows in plan-column order.
export function cleanTable(raw, t) {
  const at = t.columns.map((c) => raw.columns.indexOf(c.source));
  const drop = new Set((t.dropRowsWith ?? []).map((x) => x.toLowerCase()));
  const keyAt = t.key ? t.columns.findIndex((c) => c.name === t.key) : -1;
  const dedupe = (t.dedupeBy ?? (t.key ? [t.key] : [])).map((n) => t.columns.findIndex((c) => c.name === n));
  const seen = new Set(); const rows = []; const removed = { totalRows: 0, blankKeys: 0, duplicates: 0 };
  for (const r of raw.rows) {
    if (drop.size && r.some((v) => typeof v === 'string' && drop.has(tidy(v).toLowerCase()))) { removed.totalRows++; continue; }
    const out = t.columns.map((c, i) => cleanValue(r[at[i]], c));
    if (keyAt >= 0 && out[keyAt] === null) { removed.blankKeys++; continue; }
    if (dedupe.length) { const k = JSON.stringify(dedupe.map((i) => out[i])); if (seen.has(k)) { removed.duplicates++; continue; } seen.add(k); }
    rows.push(out);
  }
  return { rows, removed };
}

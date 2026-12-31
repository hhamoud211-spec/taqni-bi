// The report plan: its shape, its checks, and the independent calculation of every measure.
import { z } from 'zod';
import { cleanTable, dateOf, iso, serialOf } from './clean.js';

const name = z.string().min(1).max(100).refine((s) => !/[\p{Cc}.]/u.test(s), 'names cannot contain dots or line breaks');
const ref = z.string().regex(/^[^.]+\.[^.]+$/, 'use Table.Column');
export const PlanSchema = z.object({
  title: z.string().min(1).max(80).describe('Report title shown on the page. Also names the folder.'),
  language: z.enum(['ar', 'en']).default('ar').describe('Page language. ar lays the page out right to left.'),
  currency: z.string().max(10).optional().describe('Shown beside money titles, for example ريال or SAR.'),
  note: z.string().max(120).optional().describe('Small line under the title, for example that the data is a sample.'),
  color: z.string().regex(/^#[0-9A-Fa-f]{6}$/).default('#0F6E84'),
  tables: z.array(z.object({
    sheet: z.string(), name, key: name.optional().describe('Column with one unique value per row. Needed on the "to" side of a relationship.'),
    dedupeBy: z.array(name).optional(), dropRowsWith: z.array(z.string()).optional().describe('Leave out rows containing one of these exact texts, such as Total.'),
    columns: z.array(z.object({
      source: z.string().describe('Column header exactly as in the file.'), name, type: z.enum(['text', 'whole', 'decimal', 'date']),
      dateOrder: z.enum(['dmy', 'mdy']).optional(), upper: z.boolean().optional(), blankAs: z.string().optional(), replace: z.record(z.string(), z.string()).optional(),
      abs: z.boolean().optional().describe('Turn negatives positive. Only after the user confirms they are mistakes.'), blankAbove: z.number().optional().describe('Blank numbers above this. Only after the user confirms.'),
    })).min(1),
  })).min(1).max(20),
  relationships: z.array(z.object({ from: ref, to: ref })).default([]).describe('Many side to one side.'),
  dates: z.array(ref).default([]).describe('Date columns to link to the built-in Date table, one per table. The first one sets the calendar.'),
  measures: z.array(z.object({
    name, label: z.string().optional().describe('Name shown on the page.'),
    kind: z.enum(['sum', 'sumproduct', 'average', 'count', 'distinctcount', 'difference', 'ratio', 'growth', 'dax']),
    columns: z.array(ref).optional().describe('sum, average, distinctcount: one. sumproduct: two or more; the first sets the table.'), table: name.optional().describe('For count.'),
    discount: z.object({ column: ref, as: z.enum(['fraction', 'percent', 'amount']) }).optional().describe('For sumproduct. Takes a discount off each row: fraction 0.1, percent 10, or an amount of money.'),
    of: z.array(name).optional().describe('Measure names. difference, ratio: two. growth: one.'), expression: z.string().max(5000).optional().describe('For dax only. Cannot be checked independently, so prefer the other kinds.'),
    format: z.enum(['money', 'money1', 'whole', 'decimal', 'percent', 'change']).default('whole'), description: z.string().min(1).max(500),
  })).min(1).max(60),
  page: z.object({
    title: z.string().max(60), cards: z.array(name).max(6).default([]),
    charts: z.array(z.object({ type: z.enum(['line', 'bar', 'column', 'donut']), category: ref.describe('Table.Column, or Date.Month, Date.Weekday, Date.Year.'), measures: z.array(name).min(1).max(3), title: z.string().max(100), top: z.number().int().min(3).max(20).optional() })).max(5).default([]),
  }),
});
export const DATE_COLUMNS = ['Date', 'Year', 'Month', 'Weekday'];

export function preparePlan(input, book) {
  const parsed = PlanSchema.safeParse(input);
  if (!parsed.success) throw new Error('The plan has problems:\n' + parsed.error.issues.map((i) => `- ${i.path.join('.')}: ${i.message}`).join('\n'));
  const p = parsed.data; const bad = [];
  const dup = (list, what) => { const s = new Set(); for (const x of list) { const k = x.toLowerCase(); if (s.has(k)) bad.push(`${what} "${x}" is used twice`); s.add(k); } };
  dup(p.tables.map((t) => t.name), 'Table name'); dup(p.measures.map((m) => m.name), 'Measure name');
  if (p.tables.some((t) => /^(date|datafile)$/i.test(t.name))) bad.push('"Date" and "DataFile" are reserved table names');
  const cols = new Map(), measures = new Map(p.measures.map((m) => [m.name, m])), allCols = new Set();
  for (const t of p.tables) {
    t.raw = book.tables.find((x) => x.sheet === t.sheet);
    if (!t.raw) { bad.push(`Sheet "${t.sheet}" is not in the file. Sheets: ${book.tables.map((x) => x.sheet).join(', ')}`); continue; }
    dup(t.columns.map((c) => c.name), `Column in ${t.name}`);
    for (const c of t.columns) { if (!t.raw.columns.includes(c.source)) bad.push(`Column "${c.source}" is not in sheet "${t.sheet}"`); cols.set(`${t.name}.${c.name}`, { table: t, col: c }); allCols.add(c.name.toLowerCase()); }
    for (const k of [t.key, ...(t.dedupeBy ?? [])].filter(Boolean)) if (!t.columns.some((c) => c.name === k)) bad.push(`"${k}" is not a column of ${t.name}`);
  }
  for (const m of p.measures) if (allCols.has(m.name.toLowerCase())) bad.push(`Measure "${m.name}" has the same name as a column. Rename the measure`);
  const need = (r) => { const c = cols.get(r); if (!c) bad.push(`"${r}" does not exist in the plan`); return c; };
  p.links = [];
  for (const r of p.relationships) {
    const a = need(r.from), b = need(r.to); if (!a || !b) continue;
    if (b.table.key !== b.col.name) bad.push(`${r.to} must be the key of ${b.table.name}`);
    if (a.col.type !== b.col.type) bad.push(`${r.from} and ${r.to} must have the same type`);
    if (!!a.col.upper !== !!b.col.upper) a.col.upper = b.col.upper = true;
    p.links.push({ from: a, to: b });
  }
  p.dateLinks = p.dates.map(need).filter(Boolean);
  for (const d of p.dateLinks) if (d.col.type !== 'date') bad.push(`${d.table.name}.${d.col.name} is not a date column`);
  // Exactly one route may lead from a table to another, or Power BI refuses the model.
  const paths = (t, seen = []) => seen.includes(t) ? (bad.push(`Relationships form a loop at ${t.name}`), []) : [...(p.dateLinks.filter((d) => d.table === t).map(() => 'Date')), ...p.links.filter((l) => l.from.table === t).flatMap((l) => [l.to.table.name, ...paths(l.to.table, [...seen, t])])];
  for (const t of p.tables) { const r = paths(t); for (const x of new Set(r)) if (r.filter((y) => y === x).length > 1) bad.push(`There is more than one route from ${t.name} to ${x}. Remove a relationship or a date link`); }
  p.lookup = (r) => cols.get(r);
  p.pathTo = (from, to) => { if (from === to) return []; for (const l of p.links.filter((l) => l.from.table === from)) { const r = p.pathTo(l.to.table, to); if (r) return [l, ...r]; } return null; };
  const arity = { sum: [1, 1], average: [1, 1], distinctcount: [1, 1], sumproduct: [2, 5] }, ofs = { difference: 2, ratio: 2, growth: 1 };
  for (const m of p.measures) {
    if (arity[m.kind]) {
      const list = m.columns ?? []; if (list.length < arity[m.kind][0] || list.length > arity[m.kind][1]) { bad.push(`Measure "${m.name}": wrong number of columns`); continue; }
      const found = list.map(need); if (found.some((x) => !x)) continue;
      if (m.kind !== 'distinctcount' && found.some((x) => !['whole', 'decimal'].includes(x.col.type))) bad.push(`Measure "${m.name}" needs number columns`);
      for (const x of found.slice(1)) if (!p.pathTo(found[0].table, x.table)) bad.push(`Measure "${m.name}": no relationship from ${found[0].table.name} to ${x.table.name}`);
      m.home = found[0].table.name;
      if (m.discount) { const d = need(m.discount.column); if (m.kind !== 'sumproduct') bad.push(`Measure "${m.name}": discount works with sumproduct only`); else if (d && (d.table !== found[0].table || !['whole', 'decimal'].includes(d.col.type))) bad.push(`Measure "${m.name}": the discount must be a number column of ${m.home}`); }
    } else if (m.kind === 'count') { if (!p.tables.some((t) => t.name === m.table)) bad.push(`Measure "${m.name}": table is missing`); m.home = m.table; }
    else if (ofs[m.kind]) {
      if ((m.of ?? []).length !== ofs[m.kind] || !m.of.every((x) => measures.has(x) && x !== m.name)) bad.push(`Measure "${m.name}": "of" must name ${ofs[m.kind]} other measure(s)`);
      if (m.kind === 'growth' && !p.dateLinks.length) bad.push(`Measure "${m.name}" needs a date link`);
    } else if (!m.expression?.trim()) bad.push(`Measure "${m.name}": expression is missing`);
  }
  const loop = (m, seen) => seen.includes(m.name) || (m.of ?? []).some((x) => measures.has(x) && loop(measures.get(x), [...seen, m.name]));
  for (const m of p.measures) if (loop(m, [])) bad.push(`Measure "${m.name}" depends on itself`);
  for (const n of [...p.page.cards, ...p.page.charts.flatMap((c) => c.measures)]) if (!measures.has(n)) bad.push(`The page uses a measure that does not exist: "${n}"`);
  for (const c of p.page.charts) { const [t, k] = c.category.split('.'); if (t === 'Date' ? !p.dateLinks.length || !DATE_COLUMNS.includes(k) : !cols.has(c.category)) bad.push(`The page uses a column that does not exist: "${c.category}"`); if (c.top && t === 'Date') delete c.top; }
  if (bad.length) throw new Error('The plan has problems:\n' + [...new Set(bad)].map((b) => '- ' + b).join('\n'));
  for (const m of p.measures) { m.home ??= p.tables[0].name; m.unit = p.currency && m.format.startsWith('money') ? ` (${p.currency})` : ''; }
  p.measureMap = measures;
  return p;
}

// Works out every measure straight from the file, without Power BI. One value per year plus the total.
export function calculate(p) {
  for (const t of p.tables) { Object.assign(t, { clean: cleanTable(t.raw, t) }); t.at = Object.fromEntries(t.columns.map((c, i) => [c.name, i])); }
  const index = new Map();
  for (const l of p.links) if (!index.has(l.to.table)) index.set(l.to.table, new Map(l.to.table.clean.rows.map((r) => [r[l.to.table.at[l.to.col.name]], r])));
  const follow = (row, path) => { for (const l of path) { if (!row) return null; row = index.get(l.to.table).get(row[l.from.table.at[l.from.col.name]]); } return row ?? null; };
  const getter = (table, target) => { const path = p.pathTo(table, target.table); const i = target.table.at[target.col.name]; return (row) => follow(row, path)?.[i] ?? null; };
  const dateGetter = (table) => { for (const d of p.dateLinks) if (p.pathTo(table, d.table)) return getter(table, d); return null; };
  let last = -Infinity; const first = p.dateLinks[0];
  if (first) for (const r of first.table.clean.rows) { const v = r[first.table.at[first.col.name]]; if (v !== null && v > last) last = v; }
  const years = new Set(); if (first) for (const r of first.table.clean.rows) { const v = r[first.table.at[first.col.name]]; if (v !== null) years.add(+iso(v).slice(0, 4)); }

  const memo = new Map();
  const base = (m, lo, hi) => {
    const key = `${m.name}|${lo}|${hi}`; if (memo.has(key)) return memo.get(key);
    const two = () => m.of.map((n) => base(p.measureMap.get(n), lo, hi)); let out = null;
    if (m.kind === 'difference') { const [a, b] = two(); out = a === null && b === null ? null : (a ?? 0) - (b ?? 0); }
    else if (m.kind === 'ratio') { const [a, b] = two(); out = a === null || !b ? null : a / b; }
    else if (m.kind === 'growth') {
      const x = p.measureMap.get(m.of[0]); if (lo === null) return undefined;
      const y = dateOf(lo).getUTCFullYear(); const end = dateOf(Math.min(hi, last)); let e = serialOf(y - 1, end.getUTCMonth() + 1, end.getUTCDate()) ?? serialOf(y - 1, 2, 28);
      if (dateOf(Math.min(hi, last) + 1).getUTCDate() === 1) e = serialOf(end.getUTCMonth() === 11 ? y : y - 1, (end.getUTCMonth() + 1) % 12 + 1, 1) - 1;
      const prev = base(x, serialOf(y - 1, 1, 1), e), now = base(x, lo, hi); out = prev ? ((now ?? 0) - prev) / prev : null;
    } else if (m.kind === 'dax') return undefined;
    else {
      const table = p.tables.find((t) => t.name === m.home); const gets = (m.columns ?? []).map((c) => getter(table, p.lookup(c))); const day = lo === null ? null : dateGetter(table);
      const off = m.discount && getter(table, p.lookup(m.discount.column));
      let sum = 0, n = 0; const set = new Set();
      for (const row of table.clean.rows) {
        if (day) { const d = day(row); if (d === null || d < lo || d > hi) continue; }
        if (m.kind === 'count') { n++; continue; }
        const v = gets.map((g) => g(row)); if (v.some((x) => x === null)) continue;
        n++; if (m.kind === 'distinctcount') set.add(typeof v[0] === 'string' ? v[0].toLowerCase() : v[0]); else {
          const gross = v.reduce((a, b) => a * b, 1), d = off ? off(row) ?? 0 : 0;
          sum += !off ? gross : m.discount.as === 'amount' ? gross - d : gross * (1 - (m.discount.as === 'percent' ? d / 100 : d));
        }
      }
      out = !n ? null : m.kind === 'count' ? n : m.kind === 'distinctcount' ? set.size : m.kind === 'average' ? sum / n : sum;
    }
    memo.set(key, out); return out;
  };
  const results = {};
  for (const m of p.measures) { results[m.name] = { all: base(m, null, null) }; for (const y of [...years].sort()) results[m.name][y] = base(m, serialOf(y, 1, 1), serialOf(y, 12, 31)); }
  return { results, years: [...years].sort(), lastDate: Number.isFinite(last) ? iso(last) : null, tables: p.tables.map((t) => ({ table: t.name, rowsInFile: t.raw.rows.length, rowsInReport: t.clean.rows.length, removed: t.clean.removed })) };
}

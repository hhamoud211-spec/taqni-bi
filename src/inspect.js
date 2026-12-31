// Looks at a workbook, reports data problems and proposes a report plan.
import { isDate, isError } from './read.js';
import { cleanValue, dateParts, iso, latinDigits, tidy, toDate, toNumber, TOTAL_ROW } from './clean.js';

const norm = (s) => s.toLowerCase().replace(/[^a-z0-9\u0621-\u064a]/g, '');
const WORDS = {
  amount: /(total|net|sales|revenue)?(amount|total|sales|revenue)|^net$|[اإ]جمالي|المبلغ|مبلغ|مبيعات|الصافي|القيمه|القيمة|[اإ]يراد/i,
  quantity: /qty|quantity|units|كمي[ةه]|العدد/i, price: /price|rate|سعر/i, cost: /cost|تكلف[ةه]/i,
  order: /order|invoice|receipt|طلب|فاتور[ةه]/i, target: /target|budget|goal|هدف|مستهدف|ميزاني[ةه]/i,
};
const PRIVATE = [
  ['phone', /phone|mobile|tel\b|جوال|هاتف/i, (s) => /^(\+?966|00966|0)?5\d{8}$/.test(latinDigits(s).replace(/[\s-]/g, ''))],
  ['email', /e-?mail|بريد|[اإ]يميل/i, (s) => /^\S+@\S+\.\S+$/.test(s)],
  ['national ID', /national.?id|iqama|هوي[ةه]|[اإ]قام[ةه]/i, null],
  ['bank account', /iban|account.?(no|number)|[آا]يبان|رقم الحساب/i, (s) => /^SA\d{22}$/i.test(s.replace(/\s/g, ''))],
  ['person name', /(customer|client|patient|employee|full|first|last).?name|اسم (العميل|الموظف|المريض|الزبون)/i, null],
];
const isId = (n) => /(^|[^a-z])(id|code|no|number|sku|key)$|[a-z](ID|Code|No)$|رقم|كود|رمز/i.test(n.trim());
const arabicFold = (s) => tidy(s).toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ـ/g, '').replace(/\s+/g, ' ');
const round = (n) => Math.round(n * 100) / 100;

function inspectColumn(name, values, csv) {
  const n = values.length; const c = { name }; const issues = [];
  const filled = values.filter((v) => v !== null && !isError(v));
  const errors = values.filter(isError).length;
  if (errors) issues.push({ problem: 'Excel error cells (such as #N/A)', count: errors, handling: 'treated as blank' });
  const strs = filled.filter((v) => typeof v === 'string');
  const nums = filled.filter((v) => typeof v === 'number').length; const dates = filled.filter(isDate).length;
  const datey = strs.filter((s) => { const p = dateParts(s); return p && /^[\d\u0660-\u0669]+[-/.][\d\u0660-\u0669]+[-/.][\d\u0660-\u0669]+([ T].*)?$/.test(tidy(s)); });
  const numericText = strs.filter((s) => /^[^\p{L}]*[\d٠-٩][^\p{L}]*(sar|sr|ر\.?س\.?|ريال|%)?$/iu.test(tidy(s)) && toNumber(s) !== null);
  const share = (k) => filled.length ? k / filled.length : 0;
  const leadingZero = strs.some((s) => /^0\d+$/.test(tidy(s)));

  if (!filled.length) { c.type = 'empty'; return { column: c, issues, stats: {} }; }
  if (dates && filled.filter(isDate).every((d) => d.serial < 1)) { c.type = 'time'; return { column: c, issues: [{ problem: 'time of day only', count: dates, handling: 'not used in this version' }], stats: {} }; }
  if (share(dates + datey.length) > 0.8) c.type = 'date';
  else if (/date|تاريخ/i.test(name) && nums && share(nums + datey.length) > 0.8 && filled.every((v) => typeof v !== 'number' || (v > 30000 && v < 60000))) c.type = 'date';
  else if (share(nums + numericText.length) > 0.8 && !(leadingZero || (isId(name) && strs.length > nums))) c.type = 'number';
  else c.type = 'text';

  if (c.type === 'date') {
    const parts = datey.map(dateParts).filter((p) => p[0] <= 999);
    const dmy = parts.some((p) => p[0] > 12), mdy = parts.some((p) => p[1] > 12);
    c.dateOrder = mdy && !dmy ? 'mdy' : 'dmy';
    if (dmy && mdy) issues.push({ problem: 'some text dates are day/month and others month/day', count: parts.length, ask: 'Which order is right? Dates that do not fit it become blank.' });
    else if (parts.length && !dmy && !mdy) issues.push({ problem: 'text dates that could be day/month or month/day', count: parts.length, ask: 'Read as day/month. Is that right?' });
    if (strs.length && (dates || nums)) issues.push({ problem: 'dates written as text beside real dates', count: strs.length, handling: 'converted to real dates' });
    const hijri = datey.filter((s) => { const y = Math.max(...dateParts(s)); return y > 1300 && y < 1500; }).length;
    if (hijri) issues.push({ problem: 'Hijri dates', count: hijri, ask: 'Hijri dates are not supported yet and become blank. Is there a Gregorian date column?' });
    const bad = filled.filter((v) => toDate(v, c.dateOrder) === null).length - hijri;
    if (bad > 0) issues.push({ problem: 'values that are not a date', count: bad, handling: 'become blank' });
  } else if (c.type === 'number') {
    const vals = filled.map(toNumber).filter((v) => v !== null);
    c.type = vals.every(Number.isInteger) ? 'whole' : 'decimal';
    if (strs.length && (!csv || filled.length > vals.length)) issues.push({ problem: 'numbers written as text', count: strs.length, handling: `converted to numbers${filled.length - vals.length ? `; ${filled.length - vals.length} could not be read and become blank` : ''}` });
    const s = [...vals].sort((a, b) => a - b); const q = (p) => s[Math.floor((s.length - 1) * p)];
    const neg = vals.filter((v) => v < 0).length;
    if (neg && neg / vals.length < 0.05) issues.push({ problem: 'negative values', count: neg, ask: 'Are these returns (keep them) or typing mistakes (set abs: true)?' });
    const fence = q(0.75) + 10 * Math.max(q(0.75) - q(0.25), Math.abs(q(0.5)) * 0.5);
    const far = vals.filter((v) => v > fence);
    if (!isId(name) && s.length > 30 && far.length && far.length / s.length < 0.005) issues.push({ problem: 'values far above the usual', count: far.length, examples: [...new Set(far)].slice(0, 3), usual: `${q(0.05)} to ${q(0.95)}`, ask: 'Real or mistakes? To blank them, set blankAbove to the largest believable value.' });
  } else {
    const spaced = strs.filter((s) => s !== tidy(s)).length;
    if (spaced) issues.push({ problem: 'extra spaces around the text', count: spaced, handling: 'removed' });
    const groups = new Map();
    for (const s of strs) { const t = tidy(s); if (!t) continue; const k = arabicFold(t); const g = groups.get(k) ?? new Map(); g.set(t, (g.get(t) ?? 0) + 1); groups.set(k, g); }
    const variants = [...groups.values()].filter((g) => g.size > 1);
    if (variants.length && groups.size <= 2000) {
      if (isId(name)) { c.upper = true; issues.push({ problem: 'same code written in different letter case', count: variants.length, handling: 'made upper case' }); }
      else {
        c.replace = {};
        for (const g of variants) { const [best, ...rest] = [...g].sort((a, b) => b[1] - a[1]).map((x) => x[0]); for (const r of rest) c.replace[r] = best; }
        issues.push({ problem: 'same value spelled in different ways', count: variants.length, examples: variants.slice(0, 5).map((g) => [...g.keys()]), handling: 'merged into the most common spelling' });
      }
    }
  }
  const blanks = n - filled.length - errors;
  const cleaned = values.map((v) => cleanValue(v, c));
  const distinct = new Set(cleaned.filter((v) => v !== null));
  if (blanks) {
    const fillIn = c.type === 'text' && distinct.size <= 50 && blanks < n / 2 && !isId(name);
    if (fillIn) c.blankAs = [...distinct].some((v) => /[\u0621-\u064a]/.test(v)) ? 'غير معروف' : 'Unknown';
    issues.push({ problem: 'blank cells', count: blanks, handling: fillIn ? `shown as "${c.blankAs}"` : 'kept blank, no guessing' });
  }
  const priv = PRIVATE.find(([, re, test]) => re.test(name) || (test && c.type !== 'date' && filled.length && filled.slice(0, 200).filter((v) => test(String(v))).length / Math.min(200, filled.length) > 0.8));
  const nn = cleaned.filter((v) => v !== null);
  const unique = distinct.size === nn.length && nn.length === n;
  const stats = { distinct: distinct.size, blanks };
  if (priv) { c.private = priv[0]; stats.examples = 'hidden'; }
  else if (c.type === 'text') { const f = new Map(); for (const v of nn) f.set(v, (f.get(v) ?? 0) + 1); stats.examples = [...f].sort((a, b) => b[1] - a[1]).slice(0, 6).map((x) => String(x[0]).slice(0, 60)); }
  else if (nn.length) { let lo = Infinity, hi = -Infinity, sum = 0; for (const v of nn) { if (v < lo) lo = v; if (v > hi) hi = v; sum += v; } stats.min = c.type === 'date' ? iso(lo) : lo; stats.max = c.type === 'date' ? iso(hi) : hi; if (c.type !== 'date' && !isId(name)) stats.average = round(sum / nn.length); }
  return { column: c, issues, stats, cleaned, distinct, unique, nearlyUnique: nn.length > 0 && distinct.size / n > 0.98 };
}

export function inspect(book) {
  const tables = book.tables.map((t) => {
    const totals = new Set(); let totalRows = 0; const body = [];
    for (const r of t.rows) { const hit = r.filter((v) => typeof v === 'string' && TOTAL_ROW.test(tidy(v))); if (hit.length) { totalRows++; hit.forEach((h) => totals.add(tidy(h))); } else body.push(r); }
    if (!body.length) body.push(...t.rows);
    const cols = t.columns.map((name, i) => inspectColumn(name, body.map((r) => r[i]), book.kind === 'csv'));
    const issues = cols.flatMap((c) => c.issues.map((x) => ({ column: c.column.name, ...x })));
    if (totalRows) issues.push({ problem: 'total rows inside the data', count: totalRows, handling: 'left out, or everything would be counted twice' });
    const seen = new Set(); let copies = 0;
    for (const r of body) { const k = JSON.stringify(r); if (seen.has(k)) copies++; else seen.add(k); }
    const idCol = cols.find((c) => c.column.type !== 'date' && isId(c.column.name) && c.nearlyUnique);
    if (copies) issues.push({ problem: 'fully repeated rows', count: copies, ...(idCol ? { handling: `one copy kept, matched by ${idCol.column.name}` } : { ask: 'There is no unique ID, so these may be real. Remove the copies?' }) });
    else if (idCol && !idCol.unique && idCol.distinct.size + idCol.stats.blanks < body.length) issues.push({ column: idCol.column.name, problem: 'repeated IDs on rows that differ', count: body.length - idCol.distinct.size - idCol.stats.blanks, ask: 'Keep the first row of each ID?' });
    return { raw: t, name: t.sheet.trim().slice(0, 60), cols, issues, idCol, copies, dropRowsWith: [...totals] };
  });
  return { tables, plan: suggestPlan(tables), };
}

function suggestPlan(tables) {
  const rel = [];
  for (const many of tables) for (const one of tables) {
    if (many === one) continue;
    const key = one.cols.find((k) => k.column.type !== 'date' && k.column.type !== 'decimal' && k.nearlyUnique && k.distinct.size > 1
      && many.cols.some((m) => match(m, k) && !(m.nearlyUnique && many.raw.rows.length <= one.raw.rows.length)));
    if (!key) continue;
    const m = many.cols.filter((x) => match(x, key)).sort((a, b) => (norm(b.column.name) === norm(key.column.name)) - (norm(a.column.name) === norm(key.column.name)))[0];
    if (rel.some((r) => r.one === many && r.many === one)) continue;
    rel.push({ many, m, one, key, orphans: [...m.distinct].filter((v) => !hasKey(key, v)).length });
  }
  for (const r of rel) {
    r.one.keyCol = r.key;
    const type = r.key.column.type === 'text' || r.m.column.type === 'text' ? 'text' : 'whole';
    for (const c of [r.key.column, r.m.column]) { c.type = type; if (type === 'text') c.upper = true; delete c.replace; delete c.blankAs; }
    if (r.orphans) r.many.issues.push({ column: r.m.column.name, problem: `codes not found in ${r.one.name}`, count: r.orphans, ask: 'These rows count in totals but have no details. Is a row missing from the list?' });
  }
  const parents = new Set(rel.map((r) => r.one));
  const facts = tables.filter((t) => !parents.has(t));
  const fact = [...(facts.length ? facts : tables)].sort((a, b) => b.raw.rows.length - a.raw.rows.length)[0];
  const planTables = tables.map((t) => {
    const key = t.keyCol?.column.name;
    return {
      sheet: t.raw.sheet, name: t.name === 'Date' ? 'Date list' : t.name, ...(key ? { key } : {}),
      ...(!key && t.idCol && !t.idCol.unique ? { dedupeBy: [t.idCol.column.name] } : {}),
      ...(t.dropRowsWith.length ? { dropRowsWith: t.dropRowsWith } : {}),
      columns: t.cols.filter((c) => !['empty', 'time'].includes(c.column.type) && (!c.column.private || c === t.keyCol)).map(({ column: c }) => {
        const { name, private: _p, ...rest } = c; if (rest.type !== 'date') delete rest.dateOrder;
        return { source: name, name: tidy(name).replace(/\s+/g, ' '), ...rest };
      }),
    };
  });
  const T = (t) => planTables[tables.indexOf(t)];
  const C = (t, c) => `${T(t).name}.${tidy(c.column.name).replace(/\s+/g, ' ')}`;
  const relationships = rel.map((r) => ({ from: C(r.many, r.m), to: C(r.one, r.key) }));
  const dates = []; const dated = new Set();
  const reaches = (t) => dated.has(t) || rel.some((r) => r.many === t && reaches(r.one));
  const reachedBy = (t) => rel.some((r) => r.one === t && (dated.has(r.many) || reachedBy(r.many)));
  for (const t of [fact, ...tables.filter((x) => x !== fact)]) {
    const d = t.cols.find((c) => c.column.type === 'date'); if (!d || reaches(t) || reachedBy(t)) continue;
    dated.add(t); dates.push(C(t, d));
  }

  const usable = (t, re, not) => t.cols.find((c) => ['whole', 'decimal'].includes(c.column.type) && !isId(c.column.name) && re.test(c.column.name) && !(not && not.test(c.column.name)));
  const near = (re, not) => { const own = usable(fact, re, not); if (own) return [fact, own]; for (const r of rel) if (r.many === fact) { const c = usable(r.one, re, not); if (c) return [r.one, c]; } return null; };
  const measures = []; const home = T(fact).name;
  const qty = usable(fact, WORDS.quantity), price = near(WORDS.price, WORDS.cost), cost = near(WORDS.cost);
  const amount = usable(fact, WORDS.amount, /cost|price|target|تكلف|سعر|هدف|ضريب|tax|vat|discount|خصم/i);
  let main;
  if (amount) main = { name: 'Total Sales', label: 'إجمالي المبيعات', kind: 'sum', columns: [C(fact, amount)], description: `Sum of ${amount.column.name}.` };
  else if (qty && price) main = { name: 'Total Sales', label: 'إجمالي المبيعات', kind: 'sumproduct', columns: [C(fact, qty), C(...price)], description: `${qty.column.name} times ${price[1].column.name}.` };
  else main = { name: 'Row Count', label: 'العدد', kind: 'count', table: home, description: `Number of rows in ${home}.` };
  const less = main.kind === 'sumproduct' && usable(fact, /discount|خصم/i);
  if (less) {
    const top = less.stats.max, as = top <= 1 ? 'fraction' : 'amount'; main.discount = { column: C(fact, less), as }; main.description += ` Less ${less.column.name}.`;
    fact.issues.push({ column: less.column.name, problem: 'the file has a discount column', count: less.distinct.size, handling: `taken off sales as ${as === 'fraction' ? 'a share of the price (0.1 is 10%)' : 'an amount of money for the whole row'}`, ask: 'Is that how the discount works?' });
  }
  main.format = main.kind === 'count' ? 'whole' : 'money'; measures.push(main);
  if (main.kind !== 'count' && cost && qty) {
    measures.push({ name: 'Total Cost', label: 'إجمالي التكلفة', kind: 'sumproduct', columns: [C(fact, qty), C(...cost)], format: 'money', description: `${qty.column.name} times ${cost[1].column.name}. Check that this cost is per unit.` },
      { name: 'Gross Profit', label: 'مجمل الربح', kind: 'difference', of: ['Total Sales', 'Total Cost'], format: 'money', description: 'Sales minus the cost above. Other costs, such as rent and salaries, are not included.' },
      { name: 'Margin %', label: 'هامش الربح', kind: 'ratio', of: ['Gross Profit', 'Total Sales'], format: 'percent', description: 'Gross profit as a share of sales.' });
  }
  const order = fact.cols.find((c) => WORDS.order.test(c.column.name) && isId(c.column.name) && c !== fact.keyCol && c.column.type !== 'date');
  if (order && main.kind !== 'count') measures.push({ name: 'Orders', label: 'عدد الطلبات', kind: 'distinctcount', columns: [C(fact, order)], format: 'whole', description: `Number of different ${order.column.name} values.` },
    { name: 'Average Order Value', label: 'متوسط الطلب', kind: 'ratio', of: ['Total Sales', 'Orders'], format: 'money1', description: 'Sales divided by orders.' });
  for (const t of tables) if (t !== fact && dated.has(t)) { const c = usable(t, WORDS.target); if (c) { measures.push({ name: 'Target', label: 'الهدف', kind: 'sum', columns: [C(t, c)], format: 'money', description: `Sum of ${c.column.name}.` }, { name: 'Target %', label: 'تحقيق الهدف', kind: 'ratio', of: [main.name, 'Target'], format: 'percent', description: 'Actual as a share of the target.' }); break; } }
  const factDate = dates.length && (dated.has(fact) || rel.some((r) => r.many === fact && dated.has(r.one)));
  if (factDate) { const d = fact.cols.find((c) => c.column.type === 'date'); if (d?.distinct && new Set([...d.distinct].map((s) => iso(s).slice(0, 4))).size > 1) measures.push({ name: 'Growth %', label: 'النمو عن السنة السابقة', kind: 'growth', of: [main.name], format: 'change', description: 'Change from the same period of the previous year.' }); }
  if (main.kind === 'count') for (const c of fact.cols.filter((c) => ['whole', 'decimal'].includes(c.column.type) && !isId(c.column.name)).slice(0, 3)) measures.push({ name: `Average ${tidy(c.column.name)}`, label: `متوسط ${tidy(c.column.name)}`, kind: 'average', columns: [C(fact, c)], format: 'money1', description: `Average of ${c.column.name}.` });

  const has = (n) => measures.some((m) => m.name === n);
  const charts = [];
  if (factDate) charts.push({ type: 'line', category: 'Date.Month', measures: [main.name, ...(has('Target') ? ['Target'] : [])], title: `${main.label} لكل شهر` });
  const cats = [fact, ...rel.filter((r) => r.many === fact).map((r) => r.one)].flatMap((t) => t.cols.filter((c) => c.column.type === 'text' && !c.column.private && c !== t.keyCol && !rel.some((r) => r.m === c) && c.distinct.size > 1 && c.distinct.size <= 200 && !(isId(c.column.name))).map((c) => [t, c]))
    .sort((a, b) => (a[1].distinct.size > 30) - (b[1].distinct.size > 30));
  for (const [t, c] of cats.slice(0, factDate ? 3 : 4)) charts.push({ type: 'bar', category: C(t, c), measures: [main.name], title: `${main.label} حسب ${tidy(c.column.name)}`, ...(c.distinct.size > 8 ? { top: 8 } : {}) });
  if (factDate && dated.has(fact) && charts.length < 5) charts.push({ type: 'column', category: 'Date.Weekday', measures: [main.name], title: `${main.label} حسب اليوم` });
  return { title: home, language: 'ar', tables: planTables, relationships, dates, measures, page: { title: home, cards: measures.filter((m) => !['Total Cost', 'Target'].includes(m.name)).slice(0, 6).map((m) => m.name), charts } };
}
const hasKey = (k, v) => k.distinct.has(v) || k.distinct.has(String(v)) || k.distinct.has(String(v).toUpperCase()) || (typeof v === 'string' && /^\d+$/.test(v) && k.distinct.has(+v));
function match(m, k) {
  if (!m.distinct?.size || !k.distinct?.size || ['date', 'decimal', 'time', 'empty'].includes(m.column.type)) return false;
  const a = norm(m.column.name), b = norm(k.column.name);
  const named = a === b || (Math.min(a.length, b.length) > 3 && (a.includes(b) || b.includes(a)));
  if (!named && !(m.column.type === 'text' && k.column.type === 'text' && m.distinct.size > 2)) return false;
  let hit = 0; for (const v of m.distinct) if (hasKey(k, v)) hit++;
  return hit / m.distinct.size >= (named ? 0.7 : 0.95);
}

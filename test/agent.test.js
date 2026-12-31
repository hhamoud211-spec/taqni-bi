import { test, before, after } from 'node:test'; import assert from 'node:assert/strict'; import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js'; import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { toDate, toNumber, iso } from '../src/clean.js'; import { readWorkbook } from '../src/read.js'; import { inspect } from '../src/inspect.js'; import { preparePlan, calculate } from '../src/plan.js'; import { tableQuery } from '../src/build.js';
const fx = (f) => path.resolve('test/fixtures', f); const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'taqni-')); let c;
const call = async (name, args = {}) => { const r = await c.callTool({ name, arguments: args }); const t = r.content[0].text; if (r.isError) throw new Error(t); return JSON.parse(t); };
before(async () => { c = new Client({ name: 't', version: '1' }); await c.connect(new StdioClientTransport({ command: process.execPath, args: [process.env.SERVER ?? 'src/index.js'], env: { ...process.env, TAQNI_OUTPUT: tmp, TAQNI_HOME: path.join(tmp, 'home') } })); });
after(async () => { await c.close(); fs.rmSync(tmp, { recursive: true, force: true }); });

test('reads Arabic digits, currencies and mixed dates', () => {
  assert.equal(toNumber('١٢٫٥ ريال'), 12.5); assert.equal(toNumber('1,200 ر.س'), 1200); assert.equal(toNumber('abc'), null);
  assert.equal(iso(toDate('١٥/٠٢/٢٠٢٥')), '2025-02-15'); assert.equal(iso(toDate('2025-02-15 10:00')), '2025-02-15'); assert.equal(iso(toDate('02/15/2025', 'mdy')), '2025-02-15');
  assert.equal(toDate('31/02/2025'), null); assert.equal(toDate('1447/05/01'), null);
});
test('finds the problems, hides personal data, skips the total row', async () => {
  const r = await call('inspect_file', { path: fx('arabic-shop.xlsx') }); const t = r.tables[0], all = JSON.stringify(r);
  assert.ok(t.problems.some((p) => p.problem.startsWith('total rows'))); assert.ok(t.problems.some((p) => p.problem.startsWith('same value spelled')));
  assert.ok(!/05\d{8}/.test(all)); assert.ok(!all.includes('عميل 1')); assert.ok(!r.suggested_plan.tables[0].columns.some((x) => /العميل/.test(x.source)));
});
test('builds from the suggested plan and never overwrites', async () => {
  const { suggested_plan: plan } = await call('inspect_file', { path: fx('arabic-shop.xlsx') });
  const a = await call('build_report', { path: fx('arabic-shop.xlsx'), plan }), b = await call('build_report', { path: fx('arabic-shop.xlsx'), plan });
  assert.notEqual(a.report, b.report); assert.equal(a.numbers_from_file['Total Sales'].all, 19502.5); assert.equal(a.rows[0].rowsInReport, 300); assert.ok(a.report.startsWith(tmp));
});
test('explains a wrong plan', async () => {
  const { suggested_plan: plan } = await call('inspect_file', { path: fx('tickets-1256.csv') });
  plan.measures[1].columns = ['tickets-1256.Nope']; plan.page.cards.push('Ghost');
  await assert.rejects(call('build_report', { path: fx('tickets-1256.csv'), plan }), /Nope[\s\S]*Ghost/);
});
test('discount and percent of discount give the same total', () => {
  const book = { kind: 'csv', delimiter: ',', codepage: 65001, tables: [{ sheet: 's', headerCells: ['q', 'p', 'd'], columns: ['q', 'p', 'd'], rows: [[2, 10, 10], [1, 5, null]] }] };
  const plan = (as) => ({ title: 't', tables: [{ sheet: 's', name: 's', columns: ['q', 'p', 'd'].map((x) => ({ source: x, name: x, type: 'decimal' })) }], measures: [{ name: 'M', kind: 'sumproduct', columns: ['s.q', 's.p'], discount: { column: 's.d', as }, description: 'x' }], page: { title: 't' } });
  assert.equal(calculate(preparePlan(plan('percent'), book)).results.M.all, 23); assert.equal(calculate(preparePlan(plan('amount'), book)).results.M.all, 15);
});
test('file text cannot break out of the Power Query code', () => {
  const evil = 'a"}), Web.Contents("http://x") #(lf)'; const book = { kind: 'csv', delimiter: ',', codepage: 65001, tables: [{ sheet: 's', headerCells: [evil], columns: [evil], rows: [['1']] }] };
  const p = preparePlan({ title: 't', tables: [{ sheet: 's', name: 's', columns: [{ source: evil, name: 'a', type: 'text' }] }], measures: [{ name: 'M', kind: 'count', table: 's', description: 'x' }], page: { title: 't' } }, book);
  const outside = tableQuery(p.tables[0], book).replace(/"(?:[^"]|"")*"/g, '""'); assert.ok(!outside.includes('Web.Contents'));
});
test('asks for the Microsoft terms before touching Power BI', async () => {
  const r = await call('describe_report'); assert.equal(r.needs, 'microsoft_terms');
  await assert.rejects(call('accept_microsoft_terms', { user_said_yes: false }));
});

test('growth formula avoids variable names Power BI rejects', () => {
  const src = fs.readFileSync(new URL('../src/build.js', import.meta.url), 'utf8');
  for (const [, v] of src.matchAll(/VAR (\w+) =/g)) assert.ok(!/^(before|after|date|day|month|year|last|first|rank|sum)$/i.test(v), v);
});

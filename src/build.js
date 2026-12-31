// Turns a prepared plan into Power BI project files (.pbip with TMDL and PBIR).
import fs from 'node:fs';
import path from 'node:path';
import { createHash } from 'node:crypto';

const Q = (s) => `'${s.replace(/'/g, "''")}'`;                       // TMDL and DAX table name
const DC = (t, c) => `${Q(t)}[${c.replace(/]/g, ']]')}]`;            // DAX column
const DM = (m) => `[${m.replace(/]/g, ']]')}]`;                      // DAX measure
const S = (s) => '"' + s.replace(/#\(/g, '#(#)(').replace(/"/g, '""').replace(/\r/g, '#(cr)').replace(/\n/g, '#(lf)').replace(/\t/g, '#(tab)') + '"'; // M text
const oneLine = (s) => s.replace(/\s+/g, ' ').trim();
const FORMAT = { money: '#,0', money1: '#,0.0', whole: '#,0', decimal: '#,0.00', percent: '0.0%', change: '+0.0%;-0.0%;0.0%' };
const M_TYPE = { text: 'type text', whole: 'Int64.Type', decimal: 'type number', date: 'type date' };
const T_TYPE = { text: 'string', whole: 'int64', decimal: 'double', date: 'dateTime' };

const HELPERS = `    Latin = (t as text) as text => List.Accumulate({0..9}, Text.Replace(t, Character.FromNumber(1643), "."), (s, i) => Text.Replace(s, Character.FromNumber(1632 + i), Text.From(i))),
    Tidy = (t as text) as text => Text.Trim(Text.Replace(Text.Remove(t, {Character.FromNumber(8206), Character.FromNumber(8207), Character.FromNumber(65279)}), Character.FromNumber(160), " ")),
    ToText = (v) => if v = null then null else let t = Tidy(if v is date or v is datetime then Date.ToText(Date.From(v), [Format="yyyy-MM-dd", Culture="en-US"]) else Text.From(v, "en-US")) in if t = "" then null else t,
    ToNumber = (v) => if v is number then v else if v is text then (try Number.FromText(Text.TrimEnd(Text.Select(Latin(v), {"0".."9", ".", "-"}), "."), "en-US") otherwise null) else null,
    ToDate = (v, monthFirst as logical) => if v is date or v is datetime then Date.From(v) else if v is number then (if v >= 3654 and v < 109575 then Date.From(Number.RoundDown(v)) else null) else if v is text then
        (try let
            p = List.Transform(List.FirstN(List.Select(Text.SplitAny(Latin(Tidy(v)), Text.Remove(Latin(Tidy(v)), {"0".."9"})), each _ <> ""), 3), each Number.FromText(_, "en-US")),
            o = if p{0} > 999 then p else if monthFirst then {p{2}, p{0}, p{1}} else {p{2}, p{1}, p{0}},
            y = if o{0} < 100 then o{0} + 2000 else o{0}
        in if y >= 1910 and y < 2200 then #date(y, o{1}, o{2}) else null otherwise null) else null,`;

function cleaner(c) {
  if (c.type === 'date') return `each ToDate(_, ${c.dateOrder === 'mdy'})`;
  if (c.type === 'text') {
    let x = 'ToText(_)';
    if (!c.upper && !c.replace && !c.blankAs) return `each ${x}`;
    const steps = [`a = ${x}`]; let v = 'a';
    if (c.upper) { steps.push(`b = if ${v} = null then null else Text.Upper(${v})`); v = 'b'; }
    if (c.replace && Object.keys(c.replace).length) { steps.push(`c = if ${v} = null then null else List.First(List.Select({${Object.entries(c.replace).map(([a, b]) => `{${S(a)}, ${S(b)}}`).join(', ')}}, (r) => r{0} = ${v}), {null, ${v}}){1}`); v = 'c'; }
    return `each let ${steps.join(', ')} in ${c.blankAs ? `if ${v} = null then ${S(c.blankAs)} else ${v}` : v}`;
  }
  const steps = ['a = ToNumber(_)']; let v = 'a';
  if (c.type === 'whole') { steps.push(`b = if ${v} = null then null else Number.RoundDown(${v} + 0.5)`); v = 'b'; }
  if (c.abs) { steps.push(`c = if ${v} = null then null else Number.Abs(${v})`); v = 'c'; }
  if (c.blankAbove !== undefined) { steps.push(`d = if ${v} = null or ${v} > ${c.blankAbove} then null else ${v}`); v = 'd'; }
  return `each let ${steps.join(', ')} in ${v}`;
}

export function tableQuery(t, book) {
  const src = t.columns.map((c) => S(c.source)).join(', ');
  const errors = t.columns.map((c) => `{${S(c.source)}, null}`).join(', ');
  const drop = t.dropRowsWith?.length ? t.dropRowsWith.map((x) => S(x.toLowerCase())).join(', ') : null;
  // Total rows can sit in a column the report does not use, so that check runs before columns are picked.
  let step = 'Headed'; const L = [];
  const add = (n, x) => { L.push(`    ${n} = ${x},`); step = n; };
  add('Source', book.kind === 'csv' ? `Csv.Document(File.Contents(DataFile), [Delimiter=${S(book.delimiter)}, Encoding=${book.codepage}, QuoteStyle=QuoteStyle.Csv])` : `Excel.Workbook(File.Contents(DataFile), null, true){[Item=${S(t.sheet)}, Kind="Sheet"]}[Data]`);
  add('Safe', 'Table.ReplaceErrorValues(Source, List.Transform(Table.ColumnNames(Source), each {_, null}))');
  add('FromHeader', `Table.Skip(Safe, each not List.ContainsAll(Record.FieldValues(_), {${t.raw.headerCells.map(S).join(', ')}}))`);
  add('Headed', 'Table.PromoteHeaders(FromHeader, [PromoteAllScalars=true])');
  add('Filled', 'Table.SelectRows(Headed, each List.NonNullCount(List.Transform(Record.FieldValues(_), each if _ = "" then null else _)) > 0)');
  if (drop) add('NoTotals', `Table.SelectRows(Filled, each not List.AnyTrue(List.Transform(Record.FieldValues(_), each _ is text and List.Contains({${drop}}, Text.Lower(Tidy(_))))))`);
  add('Picked', `Table.SelectColumns(${step}, {${src}})`);
  add('Clean', `Table.TransformColumns(Picked, {${t.columns.map((c) => `\n        {${S(c.source)}, ${cleaner(c)}, ${M_TYPE[c.type]}}`).join(',')}\n    })`);
  add('NoErrors', `Table.ReplaceErrorValues(Clean, {${errors}})`);
  add('Named', `Table.RenameColumns(NoErrors, {${t.columns.filter((c) => c.source !== c.name).map((c) => `{${S(c.source)}, ${S(c.name)}}`).join(', ')}})`);
  if (t.key) add('HasKey', `Table.SelectRows(Named, each Record.Field(_, ${S(t.key)}) <> null)`);
  const d = t.dedupeBy ?? (t.key ? [t.key] : []);
  if (d.length) add('NoRepeats', `Table.Distinct(Table.Buffer(${step}), {${d.map(S).join(', ')}})`);
  return `let\n${HELPERS}\n${L.join('\n').replace(/,$/, '')}\nin\n    ${step}`;
}

const AR = { months: ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'], days: ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'] };
const EN = { months: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], days: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'] };
export function dateQuery(p) {
  const d = p.dateLinks[0]; const w = p.language === 'ar' ? AR : EN;
  return `let
    Known = List.RemoveNulls(Table.Column(#${S(d.table.name)}, ${S(d.col.name)})),
    First = #date(Date.Year(List.Min(Known, DateTime.Date(DateTime.LocalNow()))), 1, 1),
    Last = #date(Date.Year(List.Max(Known, DateTime.Date(DateTime.LocalNow()))), 12, 31),
    Months = {${w.months.map(S).join(', ')}},
    Weekdays = {${w.days.map(S).join(', ')}},
    Days = Table.FromList(List.Dates(First, Duration.Days(Last - First) + 1, #duration(1, 0, 0, 0)), Splitter.SplitByNothing(), {"Date"}),
    Typed = Table.TransformColumnTypes(Days, {{"Date", type date}}),
    Year = Table.AddColumn(Typed, "Year", each Date.Year([Date]), Int64.Type),
    MonthNo = Table.AddColumn(Year, "MonthNo", each Date.Month([Date]), Int64.Type),
    Month = Table.AddColumn(MonthNo, "Month", each Months{[MonthNo] - 1}, type text),
    WeekdayNo = Table.AddColumn(Month, "WeekdayNo", each Date.DayOfWeek([Date], Day.Sunday) + 1, Int64.Type),
    Weekday = Table.AddColumn(WeekdayNo, "Weekday", each Weekdays{[WeekdayNo] - 1}, type text)
in
    Weekday`;
}

export function measureDax(m, p) {
  const col = (r) => { const x = p.lookup(r); return [x.table.name, x.col.name]; };
  const of = (i) => DM(m.of[i]);
  const off = (x) => { if (!x.discount) return ''; const c = DC(...col(x.discount.column)); return x.discount.as === 'amount' ? ` - ${c}` : ` * (1 - ${c}${x.discount.as === 'percent' ? ' / 100' : ''})`; };
  switch (m.kind) {
    case 'sum': return `SUM(${DC(...col(m.columns[0]))})`;
    case 'average': return `AVERAGE(${DC(...col(m.columns[0]))})`;
    case 'distinctcount': return `DISTINCTCOUNTNOBLANK(${DC(...col(m.columns[0]))})`;
    case 'count': return `COUNTROWS(${Q(m.table)})`;
    case 'sumproduct': return `SUMX(${Q(m.home)}, ${m.columns.map((r) => { const c = DC(...col(r)); return p.lookup(r).table.name === m.home ? c : `RELATED(${c})`; }).join(' * ')}${off(m)})`;
    case 'difference': return `${of(0)} - ${of(1)}`;
    case 'ratio': return `DIVIDE(${of(0)}, ${of(1)})`;
    case 'growth': {
      const d = p.dateLinks[0];
      return `VAR LastDataDay = CALCULATE(MAX(${DC(d.table.name, d.col.name)}), REMOVEFILTERS())
VAR LastYearValue = CALCULATE(${of(0)}, SAMEPERIODLASTYEAR(FILTER(VALUES('Date'[Date]), 'Date'[Date] <= LastDataDay)))
RETURN DIVIDE(${of(0)} - LastYearValue, LastYearValue)`;
    }
    default: return m.expression.replace(/\r/g, '').trim();
  }
}

function tableTmdl({ name, description, columns, query, measures = [], extra = '' }) {
  let o = `/// ${oneLine(description)}\ntable ${Q(name)}\n${extra}\n`;
  for (const m of measures) {
    o += `\t/// ${oneLine(m.description)}\n\tmeasure ${Q(m.name)} =\n${m.dax.split('\n').map((l) => `\t\t\t${l}`).join('\n')}\n\t\tformatString: ${FORMAT[m.format]}\n\n`;
  }
  for (const c of columns) o += `\tcolumn ${Q(c.name)}\n\t\tdataType: ${T_TYPE[c.type]}\n${c.key ? '\t\tisKey\n' : ''}${c.hidden ? '\t\tisHidden\n' : ''}${c.type === 'date' ? '\t\tformatString: yyyy-mm-dd\n' : c.type === 'whole' ? '\t\tformatString: 0\n' : ''}\t\tsummarizeBy: none\n${c.sortBy ? `\t\tsortByColumn: ${Q(c.sortBy)}\n` : ''}\t\tsourceColumn: ${/^[\w]+$/.test(c.name) ? c.name : `"${c.name.replace(/"/g, '""')}"`}\n\n`;
  return o + `\tpartition ${Q(name)} = m\n\t\tmode: import\n\t\tsource =\n${query.split('\n').map((l) => `\t\t\t\t${l}`).join('\n')}\n`;
}

const B = 'https://developer.microsoft.com/json-schemas/fabric/';
const uuid = (s) => { const h = createHash('sha1').update(s).digest('hex'); return `${h.slice(0, 8)}-${h.slice(8, 12)}-5${h.slice(13, 16)}-a${h.slice(17, 20)}-${h.slice(20, 32)}`; };

export function projectFiles(p, book, dataFile, N, calc) {
  const files = {}; const w = (f, x) => { files[f] = typeof x === 'string' ? x : JSON.stringify(x, null, 2); };
  w(`${N}.pbip`, { $schema: B + 'pbip/pbipProperties/1.0.0/schema.json', version: '1.0', artifacts: [{ report: { path: `${N}.Report` } }], settings: { enableAutoRecovery: true } });
  for (const type of ['Report', 'SemanticModel']) w(`${N}.${type}/.platform`, { $schema: B + 'gitIntegration/platformProperties/2.0.0/schema.json', metadata: { type, displayName: N }, config: { version: '2.0', logicalId: uuid(dataFile + N + type) } });
  const M = `${N}.SemanticModel/`, D = M + 'definition/';
  w(M + 'definition.pbism', { $schema: B + 'item/semanticModel/definitionProperties/1.0.0/schema.json', version: '4.2', settings: {} });
  w(D + 'database.tmdl', 'database\n\tcompatibilityLevel: 1600\n');
  const names = [...p.tables.map((t) => t.name), ...(p.dateLinks.length ? ['Date'] : [])];
  w(D + 'model.tmdl', `model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tdiscourageImplicitMeasures\n\tsourceQueryCulture: en-US\n\nannotation __PBI_TimeIntelligenceEnabled = 0\n\n${names.map((n) => `ref table ${Q(n)}`).join('\n')}\n`);
  w(D + 'expressions.tmdl', `/// Full path of the source file. Change it here if the file moves.\nexpression DataFile = ${S(dataFile)} meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n`);
  const linked = new Set(p.links.flatMap((l) => [l.from.col, l.to.col]));
  const links = [...p.links.map((l) => [l.from.table.name, l.from.col.name, l.to.table.name, l.to.col.name]), ...p.dateLinks.map((d) => [d.table.name, d.col.name, 'Date', 'Date'])];
  if (links.length) w(D + 'relationships.tmdl', links.map((l, i) => `relationship Link_${i + 1}\n\tfromColumn: ${Q(l[0])}.${Q(l[1])}\n\ttoColumn: ${Q(l[2])}.${Q(l[3])}\n`).join('\n'));
  p.tables.forEach((t, i) => w(`${D}tables/Table_${i + 1}.tmdl`, tableTmdl({
    name: t.name, description: `Cleaned from the sheet "${t.sheet}".`, query: tableQuery(t, book),
    columns: t.columns.map((c) => ({ ...c, key: c.name === t.key, hidden: linked.has(c) && c.name !== t.key })),
    measures: p.measures.filter((m) => m.home === t.name).map((m) => ({ ...m, dax: measureDax(m, p) })),
  })));
  if (p.dateLinks.length) w(D + 'tables/Date.tmdl', tableTmdl({ name: 'Date', description: 'Calendar covering every year in the data.', extra: '\tdataCategory: Time\n', query: dateQuery(p), columns: [{ name: 'Date', type: 'date', key: true }, { name: 'Year', type: 'whole' }, { name: 'MonthNo', type: 'whole', hidden: true }, { name: 'Month', type: 'text', sortBy: 'MonthNo' }, { name: 'WeekdayNo', type: 'whole', hidden: true }, { name: 'Weekday', type: 'text', sortBy: 'WeekdayNo' }] }));
  page(p, N, w, calc);
  return files;
}

// ---------- the report page
const lit = (v) => ({ expr: { Literal: { Value: v } } }), str = (v) => lit(`'${v.replace(/'/g, "''")}'`), T = lit('true'), F = lit('false');
const fill = (c) => ({ solid: { color: str(c) } }), ob = (o) => [{ properties: o }];
const INK = '#1F2A30', MUTED = '#5B6870', GREY = '#8A959B', PAGE = '#F5F7F8', EDGE = '#DDE3E6';

function page(p, N, w, calc) {
  const R = `${N}.Report/`, B2 = B + 'item/report/definition/', rtl = p.language === 'ar', id = 'main', theme = 'TaqniBI.json';
  w(R + 'definition.pbir', { $schema: B + 'item/report/definitionProperties/2.0.0/schema.json', version: '4.0', datasetReference: { byPath: { path: `../${N}.SemanticModel` } } });
  w(R + 'definition/version.json', { $schema: B2 + 'versionMetadata/1.0.0/schema.json', version: '2.0.0' });
  w(R + 'StaticResources/RegisteredResources/' + theme, { name: 'TaqniBI', dataColors: [p.color, GREY, '#C2571A', '#6A4C93', '#2E7D5B', '#B8860B'], background: '#FFFFFF', foreground: INK, tableAccent: p.color, textClasses: { label: { fontFace: 'Segoe UI', fontSize: 10, color: MUTED }, title: { fontFace: 'Segoe UI Semibold', fontSize: 12, color: INK }, callout: { fontFace: 'Segoe UI Semibold', fontSize: 22, color: INK } } });
  w(R + 'definition/report.json', { $schema: B2 + 'report/3.0.0/schema.json', themeCollection: { customTheme: { name: theme, reportVersionAtImport: { visual: '2.4.0', report: '3.0.0', page: '2.0.0' }, type: 'RegisteredResources' } }, resourcePackages: [{ name: 'RegisteredResources', type: 'RegisteredResources', items: [{ name: theme, path: theme, type: 'CustomTheme' }] }] });
  w(R + 'definition/pages/pages.json', { $schema: B2 + 'pagesMetadata/1.0.0/schema.json', pageOrder: [id], activePageName: id });
  w(R + `definition/pages/${id}/page.json`, { $schema: B2 + 'page/2.0.0/schema.json', name: id, displayName: p.page.title, displayOption: 'FitToPage', height: 720, width: 1280, objects: { background: ob({ color: fill(PAGE), transparency: lit('0D') }) } });

  let z = 0;
  const field = (k, e, n) => ({ [k]: { Expression: { SourceRef: { Entity: e } }, Property: n } });
  const proj = (k, e, n, label, active) => ({ field: field(k, e, n), queryRef: `${e}.${n}`, nativeQueryRef: n, ...(label ? { displayName: label } : {}), ...(active ? { active: true } : {}) });
  const M = (n, label) => proj('Measure', p.measureMap.get(n).home, n, label);
  const label = (n) => p.measureMap.get(n).label ?? n;
  const visual = (name, type, [x, y, width, height], { roles, objects, title, sort, frame = true, filters }) => {
    z++; if (rtl) x = 1280 - x - width; // Arabic pages mirror the layout
    const c = { title: title ? ob({ show: T, text: str(title), alignment: str(rtl ? 'right' : 'left'), fontSize: lit('12D'), fontColor: fill(INK), fontFamily: str('Segoe UI Semibold') }) : ob({ show: F }), background: frame ? ob({ show: T, color: fill('#FFFFFF'), transparency: lit('0D') }) : ob({ show: F }), ...(frame ? { border: ob({ show: T, color: fill(EDGE), radius: lit('8D') }) } : {}), visualHeader: ob({ show: F }) };
    w(R + `definition/pages/${id}/visuals/${name}/visual.json`, { $schema: B2 + 'visualContainer/2.4.0/schema.json', name, position: { x, y, z: z * 1000, width, height, tabOrder: z * 1000 }, visual: { visualType: type, ...(roles ? { query: { queryState: Object.fromEntries(Object.entries(roles).map(([r, projections]) => [r, { projections }])), ...(sort ? { sortDefinition: { sort: [{ field: sort[0], direction: sort[1] }], isDefaultSort: false } } : {}) } } : {}), ...(objects ? { objects } : {}), visualContainerObjects: c, drillFilterOtherVisuals: true }, ...(filters ? { filterConfig: { filters } } : {}) });
  };
  const run = (value, fontSize, color, fontWeight = 'normal') => ({ value, textStyle: { fontSize, color, fontWeight, fontFamily: 'Segoe UI' } });
  const align = { horizontalTextAlignment: rtl ? 'right' : 'left' };
  visual('title', 'textbox', [20, 12, 840, 70], { frame: false, objects: { general: ob({ paragraphs: [{ textRuns: [run(p.title, '20pt', INK, 'bold')], ...align }, ...(p.note ? [{ textRuns: [run(p.note, '10pt', MUTED)], ...align }] : [])] }) } });
  const years = calc.years;
  if (p.dateLinks.length && years.length > 1) {
    const latest = years.at(-1);
    visual('year', 'slicer', [1000, 16, 260, 60], { frame: false, roles: { Values: [proj('Column', 'Date', 'Year', null, true)] }, objects: { data: ob({ mode: str('Basic') }), header: ob({ show: F }), general: ob({ orientation: lit('1D'), filter: { filter: { Version: 2, From: [{ Name: 'd', Entity: 'Date', Type: 0 }], Where: [{ Condition: { In: { Expressions: [{ Column: { Expression: { SourceRef: { Source: 'd' } }, Property: 'Year' } }], Values: [[{ Literal: { Value: `${latest}L` } }]] } } }] } } }), selection: ob({ singleSelect: T }), items: ob({ textSize: lit('12D'), fontColor: fill(INK) }) } });
  }
  const cards = p.page.cards, gap = 8, cw = (1240 - gap * (cards.length - 1)) / (cards.length || 1);
  cards.forEach((n, i) => visual(`card${i + 1}`, 'card', [20 + i * (cw + gap), 92, cw, 92], { title: label(n) + p.measureMap.get(n).unit, roles: { Values: [M(n)] }, objects: { labels: ob({ fontSize: lit('22D'), color: fill(INK), labelDisplayUnits: lit(Math.abs(calc.results[n].all ?? 0) >= 1e8 ? '1000000D' : '1D') }), categoryLabels: ob({ show: F }) } }));

  const top = cards.length ? 194 : 92, full = 708 - top, half = (full - gap) / 2;
  const charts = [...p.page.charts].sort((a, b) => (b.type === 'line') - (a.type === 'line')), n = charts.length;
  const row = (count, y, h) => Array.from({ length: count }, (_, i) => { const cwid = (1240 - gap * (count - 1)) / count; return [20 + i * (cwid + gap), y, cwid, h]; });
  const wide = (y, h) => [[20, y, 824, h], [852, y, 408, h]];
  const slots = n <= 1 ? row(1, top, full) : n === 2 ? wide(top, full) : n === 3 ? [...row(1, top, half), ...row(2, top + half + gap, half)] : [...wide(top, half), ...row(n - 2, top + half + gap, half)];
  const axis = (show, extra = {}) => ob({ show: show ? T : F, showAxisTitle: F, labelColor: fill(MUTED), fontSize: lit('10D'), ...extra });
  charts.forEach((c, i) => {
    const [e, prop] = [c.category.slice(0, c.category.indexOf('.')), c.category.slice(c.category.indexOf('.') + 1)];
    const cat = proj('Column', e, prop, null, true), ys = c.measures.map((m) => M(m, label(m))), many = ys.length > 1;
    const natural = e === 'Date' || c.type === 'line' || p.lookup(c.category)?.col.type !== 'text';
    const sort = natural ? [field('Column', e, prop), 'Ascending'] : [field('Measure', p.measureMap.get(c.measures[0]).home, c.measures[0]), 'Descending'];
    const colors = c.measures.map((m, k) => ({ properties: { fill: fill([p.color, GREY, '#C2571A'][k]) }, ...(many ? { selector: { metadata: `${p.measureMap.get(m).home}.${m}` } } : {}) }));
    const pct = ['percent', 'change'].includes(p.measureMap.get(c.measures[0]).format);
    const size = Math.max(...c.measures.map((m) => Math.abs(calc.results[m].all ?? 0))), units = pct || size < 1e5 ? '1D' : size < 5e7 ? '1000D' : '1000000D';
    const legend = many ? ob({ show: T, position: str(rtl ? 'TopRight' : 'Top'), showTitle: F, labelColor: fill(MUTED) }) : ob({ show: F });
    const labels = ob({ show: T, color: fill(MUTED), fontSize: lit('10D'), labelDisplayUnits: lit(units), ...(pct ? {} : { labelPrecision: lit(units === '1D' ? '0L' : '1L') }) });
    let objects, type, roles = { Category: [cat], Y: ys };
    if (c.type === 'line') { type = 'lineChart'; objects = { categoryAxis: axis(true), valueAxis: axis(true, { gridlineShow: T, gridlineColor: fill('#E8EDEF'), labelDisplayUnits: lit(units) }), legend, dataPoint: colors, lineStyles: [{ properties: { strokeWidth: lit('2L'), showMarker: T, markerSize: lit('6D') } }, ...c.measures.slice(1).map((m) => ({ properties: { lineStyle: str('dashed'), showMarker: F }, selector: { metadata: `${p.measureMap.get(m).home}.${m}` } }))] }; }
    else if (c.type === 'donut') { type = 'donutChart'; objects = { legend: ob({ show: T, position: str('Bottom'), showTitle: F, labelColor: fill(MUTED) }), labels: ob({ show: T, labelStyle: str('Percent of total'), color: fill(MUTED), fontSize: lit('10D') }) }; }
    else { type = c.type === 'bar' ? 'clusteredBarChart' : 'clusteredColumnChart'; objects = { categoryAxis: axis(true), valueAxis: axis(false, { gridlineShow: F, start: lit('0D') }), legend, dataPoint: colors, labels }; }
    let filters;
    if (c.top) {
      const by = p.measureMap.get(c.measures[0]); const s = (a, k, x) => ({ [k]: { Expression: { SourceRef: { Source: a } }, Property: x } }); const same = by.home === e, b = same ? 'c' : 'm';
      filters = [{ name: `top${i + 1}`, field: field('Column', e, prop), type: 'TopN', filter: { Version: 2, From: [{ Name: 'subquery', Expression: { Subquery: { Query: { Version: 2, From: [{ Name: 'c', Entity: e, Type: 0 }, ...(same ? [] : [{ Name: 'm', Entity: by.home, Type: 0 }])], Select: [{ ...s('c', 'Column', prop), Name: 'field' }], OrderBy: [{ Direction: 2, Expression: s(b, 'Measure', by.name) }], Top: c.top } } }, Type: 2 }, { Name: 'c', Entity: e, Type: 0 }], Where: [{ Condition: { In: { Expressions: [s('c', 'Column', prop)], Table: { SourceRef: { Source: 'subquery' } } } } }] } }];
    }
    visual(`chart${i + 1}`, type, slots[i], { roles, objects, sort, title: c.title + p.measureMap.get(c.measures[0]).unit, filters });
  });
}

export function writeProject(p, book, dataFile, outRoot, calc) {
  const base = p.title.replace(/[<>:"/\\|?*\p{Cc}]/gu, ' ').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '').slice(0, 40) || 'Report';
  fs.mkdirSync(outRoot, { recursive: true });
  let N = base; for (let i = 2; fs.existsSync(path.join(outRoot, N)); i++) N = `${base} ${i}`; // never overwrites an earlier report
  const dir = path.join(outRoot, N);
  for (const [f, text] of Object.entries(projectFiles(p, book, dataFile, N, calc))) { const x = path.join(dir, f); fs.mkdirSync(path.dirname(x), { recursive: true }); fs.writeFileSync(x, text, 'utf8'); }
  return { name: N, dir, pbip: path.join(dir, `${N}.pbip`) };
}

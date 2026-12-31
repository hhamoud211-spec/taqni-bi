// Reads .xlsx/.xlsm and .csv files into plain rows, with no Excel needed.
// Cell values: string | number | boolean | null | {serial} for dates | {error}.
import fs from 'node:fs';
import path from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

export const isDate = (v) => v !== null && typeof v === 'object' && 'serial' in v;
export const isError = (v) => v !== null && typeof v === 'object' && 'error' in v;
const MAX_BYTES = 200 * 1024 * 1024;

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unescapeXml = (s) => s
  .replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (m, h, d, n) => h ? String.fromCodePoint(parseInt(h, 16)) : d ? String.fromCodePoint(+d) : ENT[n] ?? m)
  .replace(/_x([0-9A-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
const attr = (tag, name) => { const m = new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(tag); return m ? unescapeXml(m[1]) : null; };
const texts = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => unescapeXml(m[1])).join('');
const colIndex = (ref) => { let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65 || c > 90) break; n = n * 26 + c - 64; } return n - 1; };
// Some writers put a namespace prefix on every tag (<x:row>). Drop it.
const plain = (xml) => /<\w+:(worksheet|workbook|sst|styleSheet)\b/.test(xml.slice(0, 2000)) ? xml.replace(/<(\/?)\w+:/g, '<$1') : xml;

function dateStyles(xml) {
  const custom = {};
  for (const m of xml.matchAll(/<numFmt\s([^>]*)\/?>/g)) custom[attr(m[1], 'numFmtId')] = attr(m[1], 'formatCode') ?? '';
  const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
  return [...xfs.matchAll(/<xf\b([^>]*)/g)].map((m) => {
    const id = +(attr(m[1], 'numFmtId') ?? 0);
    if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true;
    const f = custom[id];
    return !!f && /[ymdh]/i.test(f.replace(/"[^"]*"|\\.|\[[^\]]*\]|_./g, '')) && !/General/i.test(f);
  });
}

function readXlsx(buf) {
  let zip;
  try { zip = unzipSync(new Uint8Array(buf), { filter: (f) => /^xl\/(workbook\.xml|styles\.xml|sharedStrings\.xml|_rels\/workbook\.xml\.rels|worksheets\/[^/]+\.xml)$/i.test(f.name) }); }
  catch { throw new Error('This file could not be opened as an Excel workbook. If it has a password, remove the password and try again.'); }
  const get = (name) => { const k = Object.keys(zip).find((x) => x.toLowerCase() === name.toLowerCase()); return k ? plain(strFromU8(zip[k])) : ''; };
  const wb = get('xl/workbook.xml');
  if (!wb) throw new Error('This file could not be opened as an Excel workbook. If it has a password, remove the password and try again.');
  const rels = Object.fromEntries([...get('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\s([^>]*)/g)].map((m) => [attr(m[1], 'Id'), attr(m[1], 'Target')]));
  const strings = [...get('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map((m) => texts(m[1] ?? ''));
  const styles = dateStyles(get('xl/styles.xml'));
  const shift = /date1904="(1|true)"/.test(wb) ? 1462 : 0;
  const sheets = [];
  for (const m of wb.matchAll(/<sheet\s([^>]*)/g)) {
    const target = rels[attr(m[1], 'r:id')] ?? '';
    if (!/worksheets\//.test(target)) continue;
    const xml = get('xl/' + target.replace(/^\/?(xl\/)?/, ''));
    const rows = [];
    for (const r of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const at = +(attr(r[1], 'r') ?? rows.length + 1) - 1;
      const row = [];
      for (const c of (r[2] ?? '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attr(c[1], 'r'); const i = ref ? colIndex(ref) : row.length;
        const t = attr(c[1], 't'); const raw = /<v[^>]*>([\s\S]*?)<\/v>/.exec(c[2] ?? '')?.[1];
        let v = null;
        if (t === 'inlineStr') v = texts(c[2] ?? '');
        else if (raw !== undefined) {
          if (t === 's') v = strings[+raw] ?? null;
          else if (t === 'str') v = unescapeXml(raw);
          else if (t === 'b') v = raw === '1';
          else if (t === 'e') v = { error: raw };
          else if (t === 'd') v = { serial: Date.parse(raw.slice(0, 10) + 'T00:00:00Z') / 864e5 + 25569 };
          else { const n = +raw; v = styles[+(attr(c[1], 's') ?? 0)] ? { serial: n + shift } : n; }
        }
        row[i] = v === '' ? null : v;
      }
      while (rows.length < at) rows.push([]);
      rows[at] = Array.from(row, (x) => x ?? null);
    }
    sheets.push({ sheet: attr(m[1], 'name'), hidden: /hidden/i.test(attr(m[1], 'state') ?? ''), rows });
  }
  return { kind: 'excel', sheets };
}

function readCsv(buf, file) {
  let text, codepage = 65001;
  if (buf[0] === 0xff && buf[1] === 0xfe) { text = new TextDecoder('utf-16le').decode(buf); codepage = 1200; }
  else try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { text = new TextDecoder('windows-1256').decode(buf); codepage = 1256; }
  text = text.replace(/^\ufeff/, '');
  const head = text.slice(0, 5000).split(/\r?\n/).slice(0, 5).join('\n');
  const delimiter = [',', ';', '\t', '|'].map((d) => [d, head.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cell = '', quoted = false;
  const endRow = () => { row.push(cell === '' ? null : cell); rows.push(row); row = []; cell = ''; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) { if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false; } else cell += ch; }
    else if (ch === '"' && cell === '') quoted = true;
    else if (ch === delimiter) { row.push(cell === '' ? null : cell); cell = ''; }
    else if (ch === '\n') endRow();
    else if (ch !== '\r') cell += ch;
  }
  if (cell !== '' || row.length) endRow();
  return { kind: 'csv', delimiter, codepage, sheets: [{ sheet: path.parse(file).name, hidden: false, rows }] };
}

export function readWorkbook(file) {
  if (!path.isAbsolute(file)) throw new Error('Give the full path of the file.');
  const ext = path.extname(file).toLowerCase();
  if (ext === '.xls' || ext === '.xlsb') throw new Error(`${ext} files are not supported. Open the file in Excel and save it as .xlsx, then try again.`);
  if (!['.xlsx', '.xlsm', '.csv'].includes(ext)) throw new Error('Only .xlsx, .xlsm and .csv files are supported.');
  let stat;
  try { stat = fs.statSync(file); } catch { throw new Error(`The file was not found: ${file}`); }
  if (stat.size > MAX_BYTES) throw new Error('The file is larger than 200 MB, which is more than this version can handle.');
  let buf;
  try { buf = fs.readFileSync(file); } catch (e) { throw new Error(e.code === 'EBUSY' || e.code === 'EPERM' ? 'The file is locked. Close it in Excel and try again.' : `The file could not be read (${e.code}).`); }
  const book = ext === '.csv' ? readCsv(buf, file) : readXlsx(buf);
  book.tables = book.sheets.filter((s) => !s.hidden).map(toTable).filter(Boolean);
  if (!book.tables.length) throw new Error('No table was found in this file. Each sheet needs one row of column names with data under it.');
  return book;
}

// Finds the header row, since real files often have a title above the table.
function toTable({ sheet, rows }) {
  const filled = (r) => (r ?? []).filter((v) => v !== null).length;
  const width = Math.max(0, ...rows.slice(0, 200).map(filled));
  if (width < 1) return null;
  const isHeader = (r) => { const v = (r ?? []).filter((x) => x !== null); return v.length >= Math.max(1, Math.ceil(width * 0.6)) && v.every((x) => typeof x === 'string' && x.trim()) && new Set(v).size >= v.length * 0.6; };
  let h = rows.slice(0, 30).findIndex(isHeader);
  if (h < 0) return null;
  const headerCells = [...new Set(rows[h].filter((v) => v !== null))];
  // Repeated headers get _1, _2, the same names Power Query gives them.
  const used = new Set();
  const columns = rows[h].map((name, index) => ({ name, index })).filter((c) => c.name !== null);
  for (const c of columns) { let n = c.name; for (let i = 1; used.has(n); i++) n = `${c.name}_${i}`; c.name = n; used.add(n); }
  const body = [];
  for (let i = h + 1; i < rows.length; i++) {
    const out = columns.map((c) => rows[i]?.[c.index] ?? null);
    if (out.some((v) => v !== null)) body.push(out);
  }
  if (!body.length) return null;
  return { sheet, headerRow: h + 1, headerCells, columns: columns.map((c) => c.name), rows: body };
}

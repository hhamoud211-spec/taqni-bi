// Talks to the open Power BI Desktop through Microsoft's own local server.
// That server is not shipped here, because its license does not allow it. It is downloaded
// from npm the first time, after the user accepts Microsoft's terms.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { spawn } from 'node:child_process';
import { gunzipSync } from 'node:zlib';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const VERSION = '1.0.2';
const HASH = {
  'win32-x64': '9yoJWWA0QUDdjLnVCxCUjM0GAskqBn2C0HkFl4Z6ghz1uwVd/UmFkMJs/VACHVszPBpd5+QJs0mzhxKTXZq2vQ==',
  'win32-arm64': 'SSQ/S1m0uEBzynmRUq3C716VqoM76dbs+B8pdfJCG9orl+xWMzFT6VGuRYhjPyVqefZ1cU5yhfVVMY8PN1Dztg==',
  'linux-x64': '8OLCxbaZGrzq7kIdslc65794/DBo+mAcoqJsphX+4Hdqb6W+WsmkczFtc+3pZP2S52SRh9/9vnp/oqLUsJy2cQ==', // tests only
};
export const TERMS_URL = 'https://github.com/microsoft/powerbi-modeling-mcp/blob/main/EULA.txt';
const platform = `${process.platform}-${process.arch}`;
const home = process.env.TAQNI_HOME || path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), '.local', 'share'), 'TaqniBI');
const termsFile = path.join(home, 'microsoft-terms-accepted.json');
const engineDir = path.join(home, `engine-${VERSION}-${platform}`);

export class NeedsTerms extends Error {}
export const termsAccepted = () => fs.existsSync(termsFile);
export function acceptTerms() { fs.mkdirSync(home, { recursive: true }); fs.writeFileSync(termsFile, JSON.stringify({ terms: TERMS_URL, version: VERSION, acceptedAt: new Date().toISOString() })); }

async function engine() {
  if (!termsAccepted()) throw new NeedsTerms('terms');
  const exe = path.join(engineDir, 'package', 'dist', process.platform === 'win32' ? 'powerbi-modeling-mcp.exe' : 'powerbi-modeling-mcp');
  if (fs.existsSync(exe)) return exe;
  if (!HASH[platform]) throw new Error('Power BI Desktop runs on Windows only, so this step needs a Windows computer.');
  const pkg = `powerbi-modeling-mcp-${platform}`;
  let data;
  try { const r = await fetch(`https://registry.npmjs.org/@microsoft/${pkg}/-/${pkg}-${VERSION}.tgz`); if (!r.ok) throw new Error(`HTTP ${r.status}`); data = Buffer.from(await r.arrayBuffer()); }
  catch (e) { throw new Error(`Microsoft's Power BI component could not be downloaded (${e.cause?.code ?? e.message}). Check the internet connection, or ask IT to allow registry.npmjs.org.`); }
  if (createHash('sha512').update(data).digest('base64') !== HASH[platform]) throw new Error('The downloaded Microsoft component does not match the expected file, so it was not used. Try again on another network.');
  const tmp = `${engineDir}.${process.pid}.tmp`; fs.rmSync(tmp, { recursive: true, force: true });
  const tar = gunzipSync(data);
  for (let at = 0; at + 512 <= tar.length && tar[at];) {
    const text = (a, b) => tar.toString('utf8', at + a, at + b).split('\0')[0];
    const size = parseInt(text(124, 136), 8) || 0, type = text(156, 157) || '0', file = path.resolve(tmp, text(345, 500), text(0, 100));
    if (type === '0' && file.startsWith(tmp + path.sep)) { fs.mkdirSync(path.dirname(file), { recursive: true }); fs.writeFileSync(file, tar.subarray(at + 512, at + 512 + size), { mode: 0o755 }); }
    at += 512 + Math.ceil(size / 512) * 512;
  }
  try { fs.renameSync(tmp, engineDir); } catch (e) { fs.rmSync(tmp, { recursive: true, force: true }); if (!fs.existsSync(exe)) throw e; }
  return exe;
}

let client = null, starting = null;
async function connectEngine() {
  if (client) return client;
  starting ??= (async () => {
    const command = await engine();
    const c = new Client({ name: 'taqni-bi', version: '0.1.0' });
    c.onclose = () => { client = null; };
    await c.connect(new StdioClientTransport({ command, args: ['--start', '--accepteula'], stderr: 'ignore' }));
    client = c;
  })().finally(() => { starting = null; });
  await starting; return client;
}
export async function call(tool, request, timeout = 600000) {
  const c = await connectEngine();
  const r = await c.callTool({ name: tool, arguments: { request } }, undefined, { timeout });
  const text = r.content.map((x) => x.text ?? '').join('\n');
  let json = null; try { json = JSON.parse(text); } catch { /* some replies are plain text */ }
  const failed = json?.results?.find((x) => x.message && /fail|error/i.test(x.message) && !x.data);
  if (r.isError || json?.error || json?.summary?.failureCount) throw new Error(`Power BI said: ${(failed?.message ?? json?.message ?? text).slice(0, 1200)}`);
  return json ?? { text };
}

export const openReports = async () => (await call('connection_operations', { operation: 'ListLocalInstances' })).data.filter((x) => x.parentProcessName === 'PBIDesktop').map((x) => ({ report: x.parentWindowTitle || 'Untitled', source: x.connectionString, started: x.startTime }));

export async function connect(report) {
  const open = await openReports();
  if (!open.length) throw new Error('No report is open in Power BI Desktop. Open one and try again.');
  const want = report?.trim().toLowerCase();
  const hits = want ? open.filter((x) => x.report.toLowerCase() === want) : open;
  if (!hits.length) throw new Error(`"${report}" is not open. Open reports: ${open.map((x) => x.report).join(', ')}`);
  if (hits.length > 1) throw new Error(want ? `"${report}" is open more than once. Close the extra window.` : `More than one report is open. Say which one: ${open.map((x) => x.report).join(', ')}`);
  const c = await call('connection_operations', { operation: 'Connect', connectionString: hits[0].source });
  return { name: hits[0].report, connectionName: c.data };
}

export async function query(connectionName, dax, maxRows = 200) {
  const r = await call('dax_query_operations', { operation: 'Execute', connectionName, query: dax, resultMode: 'Inline', maxRows });
  return { rows: r.data.rows, more: r.data.isTruncated };
}

export function openFile(file) {
  if (process.platform !== 'win32') throw new Error('Power BI Desktop runs on Windows only. Copy the report folder to a Windows computer and open the .pbip file there.');
  spawn(path.join(process.env.SystemRoot || 'C:\\Windows', 'explorer.exe'), [file], { detached: true, stdio: 'ignore' }).unref();
}
export const stop = async () => { await client?.close(); };

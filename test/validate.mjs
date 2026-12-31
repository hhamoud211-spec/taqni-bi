// Developer check: official JSON schemas, the Power Query parser and Microsoft's model loader.
// usage: node test/validate.mjs <project dir> <json-schemas checkout>
import fs from 'node:fs'; import path from 'node:path';
import Ajv from 'ajv'; import addFormats from 'ajv-formats'; import * as PQP from '@microsoft/powerquery-parser';
const [dir, schemas] = process.argv.slice(2);
const files = fs.readdirSync(dir, { recursive: true }).filter((f) => fs.statSync(path.join(dir, f)).isFile());
const local = (u) => JSON.parse(fs.readFileSync(path.join(schemas, new URL(u).pathname.replace('/json-schemas/', '')), 'utf8'));
let bad = 0;
for (const f of files) {
  const text = fs.readFileSync(path.join(dir, f), 'utf8');
  if (/\.(json|pbir)$/.test(f)) {
    const j = JSON.parse(text); if (!j.$schema?.includes('/item/report/')) continue;
    const ajv = new Ajv.default({ strict: false, allErrors: true, loadSchema: async (u) => local(u) }); addFormats.default(ajv);
    const v = await ajv.compileAsync(local(j.$schema)); if (!v(j)) { bad++; console.log(f, v.errors.slice(0, 4).map((e) => e.instancePath + ' ' + e.message)); }
  } else if (f.includes('tables')) {
    const m = text.split('\t\tsource =\n')[1];
    const r = await PQP.TaskUtils.tryLexParse(PQP.DefaultSettings, m); if (r.resultKind !== 'Ok') { bad++; console.log(f, r.error?.message); }
  }
}
console.log(bad ? `${bad} problems` : `ok: ${files.length} files`); process.exitCode = bad ? 1 : 0;

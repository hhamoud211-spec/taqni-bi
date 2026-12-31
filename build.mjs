import { build } from 'esbuild'; import fs from 'node:fs'; import { execFileSync } from 'node:child_process';
fs.rmSync('dist', { recursive: true, force: true }); fs.mkdirSync('dist/pack/server', { recursive: true });
await build({ entryPoints: ['src/index.js'], bundle: true, platform: 'node', target: 'node18', format: 'esm', outfile: 'dist/pack/server/index.mjs', legalComments: 'linked', banner: { js: "import { createRequire as __cr } from 'node:module'; const require = __cr(import.meta.url);" } });
for (const f of ['manifest.json', 'icon.png', 'LICENSE', 'THIRD-PARTY.txt']) fs.copyFileSync(f, `dist/pack/${f}`);
execFileSync('npx', ['mcpb', 'pack', 'dist/pack', 'dist/Taqni-BI.mcpb'], { stdio: 'inherit' });

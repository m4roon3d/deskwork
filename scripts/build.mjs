// Builds the site into dist/: app files with the names from brand.json filled in, the font, and the editor engines.
// ENGINES is the folder scripts/build-engines.sh wrote (draft/ and grid/); without it, stand-ins used by the tests go in.
import { cp, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { build } from 'esbuild';
const root = new URL('..', import.meta.url).pathname, dist = join(root, 'dist');
const engineInfo = JSON.parse(await readFile(join(root, 'engines.json')));
const values = { ...JSON.parse(await readFile(join(root, 'brand.json'))), wordVersion: engineInfo.draft.version, gridVersion: engineInfo.grid.version, build: process.env.GITHUB_SHA?.slice(0, 12) ?? String(Date.now()) };
await rm(dist, { recursive: true, force: true }); await cp(join(root, 'app'), dist, { recursive: true });
const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
for (const f of await readdir(dist)) {
  if (!/\.(html|webmanifest|js)$/.test(f)) continue;
  const text = await readFile(join(dist, f), 'utf8');
  await writeFile(join(dist, f), text.replace(/\{\{(\w+)\}\}/g, (_, k) => { if (!(k in values)) throw new Error(`${f}: no value for ${k}`); return f.endsWith('.html') ? esc(values[k]) : JSON.stringify(values[k]).slice(1, -1); }));
}
// The macro and query runners are each bundled into one file, the first with the VBA interpreter it needs.
await build({ entryPoints: ['macros', 'queries'].map((d) => join(root, `app/${d}/worker.js`)), outbase: join(root, 'app'), outdir: dist, bundle: true, format: 'esm', target: 'es2022', minify: true, allowOverwrite: true, legalComments: 'none', logLevel: 'warning' });
for (const f of ['macros/run', 'macros/excel', 'macros/cells', 'macros/constants', 'queries/run', 'queries/evaluate', 'queries/library', 'queries/values', 'queries/workbook']) await rm(join(dist, `${f}.js`));
await mkdir(join(dist, 'licences')); await cp(join(root, 'node_modules/vba-interpreter/LICENSE'), join(dist, 'licences/vba-interpreter.txt'));
const font = join(root, 'node_modules/@fontsource-variable/archivo');
await mkdir(join(dist, 'fonts')); await cp(join(font, 'files/archivo-latin-standard-normal.woff2'), join(dist, 'fonts/archivo.woff2')); await cp(join(font, 'LICENSE'), join(dist, 'fonts/LICENSE'));
// MODEL_DIR is the folder scripts/build-model.sh wrote; without it the tests' stand-in goes in.
await cp(process.env.MODEL_DIR ?? join(root, 'tests/app/bridge/model'), join(dist, 'model'), { recursive: true });
const engines = process.env.ENGINES ?? join(root, 'tests/app/mock-engines');
await cp(engines, join(dist, 'engines'), { recursive: true });
console.log(`Built ${values.suite} into dist/ with engines from ${engines}`);

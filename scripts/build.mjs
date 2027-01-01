// Builds the site into dist/: app files with the names from brand.json filled in, the font, and the editor engines.
// Engines come from the official release zips, unpacked in the folder given as ENGINES (draft/ and grid/).
import { cp, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
const root = new URL('..', import.meta.url).pathname, dist = join(root, 'dist');
const values = { ...JSON.parse(await readFile(join(root, 'brand.json'))), ...JSON.parse(await readFile(join(root, 'engines.json'))), build: process.env.GITHUB_SHA?.slice(0, 12) ?? String(Date.now()) };
await rm(dist, { recursive: true, force: true }); await cp(join(root, 'app'), dist, { recursive: true });
const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
for (const f of await readdir(dist)) {
  if (!/\.(html|webmanifest|js)$/.test(f)) continue;
  const text = await readFile(join(dist, f), 'utf8');
  await writeFile(join(dist, f), text.replace(/\{\{(\w+)\}\}/g, (_, k) => { if (!(k in values)) throw new Error(`${f}: no value for ${k}`); return f.endsWith('.html') ? esc(values[k]) : JSON.stringify(values[k]).slice(1, -1); }));
}
const font = join(root, 'node_modules/@fontsource-variable/archivo');
await mkdir(join(dist, 'fonts')); await cp(join(font, 'files/archivo-latin-standard-normal.woff2'), join(dist, 'fonts/archivo.woff2')); await cp(join(font, 'LICENSE'), join(dist, 'fonts/LICENSE'));
const engines = process.env.ENGINES ?? join(root, 'tests/app/mock-engines');
await cp(engines, join(dist, 'engines'), { recursive: true });
console.log(`Built ${values.suite} into dist/ with engines from ${engines}`);

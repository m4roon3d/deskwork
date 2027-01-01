// Checks queries of the kind Power Query's buttons write, against answers worked out by hand.
import assert from 'node:assert/strict'; import { readFileSync } from 'node:fs';
import { runQuery, toGrid } from '../../app/queries/run.js'; import { MError, textOf } from '../../app/queries/values.js'; import { cases, files, tables } from './cases.mjs';
let bad = 0;
for (const [name, m, want, members = []] of cases.filter(([c]) => !process.argv[2] || c.includes(process.argv[2]))) {
  let got; try { const v = await runQuery({ members: [...members, { name: 'Q', source: m }], name: 'Q', known: {}, locale: 'en-GB', ask: { names: async () => Object.keys(tables), table: async (n) => tables[n], file: async (p) => files[p.split(/[\\/]/).pop()] ?? readFileSync(new URL(p, import.meta.url)) } }); const g = toGrid(v); got = [g.headers, ...g.rows]; if (g.errors) got.push({ errors: g.errors }); }
  catch (e) { got = e instanceof MError ? `error: ${e.message}` : e.stack; }
  try { if (want instanceof RegExp) assert.match(String(got), want); else assert.deepEqual(got, want); console.log('PASS', `query: ${name}`); } catch { bad++; console.log('FAIL', `query: ${name}\n  got  ${JSON.stringify(got)}\n  want ${want instanceof RegExp ? want : JSON.stringify(want)}`); }
}
console.log(`${bad ? 'FAILED' : 'OK'}: ${cases.length - bad} of ${cases.length}`); process.exitCode = bad ? 1 : 0;

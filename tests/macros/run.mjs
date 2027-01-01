// Runs the macro cases. ENGINE is a program that speaks the editor's commands over stdio, one JSON request a line.
import { spawn } from 'node:child_process'; import { createInterface } from 'node:readline';
import { runMacro } from '../../app/macros/run.js'; import { cases, rows } from './cases.mjs';
const p = spawn(process.env.ENGINE), wait = new Map(); let n = 0, bad = 0;
createInterface({ input: p.stdout }).on('line', (l) => { const m = JSON.parse(l), w = wait.get(m.id); wait.delete(m.id); 'error' in m ? w[1](new Error(m.error)) : w[0](m.result); });
const rpc = (method, params = {}) => new Promise((ok, no) => { wait.set(++n, [ok, no]); p.stdin.write(JSON.stringify({ id: n, method, params }) + '\n'); }), exec = (command, params = {}) => rpc('engine.execute', { command, params });
for (const [name, vba, check] of cases.filter(([c]) => !process.argv[2] || c.includes(process.argv[2]))) {
  await exec('file.new'); await exec('sheet.rename', { name: 'Data' }); await exec('home.insertSheet', { name: 'Out' }); await exec('sheet.activate', { sheet: 'Data' }); await exec('range.setValues', { range: 'A1', values: rows });
  const before = (await rpc('document.inspect')).undo.length, said = [], project = typeof vba === 'string' ? { modules: [{ name: 'Module1', kind: 'standard', source: vba }] } : vba, from = n, t = performance.now();
  const page = { rpc, message: async (...a) => { said.push(`message:${a.join(':')}`); return 6; }, input: async () => 'Ramu', status: (s) => said.push(`status:${s}`), print: (s) => said.push(s), wait: async () => {}, saveSoon() {}, fileName: () => 'Book1.xlsm' };
  let result, good = false, why = '';
  try {
    result = await runMacro({ ...project, name: 'Module1.M', page, maxMillis: 30000 }); const calls = n - from;
    const one = async (cell, sheet = 'Data') => exec('cell.get', { cell, sheet }), d = () => rpc('document.inspect');
    good = await check({ at: async (c, s) => (await one(c, s)).value, text: async (c, s) => (await one(c, s)).text, formula: async (c, s) => (await one(c, s)).formula, style: async (c, s) => (await one(c, s)).style, sheets: async () => (await d()).sheets.map((s) => s.name), d, said, files: result.files, result, calls });
    const after = (await d()).undo.length; if (after - before > 1) { good = false; why = `${after - before} undo steps`; }
  } catch (e) { why = e.stack; }
  if (!good) bad++; console.log(good ? 'PASS' : 'FAIL', `macro: ${name}`, good ? `(${n - from} trips, ${Math.round(performance.now() - t)} ms)` : `| ${why} ${JSON.stringify(result?.error ?? result?.status)}`);
}
p.stdin.end(); console.log(`${bad ? 'FAILED' : 'OK'}: ${cases.length - bad} of ${cases.length}`); process.exitCode = bad ? 1 : 0;

// Saves macros, queries and a data model inside workbooks and reads them back. ENGINE runs them through Grid's own engine in between.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'; import { spawn } from 'node:child_process'; import { createInterface } from 'node:readline'; import assert from 'node:assert/strict';
import { compress, freshHead, isLocked, readModules, seal, unseal, writeProject } from '../../app/inside/vba.js';
import { NOTHING, modulesWith, putInside, readInside } from '../../app/inside/store.js';
import { editSection } from '../../app/inside/mashup.js';
import { Package, attr } from '../../app/inside/package.js';
import { decompress, openContainer, readMacros } from '../../app/macros/project.js';
import { readQueries } from '../../app/queries/mashup.js';
const here = new URL('.', import.meta.url).pathname, macroBook = readFileSync(here + '../macros/sample.xlsm'), queryBook = readFileSync(here + '../queries/sample.xlsx'), out = here + '../../work/inside/'; mkdirSync(out, { recursive: true });
const keep = (name, bytes) => { writeFileSync(out + name, new Uint8Array(bytes)); return bytes; };
const code = (name, body, kind = 'standard') => ({ name, kind, source: freshHead(name, kind) + body }), HI = 'Sub Hi()\r\n    Range("A1").Value = "hi"\r\nEnd Sub\r\n';
const books = async (b) => { const p = new Package(b), t = await p.text('[Content_Types].xml'); return { p, book: await p.text('xl/workbook.xml'), types: t, type: attr([...t.matchAll(/<Override\b[^>]*>/g)].map((m) => m[0]).find((o) => attr(o, 'PartName') === '/xl/workbook.xml') ?? '', 'ContentType') }; };
/** Every part must have a type, and everything pointed to must be there. */
async function sound(b) {
  const { p, types } = await books(b), names = new Set(p.names), over = new Set([...types.matchAll(/PartName="\/([^"]+)"/g)].map((m) => m[1])), ext = new Set([...types.matchAll(/Extension="([^"]+)"/g)].map((m) => m[1].toLowerCase()));
  assert.equal(names.size, p.names.length); for (const o of over) assert.ok(names.has(o), `a type for ${o}, which isn't there`);
  for (const n of names) { if (n !== '[Content_Types].xml') assert.ok(over.has(n) || ext.has(n.split('.').pop().toLowerCase()), `no type for ${n}`); if (!n.endsWith('.rels')) continue; const dir = n.replace(/_rels\/[^/]+$/, ''), ids = new Set();
    for (const [r] of (await p.text(n)).matchAll(/<Relationship\b[^>]*>/g)) { assert.ok(!ids.has(attr(r, 'Id')), `two links called ${attr(r, 'Id')}`); ids.add(attr(r, 'Id')); if (attr(r, 'TargetMode') === 'External') continue; const t = attr(r, 'Target'), path = t.startsWith('/') ? t.slice(1) : new URL(t, `http://x/${dir}`).pathname.slice(1); assert.ok(names.has(path), `${n} points to ${path}`); } }
}
let engine = null;
if (process.env.ENGINE) { const e = spawn(process.env.ENGINE), wait = []; createInterface({ input: e.stdout }).on('line', (l) => wait.shift()(JSON.parse(l))); const rpc = (method, params = {}) => new Promise((ok, no) => { wait.push((r) => ('error' in r ? no(new Error(r.error)) : ok(r.result))); e.stdin.write(JSON.stringify({ id: 1, method, params }) + '\n'); }); engine = { run: (command, params = {}) => rpc('engine.execute', { command, params }), stop: () => e.stdin.end() }; }
/** Opens a file in Grid's engine, changes it, and gives what Save gives: always a plain .xlsx. */
const edit = async (name, bytes, change = async () => {}) => { if (!engine) return bytes; await engine.run('file.open', { name, base64: Buffer.from(bytes).toString('base64') }); await change(engine.run); const r = await engine.run('file.saveBytes', { format: 'xlsx' }); await engine.run('file.close', { document: true, force: true }); return Uint8Array.from(Buffer.from(r.base64, 'base64')); };

const tests = {
  async 'VBA compression gives back what went in'() {
    for (const s of ['', 'a', 'For i = 1 To 10\r\n'.repeat(900), 'x'.repeat(4096), 'y'.repeat(4097)].map((t) => new TextEncoder().encode(t))) assert.deepEqual(decompress(compress(s)), s);
    for (const n of [4096, 5000, 12288]) { const s = Uint8Array.from({ length: n }, (_, i) => (i * 7919 ^ i * i) >> 3 & 255); assert.deepEqual(decompress(compress(s)).subarray(0, n), s); }
  },
  async 'protection settings are written as Excel writes them'() {
    const text = new TextDecoder().decode(openContainer(await new Package(macroBook).get('xl/vbaProject.bin')).PROJECT), of = (k) => new RegExp(`${k}="(.*?)"`).exec(text)[1]; assert.deepEqual([unseal(of('CMG')), unseal(of('DPB')), unseal(of('GC'))], [[0, 0, 0, 0], [0], [255]]);
    for (let s = 0; s < 256; s++) assert.deepEqual(unseal(seal([1, 2, 255], '{A}', s)), [1, 2, 255]);
  },
  async 'a macro workbook keeps its macros and the sheets\' code names'() {
    const inside = await readInside(macroBook); assert.deepEqual([...inside.codes], [['1', 'Sheet1'], ['2', 'Sheet2']]); assert.equal(inside.book, 'ThisWorkbook');
    const plainBook = await edit('sample.xlsm', macroBook, async (run) => { await run('home.renameSheet', { sheet: 'Data', name: 'Orders' }).catch(() => run('sheet.rename', { sheet: 'Data', name: 'Orders' })); await run('home.insertSheet', { name: 'New', before: 0 }); }), r = await putInside(plainBook, inside); await sound(r.bytes); keep('kept.xlsm', r.bytes);
    const { book, type, p } = await books(r.bytes); assert.match(type, /macroEnabled/); assert.match(book, /codeName="ThisWorkbook"/); assert.match(await p.text('xl/_rels/workbook.xml.rels'), /Type="http:\/\/schemas\.microsoft\.com\/office\/2006\/relationships\/vbaProject"/, 'Office uses its own address for this link'); assert.deepEqual(await p.get('xl/vbaProject.bin'), inside.project, 'an unchanged project stays byte for byte');
    const names = (await readMacros(r.bytes)).codeNames; if (engine) assert.deepEqual(names, { Sheet1: 'Orders', Sheet2: 'Out' }); assert.deepEqual([...r.inside.codes], [...inside.codes]);
  },
  async 'a module is changed, one added and one removed'() {
    const inside = await readInside(macroBook), was = readModules(inside.project).find((m) => m.name === 'Module1'), base = await edit('sample.xlsm', macroBook);
    const r = await putInside(base, inside, { macros: { set: [{ ...was, source: was.source + '\nSub More()\n    MsgBox "Grüße"\nEnd Sub\n' }, code('Tools', HI), code('Basket', 'Public Count As Long\r\n', 'class')], gone: [] } }); await sound(r.bytes); keep('changed.xlsm', r.bytes);
    const { modules, codeNames } = await readMacros(r.bytes), get = (n) => modules.find((m) => m.name === n); assert.match(get('Module1').source, /say_hello[^]*Sub More\(\)\r\n {4}MsgBox "Grüße"\r\n/); assert.equal(get('Tools').kind, 'standard'); assert.equal(get('Basket').kind, 'class'); assert.deepEqual(codeNames, { Sheet1: 'Data', Sheet2: 'Out' }); assert.equal(modules.length, 7);
    const s = openContainer(await (await books(r.bytes)).p.get('xl/vbaProject.bin')); assert.ok(!Object.keys(s).some((k) => /__SRP_/.test(k)), 'old compiled code is gone'); assert.deepEqual([...s['VBA/_VBA_PROJECT']], [0xcc, 0x61, 0xff, 0xff, 0, 0, 0]);
    const again = await putInside(base, r.inside, { macros: { set: [], gone: ['Module1'] } }); assert.deepEqual((await readMacros(again.bytes)).modules.map((m) => m.name).sort(), ['Basket', 'Sheet1', 'Sheet2', 'ThisWorkbook', 'ThisWorkbook1', 'Tools']);
  },
  async 'macros written in a plain workbook'() {
    const base = await edit('sample.xlsx', queryBook), r = await putInside(base, await readInside(queryBook), { macros: { set: [code('Module1', HI)], gone: [] } }); await sound(r.bytes); keep('fresh.xlsm', r.bytes);
    const { modules, codeNames } = await readMacros(r.bytes), { book, type } = await books(r.bytes); assert.deepEqual(modules.map((m) => [m.name, m.kind]), [['ThisWorkbook', 'document'], ['Sheet1', 'document'], ['Sheet2', 'document'], ['Module1', 'standard']]); assert.deepEqual(codeNames, { Sheet1: 'Sales', Sheet2: 'Summary' }); assert.match(type, /macroEnabled/); assert.match(book, /<workbookPr\b[^>]*codeName="ThisWorkbook"/);
    // The next save starts from a plain workbook again, because the engine never saw the macros.
    const next = await putInside(base, r.inside); assert.equal((await readMacros(next.bytes)).modules.length, 4); const without = await putInside(next.bytes, next.inside, {}, { macros: false }); await sound(without.bytes); assert.doesNotMatch((await books(without.bytes)).type, /macro/); assert.equal((await readMacros(without.bytes)).modules.length, 0);
  },
  async 'a deleted sheet takes its code with it'() {
    if (!engine) return; const first = await putInside(await edit('sample.xlsx', queryBook), NOTHING, { macros: { set: [code('Module1', HI)], gone: [] } }), base = await edit('sample.xlsm', new Uint8Array(first.bytes), (run) => run('home.deleteSheet', { sheet: 'Summary' }));
    const r = await putInside(base, first.inside, { macros: { set: [code('Module2', HI)], gone: [] } }); await sound(r.bytes); const { modules, codeNames } = await readMacros(r.bytes); assert.deepEqual(codeNames, { Sheet1: 'Sales' }); assert.ok(!modules.some((m) => m.name === 'Sheet2'));
  },
  async 'a locked project isn\'t changed'() {
    const s = openContainer((await readInside(macroBook)).project), t = new TextDecoder().decode(s.PROJECT), id = /ID="(.*?)"/.exec(t)[1]; assert.equal(isLocked(s), false); assert.equal(isLocked({ ...s, PROJECT: new TextEncoder().encode(t.replace(/DPB="[^"]*"/, `DPB="${seal(new Array(29).fill(7), id)}"`)) }), true);
    await assert.rejects(putInside(macroBook, { ...await readInside(macroBook), locked: true }, { macros: { set: [code('M', HI)], gone: [] } }), /locked with a password/); await putInside(macroBook, { ...await readInside(macroBook), locked: true });
  },
  async 'macros from an old .xls come along, without the code behind sheets'() {
    const loose = readModules((await readInside(macroBook)).project), inside = await readInside((await readInside(macroBook)).project); assert.equal(inside.loose.length, loose.length); const r = await putInside(await edit('sample.xlsx', queryBook), inside); assert.deepEqual((await readMacros(r.bytes)).modules.filter((m) => m.kind === 'standard').map((m) => m.name), ['Module1']);
  },
  'query code is changed in place'() {
    const text = 'section Section1;\r\n\r\n// Keep me\r\n[ Description = "First" ]\r\nshared A = 1;\r\n\r\nshared #"B c" = let\r\n\r\n\r\n    x = "a\r\n\r\n\r\nb"\r\nin\r\n    x;\r\n\r\nshared C = A + 1;';
    assert.equal(editSection(text, { set: [{ name: 'A', source: ' 2 ' }] }), text.replace('shared A = 1', 'shared A = 2') + '\r\n'); assert.equal(editSection(text, { gone: ['A'] }), text.replace('[ Description = "First" ]\r\nshared A = 1;\r\n\r\n', '') + '\r\n');
    assert.equal(editSection(text, { renamed: { 'B c': 'each' }, set: [] }), text.replace('#"B c"', '#"each"') + '\r\n');
    assert.match(editSection(text, { set: [{ name: 'New one', source: 'C * 2' }, { name: 'each', source: '3' }] }), /shared C = A \+ 1;\r\n\r\nshared #"New one" = C \* 2;\r\n\r\nshared #"each" = 3;\r\n$/);
  },
  async 'queries are changed, added, renamed and removed'() {
    const inside = await readInside(queryBook), base = await edit('sample.xlsx', queryBook), list = await readQueries(queryBook), sales = list.find((q) => q.name === 'SalesClean');
    const r = await putInside(base, inside, { queries: { set: [{ name: 'Sales tidy', source: sales.source }, { name: 'Rates & more', source: 'let\n    Source = #table({"Lane"}, {{"ಕನ್ನಡ"}})\nin\n    Source' }], gone: [], renamed: { SalesClean: 'Sales tidy' } }, tables: { 'Rates & more': 'Rates' } }); await sound(r.bytes); keep('queries.xlsx', r.bytes);
    const now = await readQueries(r.bytes); assert.deepEqual(now.map((q) => q.name), ['Sales tidy', 'Rates & more']); assert.equal(now[0].source, sales.source); assert.match(now[1].source, /ಕನ್ನಡ/); assert.match(await (await books(r.bytes)).p.text('xl/connections.xml'), /name="Query - Sales tidy"[^]*Location=Sales tidy;[^]*\[Sales tidy\]/); assert.deepEqual(r.inside.own.tables, { 'Rates & more': 'Rates' });
    // The engine still holds the queries as they were opened, so the next save must put the changes back.
    const next = await putInside(base, r.inside, { queries: { set: [], gone: ['Rates & more'] }, tables: {} }); assert.deepEqual((await readQueries(next.bytes)).map((q) => q.name), ['Sales tidy']); assert.match(await (await books(next.bytes)).p.text('xl/connections.xml'), /Location=Sales tidy;/); await sound(next.bytes);
  },
  async 'a query with a mistake in it is left out, and said so'() {
    const r = await putInside(await edit('sample.xlsx', queryBook), await readInside(queryBook), { queries: { set: [{ name: 'Bad', source: 'let\n    a = 1\n    b = 2\nin b' }, { name: 'Good', source: '1' }], gone: [] } }); assert.deepEqual(r.skipped.map((s) => s.name), ['Bad']); assert.ok((await readQueries(r.bytes)).some((q) => q.name === 'Good'));
  },
  async 'queries in a workbook that had none'() {
    const bare = new Package(macroBook), r = await putInside(await bare.bytes(), NOTHING, { queries: { set: [{ name: 'Query1', source: '#table({"A"}, {{1}})' }], gone: [] } }, { macros: false }); await sound(r.bytes); keep('first-query.xlsx', r.bytes); assert.deepEqual((await readQueries(r.bytes)).map((q) => q.name), ['Query1']);
  },
  async 'the data model travels with the file'() {
    const model = { tables: [{ name: 'tblSales', from: 'sheet' }], relationships: [], measures: [{ name: 'Total <"&\n>', formula: 'SUM(tblSales[Qty])', table: 'tblSales' }], pivots: [{ name: 'P', rows: [], columns: [], values: [], filters: [{ field: 'f', allowed: [null, 'ಬೆಂಗಳೂರು', 1.5] }] }] };
    const r = await putInside(await edit('sample.xlsx', queryBook), await readInside(queryBook), { model }); await sound(r.bytes); keep('model.xlsx', r.bytes); assert.deepEqual(r.inside.own.model, model);
    const through = await edit('sample.xlsx', new Uint8Array(r.bytes)), next = await putInside(through, await readInside(r.bytes)); await sound(next.bytes); assert.deepEqual(next.inside.own.model, model); assert.equal((await (await books(next.bytes)).p.customParts()).filter((c) => c.text.includes('deskwork')).length, 1);
  },
  async 'a workbook with none of this is left alone'() { const r = await putInside(queryBook, await readInside(queryBook)); const a = new Package(queryBook), b = new Package(r.bytes); assert.deepEqual(a.names, b.names); for (const n of a.names) assert.deepEqual(await a.get(n), await b.get(n), n); },
};
let bad = 0; for (const [name, t] of Object.entries(tests)) try { await t(); console.log('PASS inside:', name); } catch (e) { bad++; console.log('FAIL inside:', name, '\n', e.stack.split('\n').slice(0, 14).join('\n')); }
engine?.stop(); process.exitCode = bad ? 1 : 0; console.log(`${Object.keys(tests).length - bad} of ${Object.keys(tests).length} saving tests pass`);

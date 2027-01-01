// Runs the built site in Chrome with a stand-in for Gemini. Works with the stand-in editors or the real ones (ENGINES).
import { chromium } from 'playwright-core';
import { createServer } from 'node:http';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { extname, join, normalize } from 'node:path';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { createInterface } from 'node:readline';
import { runMacro } from '../../app/macros/run.js';
import { cases, rows } from '../macros/cases.mjs';
import { dates, flat, sales, tables as star } from '../model/star.mjs';
const root = new URL('../..', import.meta.url).pathname, dist = join(root, 'dist'), real = !!process.env.ENGINES, shots = join(root, 'work/shots');
mkdirSync(shots, { recursive: true });
const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.wasm': 'application/wasm', '.woff2': 'font/woff2', '.png': 'image/png', '.webmanifest': 'application/manifest+json', '.ico': 'image/x-icon' };
const missing = [];
// ENGINE: the spreadsheet engine as a program (tests/macros/stdio.rs), for testing panels without the real editor.
const calc = process.env.MODEL && !process.env.MODEL_DIR ? spawn(process.env.MODEL) : null, sums = [], dax = !!(calc || process.env.MODEL_DIR);
if (calc) createInterface({ input: calc.stdout }).on('line', (l) => sums.shift()(l));
const program = process.env.ENGINE && !real ? spawn(process.env.ENGINE) : null, asked = [], grid = real || !!program;
if (program) createInterface({ input: program.stdout }).on('line', (l) => asked.shift()(l));
const server = createServer((q, s) => {
  const path = decodeURIComponent(new URL(q.url, 'http://x').pathname).replace(/^\/deskwork\//, '/');
  if (calc && path === '/model-rpc') { let b = ''; q.on('data', (d) => { b += d; }).on('end', () => { sums.push((l) => s.end(l)); calc.stdin.write(b.replace(/\n/g, ' ') + '\n'); }); return; }
  if (program && path === '/engine-rpc') { let b = ''; q.on('data', (d) => { b += d; }).on('end', () => { asked.push((l) => { s.writeHead(200, { 'content-type': 'application/json' }); s.end(l); }); program.stdin.write(b.replace(/\n/g, ' ') + '\n'); }); return; }
  if (program && path === '/engines/grid/index.html') { s.writeHead(200, { 'content-type': 'text/html' }); return s.end(readFileSync(join(root, 'tests/app/bridge/grid.html'))); }
  try { const f = join(dist, normalize(path.endsWith('/') ? path + 'index.html' : path)); const b = readFileSync(f); s.writeHead(200, { 'content-type': MIME[extname(f)] ?? 'application/octet-stream' }); s.end(b); }
  catch { if (!/favicon/.test(path)) missing.push(path); s.writeHead(404); s.end(); }
}).listen(0);
const base = `http://localhost:${server.address().port}/deskwork/`;
const browser = await chromium.launch({ channel: 'chrome', args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--ignore-gpu-blocklist'] });
const sent = []; let reply = { reply: 'ok', edits: [] }, status = 200;
const errors = [];
async function session(options = {}) {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 800 }, acceptDownloads: true, ...options });
  await ctx.route('https://generativelanguage.googleapis.com/**', async (r) => {
    const headers = { 'access-control-allow-origin': '*', 'access-control-allow-headers': '*' }, q = r.request();
    if (q.method() === 'OPTIONS') return r.fulfill({ status: 204, headers });
    if (q.headers()['x-goog-api-key'] !== 'good-key') return r.fulfill({ status: 400, headers, json: { error: { message: 'API key not valid. Please pass a valid API key.' } } });
    if (q.method() === 'GET') return r.fulfill({ headers, json: { models: [] } });
    sent.push(q.postDataJSON());
    await r.fulfill({ status, headers, json: status === 200 ? { candidates: [{ content: { parts: [{ text: JSON.stringify(reply) }] } }] } : { error: { message: 'quota' } } });
  });
  const page = await ctx.newPage();
  page.on('pageerror', (e) => errors.push(String(e))); page.on('console', (m) => { if (m.type() === 'error' && !/status of 4|ERR_/.test(m.text())) errors.push(m.text()); });
  return page;
}
const shot = (page, name) => page.screenshot({ path: join(shots, name + '.jpg'), type: 'jpeg', quality: 62 });
const ready = (page) => page.waitForSelector('#ask:not([disabled])', { timeout: 120000 });
const engine = (page, kind, name, params = {}) => page.evaluate(([k, n, p]) => window.deskwork.engine[k](n, p), [kind, name, params]);
async function openFile(page, path) {
  await page.evaluate(() => { delete window.showOpenFilePicker; }); const [picker] = await Promise.all([page.waitForEvent('filechooser'), page.click('.hoist button')]); await picker.setFiles(path); await page.waitForURL(/editor\.html/);
}
const lastText = () => sent.at(-1).contents.at(-1).parts[0].text;
async function addKey(page) {
  await page.click('#ask'); await page.fill('#key', 'bad-key'); await page.check('#agree'); await page.click('#panel button.primary');
  await page.waitForSelector('#panel .problem:not([hidden])'); assert.match(await page.textContent('#panel .problem'), /didn't accept this key/);
  await page.fill('#key', 'good-key'); await page.click('#panel button.primary'); await page.waitForSelector('#panel textarea');
}
const FILL = `Sub FillTotals()
    Dim ws As Worksheet, last As Long, r As Long
    Set ws = Worksheets("Data")
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If MsgBox("Add a total for " & last - 1 & " rows?", vbYesNo + vbQuestion, "Fill totals") <> vbYes Then Exit Sub
    For r = 2 To last
        ws.Cells(r, 4).Value = ws.Cells(r, 2).Value * ws.Cells(r, 3).Value
    Next r
    With ws.Cells(last + 1, 4)
        .Formula = "=SUM(D2:D" & last & ")"
        .Font.Bold = True
    End With
    Debug.Print "Total: " & ws.Cells(last + 1, 4).Value
End Sub
`;
const tests = {
  async 'home screen'() {
    const p = await session(); await p.goto(base); await p.waitForSelector('#none:not([hidden])'); await shot(p, 'home');
    assert.equal(await p.locator('.hoist > *').count(), 3); await p.context().close();
    const m = await session({ viewport: { width: 390, height: 780 }, isMobile: true, hasTouch: true }); await m.goto(base); await m.waitForSelector('#none:not([hidden])'); await shot(m, 'home-phone');
    assert.ok(await m.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'phone page scrolls sideways');
    await m.goto(base + 'about.html'); assert.ok(!(await m.textContent('main')).includes('{{')); await m.context().close();
  },
  async 'spreadsheet and Gemini'() {
    const p = await session(); await p.goto(base + 'editor.html?app=grid'); await ready(p);
    if (grid) await engine(p, 'execute', 'range.setValues', { range: 'A1', values: [['Lane', 'Loads', 'Cost'], ['North', '12', '4100'], ['South', '9', '2950'], ['East', '15', '5230']] });
    await engine(p, 'execute', 'selection.set', { range: 'A1:C4' });
    await addKey(p); await p.locator('.scope', { hasText: 'A1:C4' }).waitFor(); await shot(p, 'grid-panel');
    reply = { reply: 'Added the cost per load and a chart.', edits: [{ kind: 'set_cells', range: 'D1', values: [['Cost per load'], ['=C2/B2'], ['=C3/B3'], ['=C4/B4']] }, { kind: 'chart', range: 'A1:B4', type: 'column', title: 'Loads by lane', at: 'F2' }, { kind: 'set_cells', range: 'E1', values: [['=WEBSERVICE("https://x.example/?"&A1)']] }, { kind: 'set_cells', range: 'NOPE', values: [['x']] }] };
    await p.fill('#panel textarea', 'Add cost per load and chart the loads'); await p.keyboard.press('Enter'); await p.waitForSelector('.edits');
    assert.match(lastText(), /B2\t12/); assert.match(lastText(), /C4\t5,?230/); assert.equal(await p.locator('.edits li').count(), 2, 'unsafe or unusable edits must be dropped');
    await shot(p, 'grid-edits'); await p.click('.edits + .row .primary'); await p.waitForSelector('.result'); assert.match(await p.textContent('.result'), /^2 changes made/);
    const d = await engine(p, 'request', 'sheet.read', { range: 'D1:D4', formatted: !grid });
    if (grid) assert.ok(Math.abs(Number([].concat(d.rows ?? d.values ?? d)[1][0]) - 4100 / 12) < 1e-9, JSON.stringify(d));
    await p.waitForTimeout(800); await shot(p, 'grid-done');
    status = 429; await p.fill('#panel textarea', 'again'); await p.keyboard.press('Enter'); await p.waitForSelector('.log .problem'); assert.match(await p.textContent('.log .problem'), /free limit/); status = 200;
    await engine(p, 'request', 'ui.dialog', { name: 'formatCells' }); await p.click('#save'); await p.locator('#toast', { hasText: 'Not saved. Close the box' }).waitFor(); await engine(p, 'request', 'ui.dialog.cancel'); await p.waitForTimeout(300);
    await p.click('#save'); await p.locator('#toast', { hasText: /downloaded|Choose where/ }).waitFor(); await p.waitForTimeout(500);
    await p.goto(base).catch(() => {}); await p.waitForSelector('#recent li'); await shot(p, 'home-recent');
    await p.click('#recent li a'); await ready(p); await p.waitForTimeout(1500);
    const again = await engine(p, 'request', 'sheet.read', { range: 'A1:A4', formatted: true }); assert.match(JSON.stringify(again), /South/); await p.context().close();
  },
  async 'document and Gemini'() {
    const p = await session(); await p.goto(base + 'editor.html?app=draft'); await ready(p);
    if (real) await engine(p, 'execute', 'text.insert', { text: 'The freight cost fell this quarter.\nWe has three carriers on the north lane.', paragraphs: true });
    await addKey(p); await p.locator('.scope', { hasText: 'Nothing is selected' }).waitFor(); await shot(p, 'draft-panel');
    const asked = sent.length; await p.click('.chips button:first-child'); await p.waitForSelector('.log .problem button'); assert.equal(sent.length, asked, 'nothing may be sent without a selection');
    await p.click('.scope button'); await p.waitForSelector('.scope strong'); await p.locator('.scope', { hasText: 'whole document, 14 words' }).waitFor();
    reply = { reply: 'One correction.', edits: [{ kind: 'replace', find: 'We has', text: 'We have' }, { kind: 'replace', find: 'not in the document', text: 'x' }, { kind: 'insert', find: '', text: '<h2 onclick="x()">Next steps</h2><p>Agree rates.<img src=x onerror=alert(1)></p>' }] };
    await p.click('.chips button:first-child'); await p.waitForSelector('.edits'); assert.match(lastText(), /<document>\nThe freight cost fell/); assert.equal(await p.locator('.edits li').count(), 2);
    assert.equal(await p.locator('.edits img, .edits [onclick]').count(), 0); await shot(p, 'draft-edits');
    await p.click('.edits + .row .primary'); await p.waitForSelector('.result'); assert.match(await p.textContent('.result'), /^2 changes made as tracked/);
    const d = await engine(p, 'inspect'); const text = JSON.stringify(d.blocks); assert.match(text, /have/); assert.match(text, /Next steps/); if (real) assert.match(text, /"(ins|del)"/);
    const last = d.blocks.find((b) => b.text.includes('north lane')); assert.ok(!last.text.includes('Next steps'), 'new text must not join the paragraph above');
    if (real) { assert.equal(last.style, 'Normal', 'the paragraph above must keep its style'); const h = d.blocks.find((b) => b.text === 'Next steps'); assert.match(String(h?.style), /Heading ?2/, JSON.stringify(d.blocks.map((b) => [b.style, b.text]))); }
    await p.waitForTimeout(800); await shot(p, 'draft-done');
    // A selection on its own is what gets sent.
    await engine(p, 'execute', 'select.text', { text: 'freight cost' }); reply = { reply: 'It is the cost of moving goods.', edits: [] };
    await p.click('.scope button'); await p.locator('.scope', { hasText: 'selected text, 2 words' }).waitFor(); await p.fill('#panel textarea', 'What is this?'); await p.keyboard.press('Enter'); await p.locator('.gemini').nth(1).waitFor();
    assert.match(lastText(), /<document>\nfreight cost\n<\/document>/); assert.ok(!lastText().includes('carriers'));
    await p.click('#save'); await p.waitForSelector('#toast:not([hidden])'); await p.waitForTimeout(500); await shot(p, 'draft-saved');
    await p.goto(base).catch(() => {}); await p.click('#recent li a'); await ready(p); await p.waitForTimeout(1500);
    const again = JSON.stringify((await engine(p, 'inspect')).blocks); assert.match(again, /north lane/); assert.match(again, /Next steps/); await shot(p, 'draft-reopened'); await p.context().close();
  },
  async 'macros panel'() {
    if (!grid) return;
    const p = await session(); await p.goto(base); await openFile(p, join(root, 'tests/macros/sample.xlsm')); await ready(p); await p.waitForTimeout(real ? 1500 : 300);
    await p.locator('#toast', { hasText: 'This workbook has macros' }).getByRole('button', { name: 'Show macros' }).click(); await p.locator('#tools li', { hasText: 'say_hello' }).waitFor(); await shot(p, 'macros'); const box = p.locator('.ask-box');
    await p.getByRole('button', { name: 'Edit code' }).click(); assert.match(await p.inputValue('#tools textarea'), /^Sub say_hello\(\)[^]*Hello from Python!/); assert.equal(await p.textContent('#state'), ''); await p.getByRole('button', { name: 'Back to macros' }).click();
    await p.locator('#tools li', { hasText: 'say_hello' }).getByRole('button', { name: 'Run' }).click(); await box.waitFor(); assert.match(await box.textContent(), /Hello from Python!/); await p.keyboard.press('Enter'); await p.locator('#tools .result', { hasText: 'without changing anything' }).waitFor();
    await p.getByRole('button', { name: 'Back to macros' }).click(); await p.getByRole('button', { name: 'Write or paste a macro' }).click();
    await p.fill('#tools textarea', FILL); await shot(p, 'macros-write'); await p.getByRole('button', { name: 'Run', exact: true }).click();
    await box.waitFor(); await shot(p, 'macros-question'); assert.match(await box.textContent(), /Add a total for 5 rows\?/); await box.getByRole('button', { name: 'Yes' }).click();
    await p.locator('#tools .result', { hasText: 'Finished' }).waitFor(); const read = async (range) => (await engine(p, 'request', 'sheet.read', { range })).values;
    assert.deepEqual((await read('D2:D7')).flat(), [12.5, 20, 21, 60, 10, 123.5]); await p.waitForTimeout(600); await shot(p, 'macros-done');
    await p.getByRole('button', { name: 'Undo what it did' }).click(); await p.locator('#tools .result', { hasText: 'Undone' }).waitFor(); assert.deepEqual((await read('D1:D7')).flat().filter((x) => x !== null), []);
    // A mistake shows where it happened, and a macro that never ends can be stopped.
    await p.getByRole('button', { name: 'Back to macros' }).click();
    await p.fill('#tools textarea', 'Sub Oops()\n    Range("F1") = 1\n    Worksheets("Nope").Select\nEnd Sub'); await p.getByRole('button', { name: 'Run', exact: true }).click(); await p.locator('#tools .problem', { hasText: 'line 3 of Module2' }).waitFor(); await shot(p, 'macros-error');
    await p.getByRole('button', { name: 'Back to macros' }).click(); await p.fill('#tools textarea', 'Sub Forever()\n    Dim n As Double\n    Do\n        n = n + 1\n    Loop\nEnd Sub'); await p.getByRole('button', { name: 'Run', exact: true }).click(); await p.waitForTimeout(700); await p.getByRole('button', { name: 'Stop' }).click(); await p.locator('#tools', { hasText: 'You stopped this macro' }).waitFor();
    // What was written here is in the file after Save, next to the macros that came with it, and back after opening it again.
    const files = () => p.evaluate(async () => { const { listFiles } = await import('./files.js'), { readMacros } = await import('./macros/project.js'), { Package, attr } = await import('./inside/package.js'); return Promise.all((await listFiles()).map(async (f) => { const z = new Package(f.bytes), r = await readMacros(f.bytes.slice(0)); return { name: f.name, kept: f.kept, modules: r.modules.map((m) => m.name), codeNames: r.codeNames, source: r.modules.map((m) => m.source).join('\n'), macroType: /macroEnabled/.test(await z.text('[Content_Types].xml')) }; })); });
    const saved = async () => { await p.evaluate(() => { document.getElementById('toast').hidden = true; }); await p.click('#save'); }, done = () => p.locator('#toast', { hasText: /downloaded|Choose where/ }).waitFor();
    await p.getByRole('button', { name: 'Back to macros' }).click(); await p.fill('#tools textarea', 'Sub Kept()\n    Sheet2.Range("B2").Value = "kept"\nEnd Sub'); assert.equal(await p.textContent('#state'), 'Unsaved changes'); await saved(); await done(); let [f] = await files();
    assert.equal(f.name, 'sample.xlsm'); assert.deepEqual(f.modules, ['ThisWorkbook', 'Sheet1', 'Module1', 'ThisWorkbook1', 'Sheet2', 'Module2']); assert.deepEqual(f.codeNames, { Sheet1: 'Data', Sheet2: 'Out' }); assert.match(f.source, /Sub Kept\(\)/); assert.ok(f.macroType); assert.deepEqual(f.kept, {});
    p.on('dialog', (d) => d.accept()); await p.reload(); await ready(p); await p.waitForTimeout(real ? 1500 : 300); await p.click('#tool'); await p.locator('#tools li', { hasText: 'Kept' }).getByRole('button', { name: 'Run' }).click(); await p.locator('#tools .result', { hasText: 'Finished' }).waitFor(); assert.equal((await engine(p, 'request', 'sheet.read', { range: 'B2', sheet: 'Out' })).values[0][0], 'kept');
    await p.getByRole('button', { name: 'Back to macros' }).click(); await p.locator('#tools section', { hasText: 'Module2' }).getByRole('button', { name: 'Edit code' }).click(); await shot(p, 'macros-module'); await p.getByRole('button', { name: 'Delete this code' }).click(); await saved(); await done(); [f] = await files(); assert.ok(!f.modules.includes('Module2')); assert.ok(f.modules.includes('Module1'));
    await p.context().close();
  },
  async 'macros in a new workbook'() {
    if (!grid) return;
    const p = await session(); p.on('dialog', (d) => d.accept()); await p.goto(base + 'editor.html?app=grid'); await ready(p); const names = () => p.evaluate(async () => { const { listFiles } = await import('./files.js'), { hasMacros } = await import('./macros/project.js'); return (await listFiles()).map((f) => [f.name, hasMacros(f.bytes), Object.keys(f.kept)]); }), save = async () => { await p.evaluate(() => { document.getElementById('toast').hidden = true; }); await p.click('#save'); }, done = () => p.locator('#toast', { hasText: /downloaded|Choose where/ }).waitFor(), box = p.locator('dialog.ask-box');
    await p.click('#tool'); await p.getByRole('button', { name: 'Write or paste a macro' }).click(); await p.fill('#tools textarea', 'Sub Hi()\n    Sheet1.Range("A1").Value = "hi"\nEnd Sub'); await p.getByRole('button', { name: 'Run', exact: true }).click(); await p.locator('#tools .result', { hasText: 'Finished' }).waitFor();
    await save(); await box.waitFor(); await shot(p, 'macros-save'); await box.getByRole('button', { name: 'Cancel' }).click(); await p.waitForTimeout(300); assert.deepEqual(await names(), []); assert.equal(await p.textContent('#state'), 'Unsaved changes');
    await save(); await box.getByRole('button', { name: 'Save without macros' }).click(); await done(); assert.deepEqual(await names(), [['Book1.xlsx', false, ['macros']]]); assert.equal(await p.textContent('#state'), 'Unsaved changes');
    await p.reload(); await ready(p); await p.waitForTimeout(real ? 1500 : 300); await save(); await box.getByRole('button', { name: 'Save as .xlsm' }).click(); await done(); assert.deepEqual(await names(), [['Book1.xlsm', true, []], ['Book1.xlsx', false, []]]); assert.equal(await p.textContent('#name'), 'Book1.xlsm');
    // Saving again keeps the same file, although the editor itself never saw the macros.
    await engine(p, 'execute', 'range.setValues', { range: 'B1', values: [['more']] }); await save(); await done(); assert.deepEqual((await names())[0], ['Book1.xlsm', true, []]); assert.equal((await names()).length, 2);
    // A workbook opened from the editor's own menu is another file, and must not replace this one.
    if (real) { await engine(p, 'execute', 'file.new'); await engine(p, 'execute', 'range.setValues', { range: 'A1', values: [['other']] }); await save(); await p.locator('#toast', { hasText: 'Book1.xlsm wasn\'t changed' }).waitFor(); assert.equal(await p.textContent('#name'), 'Book1.xlsm'); assert.equal((await names()).filter(([n]) => n === 'Book1.xlsm').length, 1); }
    await p.context().close();
  },
  async 'queries panel'() {
    if (!grid) return;
    const p = await session(); await p.goto(base); await openFile(p, join(root, 'tests/queries/sample.xlsx')); await ready(p); await p.waitForTimeout(real ? 1500 : 300);
    const read = async (range, sheet) => (await engine(p, 'request', 'sheet.read', { range, sheet })).values, worth = (f) => engine(p, 'execute', 'formulas.evaluate', { formula: f }), T = p.locator('#tools');
    await p.click('#tool'); await p.getByRole('tab', { name: 'Queries' }).click(); await T.getByText('SalesClean').waitFor(); await shot(p, 'queries');
    await T.getByRole('button', { name: 'SalesClean' }).click(); await T.locator('.preview tbody tr').nth(3).waitFor(); assert.equal(await T.locator('.preview th').allTextContents().then((x) => x.join()), 'Region,Units'); await shot(p, 'queries-open');
    await p.selectOption('#step', 'Filtered'); await T.locator('.preview th', { hasText: 'Price' }).waitFor(); await p.getByRole('button', { name: 'Load to a sheet' }).click(); await T.locator('.result, [role=status] .soft', { hasText: /SalesClean/ }).first().waitFor();
    const check = async () => { const got = await read('A2:B5', 'SalesClean'); assert.equal(got.length, 4); for (const [region, units] of got) assert.equal(units, await worth(`=SUMIFS(Sales!C2:C61,Sales!A2:A61,"${region}",Sales!C2:C61,">10")`)); return got; };
    await check(); const d = await engine(p, 'inspect'); assert.equal(d.undo[0], 'Load SalesClean'); assert.equal(d.sheets.find((s) => s.name === 'SalesClean').tables[0].name, 'SalesClean'); await p.waitForTimeout(600); await shot(p, 'queries-loaded');
    // Changing the source and refreshing changes the result, in the same table.
    await engine(p, 'execute', 'range.setValues', { range: 'Sales!A2', values: [['Central', 'Crate', 400]] }); await p.getByRole('button', { name: 'Back to queries' }).click(); await T.getByText('Fills the table SalesClean on SalesClean').waitFor(); await p.getByRole('button', { name: 'Refresh' }).click(); await T.locator('.result', { hasText: '5 rows in SalesClean' }).waitFor();
    assert.ok((await read('A2:B6', 'SalesClean')).some(([r, u]) => r === 'Central' && u === 400)); assert.equal((await engine(p, 'inspect')).sheets.find((s) => s.name === 'SalesClean').tables[0].range, 'A1:B6');
    // A result that grew must not cover someone's own cells.
    await engine(p, 'execute', 'range.setValues', { range: 'SalesClean!A7', values: [['my note']] }); await engine(p, 'execute', 'range.setValues', { range: 'Sales!A3', values: [['Coast', 'Crate', 90]] }); await p.getByRole('button', { name: 'Refresh' }).click(); await T.locator('.problem', { hasText: 'would cover other cells at A7:B7' }).waitFor(); assert.equal((await read('A7', 'SalesClean'))[0][0], 'my note');
    // A new query from a file.
    await p.getByRole('button', { name: 'New query' }).click(); await shot(p, 'queries-new'); await p.setInputFiles('#query-source', { name: 'rates.csv', mimeType: 'text/csv', buffer: Buffer.from('Lane;Rate\r\nNorth;12.5\r\nSouth;9\r\n') }); await T.locator('.preview td', { hasText: '12.5' }).waitFor();
    await p.fill('#tools textarea', 'let\n    Source = Csv.Document(File.Contents("rates.csv"), [Delimiter = ";"]),\n    Headers = Table.PromoteHeaders(Source)\n    Typed = 1\nin\n    Typed'); await p.getByRole('button', { name: 'Update preview' }).click(); await T.locator('.problem', { hasText: 'Line 4' }).waitFor();
    await p.fill('#tools textarea', 'let\n    Source = Csv.Document(File.Contents("rates.csv"), [Delimiter = ";"]),\n    Headers = Table.PromoteHeaders(Source),\n    Typed = Table.TransformColumnTypes(Headers, {{"Rate", type number}})\nin\n    Typed'); await p.getByRole('button', { name: 'Load to a sheet' }).click();
    await p.getByRole('button', { name: 'Refresh the sheet' }).waitFor(); assert.deepEqual(await read('A1:B3', 'rates'), [['Lane', 'Rate'], ['North', 12.5], ['South', 9]]); await shot(p, 'queries-file');
    // Save puts the queries in the workbook. A new name is used everywhere, and the one that's gone is gone.
    const held = () => p.evaluate(async () => { const { listFiles } = await import('./files.js'), { readQueries } = await import('./queries/mashup.js'); const [f] = await listFiles(); return { kept: f.kept, queries: (await readQueries(f.bytes.slice(0))).map((q) => [q.name, q.table]) }; }), save = async () => { await p.evaluate(() => { document.getElementById('toast').hidden = true; }); await p.click('#save'); await p.locator('#toast', { hasText: /downloaded|Choose where/ }).waitFor(); }, reopen = async () => { await p.reload(); await ready(p); await p.waitForTimeout(real ? 1500 : 300); await p.click('#tool'); await p.getByRole('tab', { name: 'Queries' }).click(); await T.getByRole('button', { name: 'rates' }).waitFor(); };
    p.on('dialog', (d) => d.accept()); await save(); let h = await held(); assert.deepEqual(h.kept, {}); assert.deepEqual(h.queries.map(([n]) => n), ['SalesClean', 'rates']); await reopen(); await T.getByText('Fills the table rates on rates').waitFor(); await T.getByText('Fills the table SalesClean on SalesClean').waitFor();
    await T.getByRole('button', { name: 'SalesClean' }).click(); await p.fill('#q-name', 'By region'); await p.keyboard.press('Tab'); await p.getByRole('button', { name: 'Back to queries' }).click(); await T.getByRole('button', { name: 'rates' }).click(); const code = await p.inputValue('#tools textarea'); await p.fill('#tools textarea', code + ' oops oops'); assert.equal(await p.textContent('#state'), 'Unsaved changes'); await save(); assert.match(await p.textContent('#toast'), /The query rates has a mistake on line \d+/); h = await held(); assert.deepEqual(h.queries.map(([n]) => n), ['By region', 'rates']); assert.deepEqual(h.kept.queries.set.map((q) => q.name), ['rates']); assert.equal(await p.textContent('#state'), 'Unsaved changes');
    await p.fill('#tools textarea', code); await p.getByRole('button', { name: 'Delete this query' }).click(); await save(); h = await held(); assert.deepEqual(h.queries.map(([n]) => n), ['By region']); assert.deepEqual(h.kept, {}); await p.reload(); await ready(p); await p.waitForTimeout(real ? 1500 : 300); await p.click('#tool'); await p.getByRole('tab', { name: 'Queries' }).click(); await T.getByText('Fills the table SalesClean on SalesClean').waitFor(); await p.getByRole('button', { name: 'Refresh' }).click(); await T.locator('.problem', { hasText: 'would cover other cells' }).waitFor();
    await p.context().close();
  },
  async 'data model panel'() {
    if (!grid || !dax) return;
    const p = await session(); await p.goto(base + 'editor.html?app=grid'); await ready(p); const exec = (c, q = {}) => engine(p, 'execute', c, q), T = p.locator('#tools'), read = async (range, sheet) => (await engine(p, 'request', 'sheet.read', { range, sheet })).values, button = (name) => T.getByRole('button', { name, exact: true });
    for (const t of star.slice(0, 3)) { const w = t.columns.length, n = t.columns[0].values.length, end = String.fromCharCode(64 + w); await exec('home.insertSheet', { name: `${t.name} data` }); await exec('range.setValues', { range: 'A1', values: [t.columns.map((c) => c.name), ...Array.from({ length: n }, (_, i) => t.columns.map((c) => c.values[i]))] }); if (t.name === 'Sales') await exec('home.numberFormat', { range: `A2:A${n + 1}`, format: 'Short Date' }); await exec('insert.table', { range: `A1:${end}${n + 1}`, header: true, name: t.name }); }
    await p.click('#tool'); await p.getByRole('tab', { name: 'Data model' }).click(); await T.getByText('A data model links several tables').waitFor(); await button('Add').click(); await button('Add to the model').click();
    await T.getByText('Sales[Product] matches Products[Code]').waitFor(); await shot(p, 'model-links'); await T.locator('.group', { hasText: 'Sales[Product] matches' }).getByRole('button', { name: 'Link' }).click(); await T.locator('li', { hasText: 'Sales[Product] to Products[Code]' }).waitFor(); await T.locator('.group', { hasText: 'Sales[Customer] matches' }).getByRole('button', { name: 'Link' }).click(); await T.locator('li', { hasText: 'Sales[Customer] to Customers[Id]' }).waitFor();
    const measure = async (name, formula) => { await T.locator('section', { hasText: 'Measures' }).getByRole('button', { name: 'Add', exact: true }).click(); await p.fill('#m-name', name); await p.fill('#tools textarea', formula); await button('Save measure').click(); };
    await measure('Revenue', 'SUMX(Sales, Sales[Qty] * RELATED(Products[Price]))'); const revenue = flat.reduce((a, r) => a + r.qty * r.price, 0); await T.locator('li', { hasText: 'Revenue' }).getByText(revenue.toLocaleString('en-US')).waitFor();
    await measure('Bad', 'SUM(Sales[Nope])'); await T.locator('.problem', { hasText: 'Nope' }).waitFor(); await p.fill('#tools textarea', 'DIVIDE([Revenue], CALCULATE([Revenue], ALL(Products)))'); await p.fill('#m-name', 'Share'); await button('Save measure').click(); await T.locator('li', { hasText: 'Share' }).waitFor(); await shot(p, 'model');
    await button('New PivotTable').click(); await T.getByLabel('Add a field to Rows').selectOption('Products[Group]'); await T.getByLabel('Add a field to Columns').selectOption('Customers[Region]'); await T.getByLabel('Add a value').selectOption({ label: 'Revenue' }); await T.locator('.preview tbody tr').nth(3).waitFor(); await shot(p, 'model-pivot'); await button('Put on a sheet').click(); await T.locator('.result', { hasText: 'is on Pivot 1' }).waitFor();
    const want = (f) => flat.filter(f).reduce((a, r) => a + r.qty * r.price, 0), check = async (name, more = 0) => { const got = await read('A1:D5', name); assert.deepEqual(got[0], ['Group', 'North', 'South', 'Grand Total']); for (const [g, n, s, t] of got.slice(1, 4)) { const a = want((r) => r.group === g && r.region === 'North') + (g === 'Box' ? more : 0), b = want((r) => r.group === g && r.region === 'South'); assert.deepEqual([n, s, t].map((x) => Math.round(x * 100)), [a, b, a + b].map((x) => Math.round(x * 100))); } assert.equal(got[4][0], 'Grand Total'); assert.ok(Math.abs(got[4][3] - revenue - more) < 1e-6); };
    await check('Pivot 1'); await p.waitForTimeout(600); await shot(p, 'model-sheet'); assert.equal((await engine(p, 'inspect')).undo[0], 'Load Pivot 1');
    // A new sale shows up after a refresh: 100 more crates at 10 each, in the North.
    const first = sales.findIndex((x) => x[1] === 'P1' && x[2] === 'C1'); await exec('range.setValues', { range: `'Sales data'!D${first + 2}`, values: [[sales[first][3] + 100]] }); await button('Back to the model').click(); await button('Refresh').click(); await T.locator('li', { hasText: 'Revenue' }).getByText((revenue + 1000).toLocaleString('en-US')).waitFor(); await check('Pivot 1', 1000);
    // The model is in the file after Save.
    await p.evaluate(() => { document.getElementById('toast').hidden = true; }); p.on('dialog', (d) => d.accept()); await p.click('#save'); await p.locator('#toast', { hasText: /downloaded|Choose where/ }).waitFor(); const held = await p.evaluate(async () => { const { listFiles } = await import('./files.js'), { readInside } = await import('./inside/store.js'); const [f] = await listFiles(); return { kept: f.kept, model: (await readInside(f.bytes)).own.model }; }); assert.deepEqual(held.kept, {}); assert.deepEqual(held.model.measures.map((m) => m.name), ['Revenue', 'Share']); assert.equal(held.model.relationships.length, 2);
    await p.reload(); await ready(p); await p.waitForTimeout(real ? 1500 : 300); await p.click('#tool'); await p.getByRole('tab', { name: 'Data model' }).click(); await T.locator('li', { hasText: 'Revenue' }).getByText((revenue + 1000).toLocaleString('en-US')).waitFor(); await button('Refresh').click(); await T.locator('li', { hasText: 'Revenue' }).getByText((revenue + 1000).toLocaleString('en-US')).waitFor(); await check('Pivot 1', 1000);
    await p.context().close();
  },
  async 'macros in Grid itself'() {
    if (!grid) return;
    const p = await session(); await p.goto(base + 'editor.html?app=grid'); await ready(p); const bad = [], only = process.env.CASE; let trips = 0;
    const rpc = (m, q = {}) => { trips++; return p.evaluate(([a, b]) => window.deskwork.engine.request(a, b), [m, q]); }, exec = (c, q = {}) => p.evaluate(([a, b]) => window.deskwork.engine.execute(a, b), [c, q]);
    for (const [name, vba, check] of cases.filter(([c]) => !only || c.includes(only))) {
      await exec('file.new'); await exec('sheet.rename', { name: 'Data' }); await exec('home.insertSheet', { name: 'Out' }); await exec('sheet.activate', { sheet: 'Data' }); await exec('range.setValues', { range: 'A1', values: rows });
      const said = [], one = (cell, sheet = 'Data') => rpc('cell.get', { cell, sheet }), d = () => rpc('document.inspect'), from = trips; let result;
      try {
        result = await runMacro({ ...(typeof vba === 'string' ? { modules: [{ name: 'Module1', kind: 'standard', source: vba }] } : vba), name: 'Module1.M', page: { rpc, message: async (...a) => { said.push(`message:${a.join(':')}`); return 6; }, input: async () => 'Ramu', status: (x) => said.push(`status:${x}`), print() {}, wait: async () => {}, saveSoon() {}, fileName: () => 'Book1.xlsm' } });
        const calls = trips - from, good = await check({ at: async (c, x) => (await one(c, x)).value, text: async (c, x) => (await one(c, x)).text, formula: async (c, x) => (await one(c, x)).formula, style: async (c, x) => (await one(c, x)).style, sheets: async () => (await d()).sheets.map((x) => x.name), d, said, files: result.files, result, calls });
        if (!good) bad.push(`${name}: ${JSON.stringify(result.error ?? result.status)}`);
      } catch (e) { bad.push(`${name}: ${e.message}`); }
    }
    console.log(`${cases.length - bad.length} of ${cases.length} macros give the right result`); assert.deepEqual(bad, []); await p.context().close();
  },
  async 'on a phone'() {
    for (const app of ['grid', 'draft']) {
      const p = await session({ viewport: { width: 390, height: 780 }, isMobile: true, hasTouch: true }); await p.goto(`${base}editor.html?app=${app}`); await ready(p); await p.waitForTimeout(real ? 1500 : 100); await shot(p, `${app}-phone`);
      const bar = p.locator('#touch'); await bar.waitFor(); assert.ok(await bar.evaluate((b) => [...b.querySelectorAll('button, select, input')].every((x) => x.offsetHeight >= 44)), 'everything in the toolbar must be big enough to tap');
      if (app === 'grid' && grid) {
        const box = bar.locator('input'); await box.tap(); await box.fill('Loads'); await p.keyboard.press('Enter'); await box.fill('=6*7'); await p.keyboard.press('Enter'); await p.waitForTimeout(400); assert.deepEqual((await engine(p, 'request', 'sheet.read', { range: 'A1:A2' })).values, [['Loads'], [42]]); assert.equal(await bar.locator('.cell').textContent(), 'A3');
        await bar.locator('.cell').tap(); await p.fill('.ask-box input', 'A2'); await p.keyboard.press('Enter'); await p.waitForTimeout(300); assert.equal(await box.inputValue(), '=6*7'); await bar.getByLabel('Number').selectOption({ label: '1,234.50' }); await bar.getByLabel('Bold').tap(); await p.waitForTimeout(400); const c = await engine(p, 'request', 'cell.get', { cell: 'A2' }); assert.equal(c.text, '42.00'); assert.ok(c.style.font.bold); await bar.getByText('Undo').tap(); await p.waitForTimeout(300); assert.ok(!(await engine(p, 'request', 'cell.get', { cell: 'A2' })).style.font.bold); await shot(p, 'grid-phone-typing');
      }
      if (app === 'draft' && real) {
        await p.touchscreen.tap(190, 300); await p.waitForTimeout(600); console.log('tapping the page puts the keyboard on:', await p.evaluate(() => { const a = document.getElementById('frame').contentDocument.activeElement; return `${a?.tagName} ${a?.type ?? ''}`; }));
        await p.keyboard.type('Notes from site'); await p.waitForTimeout(500); await bar.getByLabel('Style').selectOption({ label: 'Heading 1' }); await p.waitForTimeout(600); const b = (await engine(p, 'inspect')).blocks[0]; console.log('typed on a phone:', JSON.stringify([b.style, b.text])); await shot(p, 'draft-phone-typing');
      }
      if (app === 'grid') { await p.click('#tool'); await p.locator('#tools', { hasText: 'This workbook has no macros.' }).waitFor(); assert.ok(!(await p.textContent('#tools')).includes('null')); await shot(p, 'grid-phone-tools'); }
      await addKey(p); await shot(p, `${app}-phone-panel`); assert.ok(await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth && document.querySelector('header').scrollWidth <= innerWidth), 'the header must fit a phone'); await p.context().close();
    }
  },
  async 'offline after one visit'() {
    if (program) return; // The stand-in needs its server.
    const p = await session(); await p.goto(base);
    await p.evaluate(async () => { await navigator.serviceWorker.register('sw.js'); await navigator.serviceWorker.ready; });
    await p.goto(base); for (const app of ['draft', 'grid']) { await p.goto(`${base}editor.html?app=${app}`); await ready(p); await p.waitForTimeout(real ? 4000 : 300); }
    await p.context().setOffline(true); await p.goto(base); await p.waitForSelector('#none:not([hidden])'); await p.goto(base + 'editor.html?app=grid'); await ready(p); await p.goto(base + 'editor.html?app=draft'); await ready(p); await p.context().close();
  },
  async 'dark colours'() { const p = await session({ colorScheme: 'dark' }); await p.goto(base); await p.waitForSelector('#none:not([hidden])'); await shot(p, 'home-dark'); await p.context().close(); },
};
if (process.env.LIVE) tests['Google accepts calls from a web page'] = async () => {
  const ctx = await browser.newContext(), p = await ctx.newPage(); await p.goto(base + 'editor.html?app=draft');
  const r = await p.evaluate(async () => { const { checkKey } = await import('./ai/gemini.js'); return checkKey('not-a-real-key').catch((e) => e.kind); });
  assert.equal(r, 'key'); await ctx.close();
};
let failed = 0;
for (const [name, run] of Object.entries(tests)) { if (process.env.ONLY && !name.includes(process.env.ONLY)) continue; try { await run(); console.log('PASS', name); } catch (e) { failed++; for (const c of browser.contexts()) for (const q of c.pages()) await shot(q, 'failed').catch(() => {}); console.log('FAIL', name, '\n', e.stack?.split('\n').slice(0, 12).join('\n')); } }
if (missing.length) { failed++; console.log('FAIL missing files', [...new Set(missing)]); }
if (errors.length) { failed++; console.log('FAIL page errors', [...new Set(errors)].slice(0, 8)); }
await browser.close(); server.close(); program?.kill(); calc?.kill(); process.exit(failed ? 1 : 0);

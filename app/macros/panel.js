import { el, fill } from '../side.js';
import { download } from '../files.js';
import { readMacros } from './project.js';

const BUTTONS = [['OK'], ['OK', 'Cancel'], ['Abort', 'Retry', 'Ignore'], ['Yes', 'No', 'Cancel'], ['Yes', 'No'], ['Retry', 'Cancel']], ANSWER = { OK: 1, Cancel: 2, Abort: 3, Retry: 4, Ignore: 5, Yes: 6, No: 7 };
/** A macro's message or question, in a dialog over the page. */
function ask(title, body, buttons, usual, field) {
  return new Promise((done) => {
    const d = el('dialog', { className: 'ask-box' }), close = (v) => { d.remove(); done(v); };
    const input = field === undefined ? null : el('input', { type: 'text', value: field }); input?.setAttribute('aria-label', body);
    d.append(el('form', { method: 'dialog', onsubmit: (e) => { e.preventDefault(); close(input ? input.value : e.submitter?.value ?? buttons[usual]); } },
      el('h2', { textContent: title }), el('p', { textContent: body }), input, el('div', { className: 'row' }, ...buttons.map((b, i) => el('button', { value: b, textContent: b, type: input && b === 'Cancel' ? 'button' : 'submit', className: i === usual ? 'primary' : '', autofocus: !input && i === usual, onclick: input && b === 'Cancel' ? () => close(null) : null })))));
    d.oncancel = (e) => { e.preventDefault(); if (input) close(null); else if (buttons.length === 1) close(buttons[0]); else if (buttons.includes('Cancel')) close('Cancel'); };
    document.body.append(d); d.showModal(); (input ?? d.querySelector('[autofocus]'))?.focus(); input?.select();
  });
}
const START = 'Sub MyMacro()\n    \nEnd Sub\n';

export function macrosPanel({ engine, file, save, cover, keep }) {
  const root = el('div', { className: 'pad' });
  let project = null, seen, worker = null, own = null, running = null;
  const start = () => { worker?.terminate(); worker = new Worker('macros/worker.js', { type: 'module' }); return worker; };
  const list = (modules) => new Promise((ok, no) => { const w = start(); w.onmessage = ({ data }) => data.listed && ok(data.listed); w.onerror = (e) => { e.preventDefault(); no(new Error('Macros couldn\'t start in this browser.')); }; w.postMessage({ list: modules }); });

  async function open() {
    if (running) return; const f = file();
    if (project && seen === f?.id) return;
    fill(root, el('p', { className: 'soft', textContent: 'Looking for macros' })); seen = f?.id;
    try { project = f?.bytes && /\.(xlsm|xltm|xlsb|xls|xlam)$/i.test(f.name) ? await readMacros(f.bytes.slice(0)) : { modules: [], codeNames: {} }; }
    catch (e) { console.error(e); project = { modules: [], codeNames: {}, broken: true }; }
    own ??= keep('macro') ?? null; await home();
  }
  async function home() {
    const { macros, problems } = project.modules.length ? await list(project.modules) : { macros: [], problems: [] };
    const byModule = Map.groupBy ? Map.groupBy(macros, (m) => m.module) : macros.reduce((g, m) => g.set(m.module, [...(g.get(m.module) ?? []), m]), new Map()), forms = project.modules.filter((m) => m.kind === 'form');
    fill(root, 
      project.broken ? el('p', { className: 'problem', textContent: 'The macros in this workbook couldn\'t be read. They stay in the file when you save.' })
        : macros.length ? el('div', { className: 'notice' }, el('p', {}, el('strong', { textContent: 'Run only macros you trust. ' }), 'A macro can change or delete anything in this workbook. One Undo takes back everything it did.'))
          : el('p', { textContent: project.modules.some((m) => /\b(sub|function)\b/i.test(m.source)) ? 'This workbook has code, but nothing that can be started by itself.' : 'This workbook has no macros.' }),
      ...[...byModule].map(([module, list]) => el('section', {}, el('div', { className: 'group' }, el('h3', { textContent: module }), el('button', { type: 'button', className: 'quiet', textContent: 'View code', onclick: () => view(module) })),
        el('ul', { className: 'plain' }, ...list.map((m) => el('li', {}, el('span', { textContent: m.name }), el('button', { type: 'button', textContent: 'Run', disabled: !m.canRun, onclick: () => run(project.modules, `${m.module}.${m.name}`) })))))),
      problems.length ? el('p', { className: 'warn', textContent: `${problems.length} ${problems.length === 1 ? 'line' : 'lines'} of code couldn't be understood, so macros that need ${problems.length === 1 ? 'it' : 'them'} can't run. First: ${problems[0].module}${problems[0].line ? `, line ${problems[0].line}` : ''}: ${problems[0].text}` }) : null,
      forms.length ? el('p', { className: 'soft', textContent: `Macros that show a form (${forms.map((f) => f.name).join(', ')}) stop when they reach it. Forms aren't available yet.` }) : null,
      el('button', { type: 'button', textContent: own ? 'Edit your macro' : 'Write or paste a macro', onclick: () => edit() }));
  }
  const back = (to = home) => el('button', { type: 'button', className: 'quiet', textContent: 'Back to macros', onclick: to });
  function view(name) {
    const m = project.modules.find((x) => x.name === name);
    fill(root, back(), el('h3', { textContent: name }), el('pre', { className: 'code', tabIndex: 0, textContent: m.source.replace(/^Attribute VB_.*\r?\n/gm, '').trim() }),
      el('button', { type: 'button', textContent: 'Copy to edit', onclick: () => { own = m.source.replace(/^Attribute VB_.*\r?\n/gm, '').trim() + '\n'; edit(); } }));
  }
  function edit() {
    const box = el('textarea', { className: 'code', rows: 14, spellcheck: false, value: own ?? START, oninput: () => { own = box.value; } }); box.setAttribute('aria-label', 'Macro code'); box.autocapitalize = 'off';
    const note = el('p', { className: 'problem', role: 'alert', hidden: true }), picks = el('div', { className: 'row wrap' });
    const go = async () => {
      own = box.value; keep('macro', own); note.hidden = true; picks.replaceChildren(); const mine = [...project.modules.filter((m) => m.name !== 'YourMacro'), { name: 'YourMacro', kind: 'standard', source: own }];
      const { macros, problems } = await list(mine), bad = problems.find((p) => p.module === 'YourMacro'), found = macros.filter((m) => m.module === 'YourMacro');
      if (bad || !found.length) { note.textContent = bad ? `${bad.line ? `Line ${bad.line}: ` : ''}${bad.text}` : 'Start the macro with a line such as Sub MyMacro() and end it with End Sub.'; note.hidden = false; return; }
      if (found.length === 1) return run(mine, `YourMacro.${found[0].name}`, edit);
      picks.replaceChildren(el('span', { textContent: 'Run which one?' }), ...found.map((m) => el('button', { type: 'button', textContent: m.name, onclick: () => run(mine, `YourMacro.${m.name}`, edit) })));
    };
    fill(root, back(), el('p', { className: 'soft', textContent: 'Paste VBA from Excel or write your own. It\'s kept in this browser with this file, and isn\'t saved inside the workbook yet.' }), box, note, picks, el('button', { type: 'button', className: 'primary', textContent: 'Run', onclick: go }));
    box.focus();
  }

  function run(modules, name, from = home) {
    const label = name.split('.').pop(), status = el('p', { className: 'soft', role: 'status' }), out = el('pre', { className: 'code', hidden: true }), started = performance.now();
    const w = start(); running = name; cover(`Running ${label}`);
    const finish = async (r) => {
      running = null; cover(null); w.terminate(); if (worker === w) worker = null;
      await engine.request('deskwork.group', { do: 'end' }).catch(() => {});
      const secs = (performance.now() - started) / 1000, line = r.error?.line && modules.find((m) => m.name === r.error.module)?.source.split(/\r\n|\r|\n/)[r.error.line - 1]?.trim();
      const shownLine = r.error?.line ? r.error.line - (modules.find((m) => m.name === r.error.module)?.source.match(/^(?:Attribute VB_.*(?:\r\n|\r|\n))+/)?.[0].split(/\r\n|\r|\n/).length - 1 || 0) : 0;
      const undo = r.changed ? el('button', { type: 'button', textContent: 'Undo what it did', onclick: async () => {
        const d = await engine.inspect(); if (d.undo?.[0] !== `Macro ${label}`) { undo.replaceWith(el('p', { className: 'soft', textContent: 'The workbook has changed since. Use Undo in the sheet to step back.' })); return; }
        await engine.execute('edit.undo', {}); undo.replaceWith(el('p', { className: 'result', role: 'status', textContent: 'Undone. The workbook is as it was before the macro.' }));
      } }) : null;
      fill(root, back(from), el('h3', { textContent: label }),
        el('p', { className: r.ok ? 'result' : 'problem', role: 'status', textContent: r.ok ? `Finished in ${secs < 10 ? secs.toFixed(1) : Math.round(secs)} seconds${r.changed ? '.' : ' without changing anything.'}` : r.status === 'stopped' ? 'You stopped this macro. What it had already done is still in the workbook.' : r.error?.line ? `Stopped at line ${shownLine} of ${r.error.module}: ${r.error.description}` : r.error?.description ?? r.message ?? 'The macro stopped.' }),
        line ? el('pre', { className: 'code', textContent: line }) : null,
        r.skipped?.length ? el('p', { className: 'warn', textContent: `Skipped, because it isn't available here yet: ${r.skipped.join(', ')}.` }) : null,
        ...(r.files ?? []).map((f) => el('button', { type: 'button', textContent: `Download ${f.name}`, onclick: () => download(f.name, f.bytes) })),
        out.hidden ? null : out, undo, el('button', { type: 'button', textContent: 'Run again', onclick: () => run(modules, name, from) }));
      if (r.save) save();
    };
    let wantsSave = false;
    const answer = { rpc: (m, p) => engine.request(m, p), message: async (text, buttons, title) => ANSWER[await ask(title || label, text, BUTTONS[buttons & 15] ?? BUTTONS[0], Math.min(buttons >> 8 & 3, (BUTTONS[buttons & 15] ?? BUTTONS[0]).length - 1))], input: (text, title, first) => ask(title || label, text, ['OK', 'Cancel'], 0, first ?? '') };
    const hear = { status: (t) => { status.textContent = t; }, print: (t) => { out.hidden = false; out.textContent = (out.textContent + t + '\n').slice(-20000); }, save: () => { wantsSave = true; } };
    w.onmessage = async ({ data }) => {
      if (running !== name || worker !== w) return;
      if (data.tell) return hear[data.tell](...data.args);
      if (data.finished) return finish({ ...data.finished, save: wantsSave });
      if (data.ask) { try { const value = await answer[data.ask](...data.args); w.postMessage({ reply: data.id, value }); } catch (e) { w.postMessage({ reply: data.id, error: e.message || String(e) }); } }
    };
    w.onerror = (e) => { e.preventDefault(); finish({ ok: false, status: 'broken', message: 'The macro stopped unexpectedly.', changed: 1 }); };
    fill(root, el('h3', { textContent: label }), el('p', { className: 'working', textContent: 'Running' }), status, out, el('button', { type: 'button', textContent: 'Stop', onclick: () => finish({ ok: false, status: 'stopped', changed: 1 }) }));
    w.postMessage({ run: { modules, codeNames: project.codeNames, name }, fileName: file()?.name ?? 'Book1.xlsx' });
  }
  return { label: 'Macros', root, open, get busy() { return !!running; } };
}

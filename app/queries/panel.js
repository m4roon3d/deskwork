import { el, fill } from '../side.js';
import { readQueries } from './mashup.js';
import { load, readSource, sources } from './sheet.js';

const quote = (s) => `"${s.replace(/"/g, '""')}"`, id = (s) => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(s) ? s : `#${quote(s)}`);
const CSV = (name, by) => `let\n    Source = Csv.Document(File.Contents(${quote(name)}), [Delimiter = ${by === '\t' ? '"#(tab)"' : quote(by)}, Encoding = 65001]),\n    Headers = Table.PromoteHeaders(Source)\nin\n    Headers\n`, BOOK = (name) => `let\n    Source = Excel.Workbook(File.Contents(${quote(name)}), null, true),\n    Sheet = Source{0}[Data],\n    Headers = Table.PromoteHeaders(Sheet)\nin\n    Headers\n`, TABLE = (name) => `let\n    Source = Excel.CurrentWorkbook(){[Name = ${quote(name)}]}[Content]\nin\n    Source\n`, JSON_ = (name) => `let\n    Source = Json.Document(File.Contents(${quote(name)}))\nin\n    Source\n`;

export function queriesPanel({ engine, inside, file, cover, keep }) {
  const root = el('div', { className: 'pad' }), chosen = new Map();
  let queries = null, seen, worker = null, busy = false, gone = [], renamed = {};
  const members = () => queries.map((q) => ({ name: q.name, source: q.source })), remember = () => { keep('queries', { set: queries.filter((q) => q.edited).map(({ name, source }) => ({ name, source })), gone, renamed }); keep('tables', Object.fromEntries(queries.filter((q) => q.table && q.table !== q.filled).map((q) => [q.name, q.table]))); };

  async function open() {
    if (busy) return; const f = file(); if (queries && seen === f?.id) return home();
    fill(root, el('p', { className: 'soft', textContent: 'Looking for queries' })); seen = f?.id; let found = [], broken = false;
    try { found = f?.bytes && /\.(xlsx|xlsm|xltx|xlsb)$/i.test(f.name) ? await readQueries(f.bytes.slice(0)) : []; } catch (e) { console.error(e); broken = true; }
    // What the file holds, then what was changed here since.
    const patch = keep('queries') ?? { set: [] }, tables = { ...inside.now.own.tables, ...keep('tables') }; gone = patch.gone ?? []; renamed = patch.renamed ?? {};
    queries = found.filter((q) => !gone.includes(q.name)).map((q) => { const now = renamed[q.name] ?? q.name; return { ...q, name: now, filled: q.table }; });
    for (const q of patch.set) { const have = queries.find((x) => x.name === q.name); if (have) Object.assign(have, q, { edited: true }); else queries.push({ ...q, edited: true }); }
    for (const q of queries) q.table = tables[q.name] ?? q.table ?? null;
    home(broken);
  }
  /** Runs one query. Files it reads are asked for here, because a browser only opens files people choose. */
  function work(job, status) {
    worker?.terminate(); const w = worker = new Worker('queries/worker.js', { type: 'module' });
    const answer = { names: async () => (await sources(engine)).map((s) => s.name), table: (n) => readSource(engine, n), file: (path) => choose(path, status) };
    return new Promise((ok, no) => {
      w.onmessage = async ({ data }) => { if (data.done) { w.terminate(); ok(data.done); } else if (data.failed) { w.terminate(); no(Object.assign(new Error(data.failed.text), data.failed)); } else if (data.ask) { try { w.postMessage({ reply: data.id, value: await answer[data.ask](...data.args) }); } catch (e) { w.postMessage({ reply: data.id, error: e.message }); } } };
      w.onerror = (e) => { e.preventDefault(); no(new Error('Queries couldn\'t start in this browser.')); }; w.stop = () => { w.terminate(); no(Object.assign(new Error('Stopped.'), { stopped: true })); };
      w.postMessage({ ...job, members: members(), locale: navigator.language });
    });
  }
  async function choose(path, status) {
    const name = path.split(/[\\/]/).pop(), have = chosen.get(path) ?? chosen.get(name); if (have) { try { return await have.arrayBuffer(); } catch { chosen.delete(path); chosen.delete(name); } }
    return new Promise((ok, no) => {
      const pick = el('input', { type: 'file', id: 'query-file', onchange: async () => { const f = pick.files[0]; if (!f) return; chosen.set(path, f); status.replaceChildren(el('p', { className: 'working', textContent: 'Working' })); ok(await f.arrayBuffer()); } });
      status.replaceChildren(el('p', {}, 'This query reads ', el('strong', { textContent: path }), '. Choose that file to go on.'), pick, el('button', { type: 'button', className: 'quiet', textContent: 'Cancel', onclick: () => no(new Error('The file wasn\'t chosen.')) }));
    });
  }
  const back = (to = home) => el('button', { type: 'button', className: 'quiet', textContent: 'Back to queries', onclick: () => { worker?.terminate(); busy = false; to(); } });
  const explain = (e) => `${e.message}${e.detail ? ` (${e.detail})` : ''}`;

  async function home(broken) {
    const d = await engine.inspect(), tables = d.sheets.flatMap((s) => s.tables.map((t) => [t.name, s.name])), where = (q) => tables.find(([t]) => t === q.table);
    for (const q of queries) if (q.table && !where(q)) q.table = null;
    const rows = queries.map((q) => { const said = el('div', { className: 'said' }), to = where(q); q.said = said; return el('li', { className: 'stacked' }, el('div', { className: 'group' }, el('button', { type: 'button', className: 'quiet name', textContent: q.name, title: 'Open', onclick: () => edit(q) }), el('button', { type: 'button', textContent: q.table ? 'Refresh' : 'Load to a sheet', onclick: () => refresh([q]) })), el('p', { className: 'soft', textContent: to ? `Fills the table ${q.table} on ${to[1]}` : 'Not on a sheet' }), said); });
    const loaded = queries.filter((q) => q.table);
    fill(root, broken ? el('p', { className: 'problem', textContent: 'The queries in this workbook couldn\'t be read. They stay in the file when you save.' }) : !queries.length ? el('p', { textContent: 'This workbook has no queries. A query brings in data from a table or a file, cleans it up, and can be refreshed.' }) : null,
      loaded.length > 1 ? el('button', { type: 'button', className: 'primary', textContent: 'Refresh all', onclick: () => refresh(loaded) }) : null, queries.length ? el('ul', { className: 'plain' }, ...rows) : null, el('button', { type: 'button', textContent: 'New query', onclick: create }));
  }
  async function refresh(list, done) {
    if (busy) return; busy = true; let changed = false;
    for (const q of list) {
      const said = q.said; said.replaceChildren(el('p', { className: 'working', textContent: 'Working' }), el('button', { type: 'button', className: 'quiet', textContent: 'Stop', onclick: () => worker?.stop() }));
      try {
        const grid = await work({ name: q.name }, said); cover(`Loading ${q.name}`); const r = await load(engine, q.name, grid, q.table); q.table = r.table; changed = true;
        said.replaceChildren(el('p', { className: 'result', role: 'status', textContent: `${r.rows.toLocaleString()} ${r.rows === 1 ? 'row' : 'rows'} in ${r.table} on ${r.sheet}.` }), ...(grid.errors ? [el('p', { className: 'warn', textContent: `${grid.errors.toLocaleString()} ${grid.errors === 1 ? 'value' : 'values'} couldn't be worked out and ${grid.errors === 1 ? 'was' : 'were'} left empty. First: row ${grid.first.row}, ${grid.first.column}: ${grid.first.text}${grid.first.detail ? ` ${grid.first.detail}` : ''}` })] : []));
      } catch (e) { said.replaceChildren(el('p', { className: 'problem', role: 'alert', textContent: explain(e) })); if (e.stopped) { busy = false; cover(null); return; } }
      cover(null);
    }
    busy = false; if (changed) { remember(); const texts = new Map(list.map((q) => [q, [...q.said.childNodes]])); if (done) done(); else { await home(); for (const [q, nodes] of texts) q.said.replaceChildren(...nodes); } }
  }
  async function create() {
    const list = await sources(engine), name = el('input', { type: 'text', id: 'query-name', value: unused('Query1') }), pick = el('input', { type: 'file', id: 'query-source', accept: '.csv,.tsv,.txt,.json,.xlsx,.xlsm', onchange: async () => { const f = pick.files[0]; if (!f) return; chosen.set(f.name, f); const head = /\.(csv|tsv|txt)$/i.test(f.name) ? (await f.slice(0, 4000).text()).split(/\r?\n/)[0] : '', by = [',', ';', '\t', '|'].sort((a, b) => head.split(b).length - head.split(a).length)[0]; add(f.name.replace(/\.[^.]+$/, ''), /\.json$/i.test(f.name) ? JSON_(f.name) : /\.xls/i.test(f.name) ? BOOK(f.name) : CSV(f.name, by)); } });
    const add = (base, source) => { const q = { name: unused(base), source, table: null, edited: true }; queries.push(q); remember(); edit(q); };
    fill(root, back(), el('h3', { textContent: 'Where is the data?' }), list.length ? el('ul', { className: 'plain' }, ...list.map((s) => el('li', {}, el('span', {}, s.name, el('small', { textContent: ` ${s.sheet}` })), el('button', { type: 'button', textContent: 'Use', onclick: () => add(`${s.name} query`, TABLE(s.name)) })))) : el('p', { className: 'soft', textContent: 'To use cells from this workbook, make them a table first: select them and choose Insert, Table.' }),
      el('label', { htmlFor: 'query-source', textContent: 'A CSV, Excel or JSON file' }), pick, el('button', { type: 'button', textContent: 'Start with empty code', onclick: () => add('Query1', 'let\n    Source = ""\nin\n    Source\n') }));
  }
  const unused = (base) => { let n = base, i = 2; while (queries.some((q) => q.name.toLowerCase() === n.toLowerCase())) n = `${base.replace(/\d+$/, '')}${i++}`; return n; };

  function edit(q) {
    const box = el('textarea', { className: 'code', rows: 12, spellcheck: false, value: q.source, oninput: () => { q.source = box.value; q.edited = true; stale.hidden = false; remember(); } }); box.setAttribute('aria-label', 'Query code'); box.autocapitalize = 'off';
    const note = el('div', { role: 'status' }), table = el('div', { className: 'preview', tabIndex: 0 }), stepsBox = el('select', { id: 'step', onchange: () => look(stepsBox.value) }), pickStep = el('div', { className: 'row wrap', hidden: true }, el('label', { htmlFor: 'step', textContent: 'Show step' }), stepsBox), stale = el('p', { className: 'soft', hidden: true, textContent: 'The code has changed since this preview.' });
    const name = el('input', { type: 'text', id: 'q-name', value: q.name, onchange: () => { const to = name.value.trim(); if (to && to !== q.name && !queries.some((x) => x !== q && x.name === to)) { const from = q.name; for (const x of queries) if (x !== q) { const next = x.source.replaceAll(id(from), id(to)); if (next !== x.source) { x.source = next; x.edited = true; } } const first = Object.keys(renamed).find((k) => renamed[k] === from) ?? (q.filled !== undefined ? from : null); if (first) renamed = { ...renamed, [first]: to }; q.name = to; q.edited = true; remember(); } else name.value = q.name; } });
    async function look(step) {
      if (busy) return; busy = true; stale.hidden = true; note.replaceChildren(el('p', { className: 'working', textContent: 'Working' }), el('button', { type: 'button', className: 'quiet', textContent: 'Stop', onclick: () => worker?.stop() }));
      try {
        const r = await work({ name: q.name, source: q.source, step, preview: true }, note), names = r.steps; note.replaceChildren(el('p', { className: 'soft', textContent: `${r.total.toLocaleString()} ${r.total === 1 ? 'row' : 'rows'}, ${r.headers.length} ${r.headers.length === 1 ? 'column' : 'columns'}${r.total > r.rows.length ? `. Showing the first ${r.rows.length}.` : ''}` }));
        pickStep.hidden = names.length < 2; stepsBox.replaceChildren(...names.map((n) => el('option', { value: n, textContent: n, selected: n === (step ?? names.at(-1)) })));
        table.replaceChildren(el('table', {}, el('thead', {}, el('tr', {}, ...r.headers.map((h) => el('th', { scope: 'col', textContent: h })))), el('tbody', {}, ...r.rows.map((row) => el('tr', {}, ...row.map((v) => (v === null ? el('td', { className: 'none', textContent: 'null' }) : typeof v === 'object' ? el('td', { className: 'bad', textContent: 'Error', title: v.error }) : el('td', { textContent: v }))))))));
      } catch (e) { note.replaceChildren(el('p', { className: 'problem', role: 'alert', textContent: explain(e) })); if (e.line) { const at = q.source.split('\n').slice(0, e.line - 1).join('\n').length + (e.line > 1 ? 1 : 0); box.setSelectionRange(at, at + (q.source.split('\n')[e.line - 1]?.length ?? 0)); } }
      busy = false;
    }
    q.said = note;
    fill(root, back(), el('label', { htmlFor: 'q-name', textContent: 'Query name' }), name, pickStep, table, stale, note, el('div', { className: 'row wrap' }, el('button', { type: 'button', textContent: 'Update preview', onclick: () => look() }), el('button', { type: 'button', className: 'primary', textContent: q.table ? 'Refresh the sheet' : 'Load to a sheet', onclick: (e) => refresh([q], () => { e.target.textContent = 'Refresh the sheet'; }) })),
      el('h3', { textContent: 'Code' }), box, el('p', { className: 'soft', textContent: 'Your changes are saved in the workbook when you press Save. Excel lists its queries under Data, Queries & Connections.' }),
      el('button', { type: 'button', className: 'quiet', textContent: 'Delete this query', onclick: () => { queries = queries.filter((x) => x !== q); const first = Object.keys(renamed).find((k) => renamed[k] === q.name); if (first) { const { [first]: _, ...rest } = renamed; renamed = rest; gone = [...gone, first]; } else if (q.filled !== undefined) gone = [...gone, q.name]; remember(); home(); } }));
    look();
  }
  /** The file holds the changes now, apart from any query that still has a mistake in it. */
  const saved = () => { if (!queries) return; const left = keep('queries')?.set ?? []; gone = []; renamed = keep('queries')?.renamed ?? {}; seen = file()?.id; for (const q of queries) { q.edited = left.some((x) => x.name === q.name); if (!q.edited) q.filled ??= null; } };
  return { label: 'Queries', root, open, saved, get busy() { return busy; } };
}

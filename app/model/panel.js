import { el, fill } from '../side.js';
import { load, readSource, sources } from '../queries/sheet.js';
import { AGGREGATES, dax, excelModel, field, isNumber, suggest, toColumns } from './data.js';

const EMPTY = { tables: [], relationships: [], measures: [], pivots: [] };
const select = (label, options, props = {}) => { const s = el('select', props, ...options.map(([value, text]) => el('option', { value, textContent: text ?? value }))); s.setAttribute('aria-label', label); return s; };
const shownNumber = (v, kind) => (v === null || v === undefined ? 'blank' : kind === 'date' ? new Date((v - 25569) * 864e5).toLocaleDateString(undefined, { timeZone: 'UTC' }) : typeof v === 'number' ? v.toLocaleString(undefined, { maximumFractionDigits: 4 }) : String(v));

export function modelPanel({ engine, inside, file, cover, keep }) {
  const root = el('div', { className: 'pad' }), data = new Map();
  let plan = null, seen, worker = null, n = 0, waiting = new Map(), busy = false, totals = new Map(), problems = [], inExcel = null, notice = null;
  const save = () => keep('model', { ...plan, tables: plan.tables.map(({ name, from }) => ({ name, from })) });
  function ask(message, transfer = []) {
    if (!worker) { worker = new Worker('model/worker.js', { type: 'module' }); worker.onmessage = ({ data: d }) => { const w = waiting.get(d.id); waiting.delete(d.id); if (w) 'error' in d ? w[1](new Error(d.error)) : w[0](d.ok); }; worker.onerror = (e) => { e.preventDefault(); stop('The data model couldn\'t start in this browser.'); }; }
    return new Promise((ok, no) => { waiting.set(++n, [ok, no]); worker.postMessage({ id: n, ...message }, transfer); });
  }
  const stop = (why = 'Stopped.') => { worker?.terminate(); worker = null; for (const [, no] of waiting.values()) no(new Error(why)); waiting = new Map(); };

  async function open() {
    if (busy) return; const f = file(); if (plan && seen === f?.id) return refreshHome();
    fill(root, el('p', { className: 'soft', textContent: 'Opening the data model' })); plan = plan && seen === undefined ? plan : { ...EMPTY, ...structuredClone(keep('model') ?? inside.now.own.model ?? {}) }; seen = f?.id; data.clear();
    inExcel = f?.bytes && /\.xls[xmb]$/i.test(f.name) ? await excelModel(f.bytes.slice(0)).catch(() => null) : null;
    if (plan.tables.some((t) => t.from === 'excel') && inExcel) await openExcel(true).catch((e) => { notice = e.message; });
    await refreshHome();
  }
  /** Reads the model Excel saved in this workbook. */
  async function openExcel(again = false) {
    const m = await ask({ open: inExcel.slice().buffer }); for (const t of m.tables) data.set(t.name, t.columns); if (again) return;
    plan.tables = [...plan.tables.filter((t) => !m.tables.some((x) => x.name === t.name)), ...m.tables.map((t) => ({ name: t.name, from: 'excel' }))]; plan.relationships.push(...m.relationships); plan.measures.push(...m.measures.filter((x) => !plan.measures.some((y) => y.name === x.name)).map((x) => ({ ...x, table: data.has(x.table) ? x.table : null }))); save();
  }
  /** Reads the sheets again and gives the engine the whole model. */
  async function sync() {
    for (const t of plan.tables) if (t.from !== 'excel') { try { data.set(t.name, toColumns(await readSource(engine, t.name))); t.gone = false; } catch { data.delete(t.name); t.gone = true; } }
    const have = plan.tables.filter((t) => data.has(t.name)), known = (t, c) => data.get(t)?.some((x) => x.name === c);
    const r = await ask({ send: { do: 'set', tables: have.map((t) => ({ name: t.name, columns: data.get(t.name) })), relationships: plan.relationships.filter((x) => known(x.from_table, x.from_column) && known(x.to_table, x.to_column)), measures: [...plan.measures, ...implicit()].map((m) => ({ ...m, table: data.has(m.table) ? m.table : null })) } });
    totals = new Map(r.measures.map((m) => [m.name, m])); problems = r.problems.filter((p) => p.severity === 'error' || p.relationship !== null);
  }
  const implicit = () => { const out = new Map(); for (const p of plan.pivots) for (const v of p.values) if (v.column && !plan.measures.some((m) => m.name === v.name)) out.set(v.name, { name: v.name, table: v.table, formula: `${AGGREGATES[v.how]}(${dax(v.table, v.column)})` }); return [...out.values()]; };
  const working = (text) => fill(root, el('p', { className: 'working', role: 'status', textContent: text }), el('button', { type: 'button', textContent: 'Stop', onclick: () => stop() }));
  const go = async (text, job, then = home) => { if (busy) return; busy = true; working(text); try { await job(); notice = null; } catch (e) { notice = e.message; } busy = false; cover(null); return then(); };
  const refreshHome = () => (plan.tables.length ? go('Working out the model', sync) : home());
  const back = (to = home) => el('button', { type: 'button', className: 'quiet', textContent: 'Back to the model', onclick: to });
  const line = (text, soft, ...buttons) => el('li', {}, el('span', {}, text, soft ? el('small', { textContent: soft }) : null), ...buttons);
  const quiet = (textContent, onclick) => el('button', { type: 'button', className: 'quiet', textContent, onclick });
  const block = (title, add, ...kids) => el('section', {}, el('div', { className: 'group' }, el('h3', { textContent: title }), add), ...kids.filter(Boolean));

  function home() {
    const good = plan.tables.filter((t) => data.has(t.name)), pairs = good.length > 1 ? suggest(good.map((t) => ({ name: t.name, columns: data.get(t.name) })), plan.relationships) : [], drop = (list, x) => () => { plan[list] = plan[list].filter((y) => y !== x); save(); refreshHome(); };
    fill(root, notice ? el('p', { className: 'problem', role: 'alert', textContent: notice }) : null,
      !plan.tables.length ? el('p', { textContent: 'A data model links several tables, so one PivotTable can use them all, with measures written in DAX.' }) : null,
      inExcel && !plan.tables.some((t) => t.from === 'excel') ? el('div', { className: 'notice' }, el('p', { textContent: 'This workbook has a data model made in Excel.' }), el('button', { type: 'button', textContent: 'Open it', onclick: () => go('Reading Excel\'s data model', async () => { await openExcel(); await sync(); }) })) : null,
      block('Tables', quiet('Add', addTables), plan.tables.length ? el('ul', { className: 'plain' }, ...plan.tables.map((t) => line(t.name, t.gone ? 'This table is no longer in the workbook' : ` ${(data.get(t.name)?.[0]?.values.length ?? 0).toLocaleString()} rows${t.from === 'excel' ? ', from Excel\'s model' : ''}`, quiet('Remove', () => { plan.tables = plan.tables.filter((x) => x !== t); plan.relationships = plan.relationships.filter((r) => r.from_table !== t.name && r.to_table !== t.name); data.delete(t.name); save(); refreshHome(); })))) : null),
      good.length > 1 ? block('Relationships', quiet('Add', addRelationship), plan.relationships.length ? el('ul', { className: 'plain' }, ...plan.relationships.map((r) => line(`${field(r.from_table, r.from_column)} to ${field(r.to_table, r.to_column)}`, r.inactive ? 'Not active' : null, quiet('Remove', drop('relationships', r))))) : el('p', { className: 'soft', textContent: 'Tables that aren\'t linked can\'t filter each other.' }),
        ...pairs.map(({ score, ...s }) => el('div', { className: 'group' }, el('span', { textContent: `${field(s.from_table, s.from_column)} matches ${field(s.to_table, s.to_column)}` }), el('button', { type: 'button', textContent: 'Link', onclick: () => { plan.relationships.push(s); save(); refreshHome(); } }))), ...problems.map((p) => el('p', { className: 'warn', textContent: p.text }))) : null,
      good.length ? block('Measures', quiet('Add', () => editMeasure()), plan.measures.length ? el('ul', { className: 'plain' }, ...plan.measures.map((m) => { const t = totals.get(m.name); return line(m.name, t?.error ? ` ${t.error}` : t ? ` ${shownNumber(t.value, t.kind)}` : null, quiet('Edit', () => editMeasure(m))); })) : el('p', { className: 'soft', textContent: 'A measure is a total you define once, such as Revenue = SUMX(Sales, Sales[Qty] * RELATED(Products[Price])).' })) : null,
      good.length ? block('PivotTables', null, plan.pivots.length ? el('ul', { className: 'plain' }, ...plan.pivots.map((p) => line(p.name, p.table ? ` On a sheet as ${p.table}` : ' Not on a sheet', quiet('Open', () => editPivot(p)), p.table ? el('button', { type: 'button', textContent: 'Refresh', onclick: () => go(`Refreshing ${p.name}`, async () => { await sync(); await place(p); }) }) : null))) : null,
        el('button', { type: 'button', className: 'primary', textContent: 'New PivotTable', onclick: () => { const p = { name: unused('Pivot 1', plan.pivots), rows: [], columns: [], values: [], filters: [] }; plan.pivots.push(p); editPivot(p); } })) : null,
      plan.tables.length ? el('button', { type: 'button', textContent: 'Read the sheets again', onclick: refreshHome }) : null, plan.tables.length ? el('p', { className: 'soft', textContent: 'The model is saved in the workbook when you press Save, and opens again here. Excel doesn\'t show it, but keeps it.' }) : null);
  }
  const unused = (base, list) => { let name = base, i = 2; while (list.some((x) => x.name.toLowerCase() === name.toLowerCase())) name = `${base.replace(/ ?\d+$/, '')} ${i++}`; return name; };

  async function addTables() {
    const list = (await sources(engine)).filter((s) => s.table && !plan.tables.some((t) => t.name === s.name)), boxes = list.map((s) => el('input', { type: 'checkbox', value: s.name, checked: true }));
    fill(root, back(), el('h3', { textContent: 'Add tables from this workbook' }), list.length ? el('div', { className: 'models' }, ...list.map((s, i) => el('label', { className: 'check' }, boxes[i], el('span', {}, s.name, el('small', { textContent: s.sheet }))))) : el('p', { textContent: 'Every table in this workbook is already in the model. To add more data, select it in a sheet and choose Insert, Table, or load a query.' }),
      list.length ? el('button', { type: 'button', className: 'primary', textContent: 'Add to the model', onclick: () => { plan.tables.push(...boxes.filter((b) => b.checked).map((b) => ({ name: b.value, from: 'sheet' }))); save(); refreshHome(); } }) : null);
  }
  function addRelationship() {
    const all = [...data].flatMap(([t, cols]) => cols.map((c) => [JSON.stringify([t, c.name]), field(t, c.name)])), from = select('The table with many rows for each value', all), to = select('The table with one row for each value', all), note = el('p', { className: 'problem', role: 'alert', hidden: true });
    fill(root, back(), el('h3', { textContent: 'Link two tables' }), el('p', { textContent: 'The column with many rows for each value, such as the product on each sale' }), from, el('p', { textContent: 'The matching column where each value appears once, such as the product list' }), to, note, el('button', { type: 'button', className: 'primary', textContent: 'Link', onclick: () => {
      const [ft, fc] = JSON.parse(from.value), [tt, tc] = JSON.parse(to.value), values = data.get(tt).find((c) => c.name === tc).values, say = (t) => { note.textContent = t; note.hidden = false; };
      if (ft === tt) return say('Choose columns from two different tables.'); if (new Set(values).size !== values.length) return say(`${field(tt, tc)} has the same value more than once. Each value must appear once on that side.`);
      plan.relationships.push({ from_table: ft, from_column: fc, to_table: tt, to_column: tc, inactive: plan.relationships.some((r) => !r.inactive && r.from_table === ft && r.to_table === tt) }); save(); refreshHome();
    } }));
  }
  function editMeasure(m) {
    const name = el('input', { type: 'text', id: 'm-name', value: m?.name ?? unused('Measure 1', plan.measures) }), box = el('textarea', { className: 'code', rows: 6, spellcheck: false, value: m?.formula ?? '' }), table = select('Table the measure belongs to', plan.tables.map((t) => [t.name])), note = el('p', { role: 'status', hidden: true }); box.setAttribute('aria-label', 'DAX formula'); if (m?.table) table.value = m.table;
    const fields = select('Insert a column', [['', 'Insert a column'], ...[...data].flatMap(([t, c]) => c.map((x) => [dax(t, x.name), field(t, x.name)])), ...plan.measures.filter((x) => x !== m).map((x) => [`[${x.name}]`, `[${x.name}]`])], { onchange: () => { box.setRangeText(fields.value, box.selectionStart, box.selectionEnd, 'end'); fields.value = ''; box.focus(); } });
    const check = async () => { const formula = box.value.trim().replace(/^[^=[\]()'"]+:=/, ''); note.hidden = false; try { const r = await ask({ send: { do: 'evaluate', formula } }); note.className = r.table ? 'problem' : 'result'; note.textContent = r.table ? 'This gives a table. A measure must give one value.' : `Total: ${shownNumber(r.value, r.kind)}`; return !r.table && formula; } catch (e) { note.className = 'problem'; note.textContent = e.message; return false; } };
    fill(root, back(), el('label', { htmlFor: 'm-name', textContent: 'Measure name' }), name, el('label', {}, 'Table ', table), box, fields, note, el('div', { className: 'row wrap' }, el('button', { type: 'button', textContent: 'Check', onclick: check }), el('button', { type: 'button', className: 'primary', textContent: 'Save measure', onclick: async () => { const formula = await check(), to = name.value.trim(); if (!formula || !to) return; if (plan.measures.some((x) => x !== m && x.name.toLowerCase() === to.toLowerCase())) { note.className = 'problem'; note.textContent = 'Another measure has that name.'; return; } if (m) { for (const p of plan.pivots) for (const v of p.values) if (v.name === m.name && !v.column) v.name = to; Object.assign(m, { name: to, formula, table: table.value }); } else plan.measures.push({ name: to, formula, table: table.value }); save(); refreshHome(); } }), m ? quiet('Delete', () => { plan.measures = plan.measures.filter((x) => x !== m); for (const p of plan.pivots) p.values = p.values.filter((v) => v.name !== m.name || v.column); save(); refreshHome(); }) : null)); box.focus();
  }

  const layout = (p) => ({ name: p.name, source: p.values[0].name, values: p.values.map((v) => v.name), row_fields: p.rows, column_fields: p.columns, filters: p.filters.map((f) => ({ field: f.field, allowed: f.allowed.map((v) => (f.date && v !== null ? { $dateTime: v } : v)) })), layout: 'tabular', row_subtotals: p.rows.length > 1, grand_totals: true, source_table: baseTable(p) });
  /** The table whose rows the pivot walks: the one that reaches every field through relationships. */
  function baseTable(p) {
    const used = [...new Set([...p.rows, ...p.columns, ...p.filters.map((f) => f.field)].map((f) => f.slice(0, f.lastIndexOf('['))))], reach = (t) => { const seenTables = new Set([t]); for (let more = true; more;) { more = false; for (const r of plan.relationships) if (!r.inactive && seenTables.has(r.from_table) && !seenTables.has(r.to_table)) { seenTables.add(r.to_table); more = true; } } return seenTables; };
    const home = p.values.map((v) => v.table ?? plan.measures.find((m) => m.name === v.name)?.table).filter(Boolean); return [...home, ...data.keys()].find((t) => data.has(t) && used.every((u) => reach(t).has(u))) ?? home[0] ?? null;
  }
  const run = async (p) => { const r = await ask({ send: { do: 'pivot', pivot: layout(p) } }); const named = r.headers.map((h) => (/^.+\[(.+)\]$/.exec(h)?.[1]) ?? h), heads = named.map((h, i) => (named.indexOf(h) !== i ? r.headers[i] : h)); return { ...r, headers: heads, labels: p.rows.length }; };
  async function place(p) { const g = await run(p); cover(`Loading ${p.name}`); const done = await load(engine, p.name, { headers: g.headers, rows: g.rows.map((r) => r.map((v, i) => (i < g.labels && v === null && !r.slice(0, i).includes('Grand Total') && i > 0 ? 'Total' : v))), formats: g.kinds.map((k, i) => (k === 'date' ? 'Short Date' : formatOf(p, g, i))) }, p.table); p.table = done.table; save(); cover(null); return done; }
  const formatOf = (p, g, i) => { if (i < g.labels) return null; const v = p.values[(i - g.labels) % p.values.length], m = plan.measures.find((x) => x.name === v?.name); return /%/.test(m?.format ?? '') || /^\s*DIVIDE\b/i.test(m?.formula ?? '') && /ALL/i.test(m?.formula) ? '[%]' : null; };

  function editPivot(p) {
    const fields = [...data].flatMap(([t, c]) => c.map((x) => ({ key: field(t, x.name), t, c: x }))), view = el('div', { className: 'preview', tabIndex: 0 }), note = el('div', { role: 'status' });
    const name = el('input', { type: 'text', id: 'p-name', value: p.name, onchange: () => { if (name.value.trim()) { p.name = name.value.trim(); save(); } } });
    const chip = (text, gone) => el('button', { type: 'button', className: 'chip', textContent: text, title: 'Remove', onclick: () => { gone(); save(); editPivot(p); } });
    const zone = (title, key) => el('div', { className: 'zone' }, el('strong', { textContent: title }), ...p[key].map((f) => chip(f, () => { p[key] = p[key].filter((x) => x !== f); })), select(`Add a field to ${title}`, [['', 'Add a field'], ...fields.filter((f) => !p.rows.includes(f.key) && !p.columns.includes(f.key)).map((f) => [f.key])], { onchange: (e) => { p[key].push(e.target.value); save(); editPivot(p); } }));
    const values = el('div', { className: 'zone' }, el('strong', { textContent: 'Values' }), ...p.values.map((v) => chip(v.name, () => { p.values = p.values.filter((x) => x !== v); })), select('Add a value', [['', 'Add a value'], ...plan.measures.filter((m) => !p.values.some((v) => v.name === m.name) && !totals.get(m.name)?.error).map((m) => [JSON.stringify({ name: m.name }), m.name]), ...fields.flatMap((f) => (isNumber(f.c) ? Object.keys(AGGREGATES) : ['Count']).map((how) => [JSON.stringify({ name: `${how} of ${f.c.name}`, table: f.t, column: f.c.name, how }), `${how} of ${f.key}`]))], { onchange: async (e) => { const v = JSON.parse(e.target.value); if (!p.values.some((x) => x.name === v.name)) p.values.push(v); save(); if (v.column) await go('Working out the model', sync, () => editPivot(p)); else editPivot(p); } }));
    const filters = el('div', { className: 'zone' }, el('strong', { textContent: 'Filters' }), ...p.filters.map((f) => { const col = fields.find((x) => x.key === f.field)?.c, all = col ? [...new Set(col.values)].sort((a, b) => (a === null) - (b === null) || (a < b ? -1 : 1)).slice(0, 300) : [];
      return el('details', { open: f.allowed.length === all.length }, el('summary', { textContent: `${f.field}: ${f.allowed.length === all.length ? 'all' : `${f.allowed.length} of ${all.length}`}` }), el('div', { className: 'picks' }, ...all.map((v) => el('label', { className: 'check' }, el('input', { type: 'checkbox', checked: f.allowed.includes(v), onchange: (e) => { f.allowed = e.target.checked ? [...f.allowed, v] : f.allowed.filter((x) => x !== v); save(); look(); } }), shownNumber(v, col.kind)))), quiet('Remove filter', () => { p.filters = p.filters.filter((x) => x !== f); save(); editPivot(p); })); }),
      select('Add a filter', [['', 'Add a field'], ...fields.filter((f) => !p.filters.some((x) => x.field === f.key)).map((f) => [f.key])], { onchange: (e) => { const f = fields.find((x) => x.key === e.target.value); p.filters.push({ field: f.key, date: f.c.kind === 'date', allowed: [...new Set(f.c.values)].slice(0, 300) }); save(); editPivot(p); } }));
    async function look() {
      if (!p.values.length) { note.replaceChildren(el('p', { className: 'soft', textContent: 'Add a value to see the PivotTable.' })); return; }
      try { const g = await run(p); note.replaceChildren(g.rows.length > 200 ? el('p', { className: 'soft', textContent: `Showing the first 200 of ${g.rows.length.toLocaleString()} rows.` }) : ''); view.replaceChildren(el('table', {}, el('thead', {}, el('tr', {}, ...g.headers.map((h) => el('th', { scope: 'col', textContent: h })))), el('tbody', {}, ...g.rows.slice(0, 200).map((r) => el('tr', { className: r.slice(0, g.labels).some((v, i) => i > 0 && v === null) || r[0] === 'Grand Total' ? 'sum' : '' }, ...r.map((v, i) => el('td', { className: typeof v === 'number' && i >= g.labels ? 'num' : '', textContent: v === null ? '' : shownNumber(v, i < g.labels && g.kinds[i] === 'whole' ? 'text' : g.kinds[i]).replace(i < g.labels && g.kinds[i] === 'whole' ? /,/g : /$^/, '') }))))))); }
      catch (e) { view.replaceChildren(); note.replaceChildren(el('p', { className: 'problem', role: 'alert', textContent: e.message })); }
    }
    fill(root, back(), notice ? el('p', { className: 'problem', textContent: notice }) : null, el('label', { htmlFor: 'p-name', textContent: 'PivotTable name' }), name, zone('Rows', 'rows'), zone('Columns', 'columns'), values, filters, view, note, el('div', { className: 'row wrap' }, el('button', { type: 'button', className: 'primary', textContent: p.table ? 'Refresh the sheet' : 'Put on a sheet', disabled: !p.values.length, onclick: async (e) => { const b = e.target; if (busy) return; busy = true; try { const r = await place(p); note.replaceChildren(el('p', { className: 'result', textContent: `${p.name} is on ${r.sheet}.` })); b.textContent = 'Refresh the sheet'; } catch (err) { note.replaceChildren(el('p', { className: 'problem', role: 'alert', textContent: err.message })); } busy = false; cover(null); } }), quiet('Delete', () => { plan.pivots = plan.pivots.filter((x) => x !== p); save(); home(); })));
    look();
  }
  const saved = () => { seen = file()?.id; };
  return { label: 'Data model', root, open, saved, get busy() { return busy; } };
}

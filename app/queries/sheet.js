// Moves query data between the workbook and the query runner.
import { areaText, parseArea, quoteSheet, splitSheet } from '../macros/refs.js';
const batch = async (engine, requests) => { const out = await engine.request('deskwork.batch', { requests }); return out.map((r) => { if ('error' in r) throw new Error(String(r.error).replace(/^invalid parameters for `[^`]*`: /, '')); return r.ok; }); };
/** Tables and named ranges a query can read, by name. */
export async function sources(engine) {
  const d = await engine.inspect(), out = [];
  for (const s of d.sheets) for (const t of s.tables) out.push({ name: t.name, sheet: s.name, range: t.range, table: t });
  for (const n of d.names) { const { sheet, ref } = splitSheet(n.refersTo.replace(/^=/, '').replace(/\$/g, '')); if (sheet && parseArea(ref) && !/^_/.test(n.name)) out.push({ name: n.name, sheet, range: ref }); }
  return out;
}
export async function readSource(engine, name) {
  const s = (await sources(engine)).find((x) => x.name === name); if (!s) throw new Error(`This workbook has no table or name called ${name}.`);
  const a = parseArea(s.range), body = s.table ? { ...a, r1: a.r1 + 1, r2: a.r2 - (s.table.totals ? 1 : 0) } : a, headers = s.table ? s.table.columns : Array.from({ length: a.c2 - a.c1 + 1 }, (_, i) => `Column${i + 1}`), values = [], shown = [];
  const step = Math.max(1, Math.floor(200000 / headers.length));
  for (let r = body.r1; r <= body.r2; r += step) { const params = { sheet: s.sheet, range: areaText({ ...body, r1: r, r2: Math.min(body.r2, r + step - 1) }) }, [v, f] = await batch(engine, [{ method: 'sheet.read', params }, { method: 'sheet.read', params: { ...params, formatted: true } }]); values.push(...v.values); shown.push(...f.values); }
  return { headers, values, shown };
}
const safeName = (n, taken) => { let base = n.replace(/[^\p{L}\p{N}_.]/gu, '_').replace(/^(?=[\d.])/, '_') || 'Query', t = base, i = 2; if (/^[A-Z]{1,3}\d+$|^[RC]$/i.test(t)) t = base = `_${base}`; while (taken.some((x) => x.toLowerCase() === t.toLowerCase())) t = `${base}_${i++}`; return t; };
const sheetName = (n, taken) => { const base = n.replace(/[\\/?*[\]:]/g, ' ').replace(/^'+|'+$/g, '').slice(0, 28).trim() || 'Query'; let t = base, i = 2; while (taken.some((x) => x.toLowerCase() === t.toLowerCase())) t = `${base} ${i++}`; return t; };
/** Puts a result on a sheet: into the table it filled before, or into a new table on a new sheet. One undo step. */
export async function load(engine, name, grid, into) {
  const d = await engine.inspect(), rows = Math.max(1, grid.rows.length), width = grid.headers.length; if (!width) throw new Error('This query has no columns to put on a sheet.'); if (rows > 1048575) throw new Error('That\'s more rows than a sheet can hold.');
  const old = into && d.sheets.flatMap((s) => s.tables.map((t) => ({ sheet: s.name, used: parseArea(s.usedRange ?? 'A1'), ...t }))).find((t) => t.name === into);
  await engine.request('deskwork.group', { do: 'begin', label: `Load ${name}` });
  try {
    let sheet, at, table;
    if (old) {
      const a = parseArea(old.range); sheet = old.sheet; table = old.name; at = { r1: a.r1, c1: a.c1, r2: a.r1 + rows, c2: a.c1 + width - 1 };
      // Cells the larger table would cover must be empty, or someone's own work would be lost.
      const grown = [at.r2 > a.r2 && { ...at, r1: a.r2 + 1 }, at.c2 > a.c2 && { ...at, c1: a.c2 + 1 }].filter(Boolean);
      for (const g of grown) { const clip = { ...g, r2: Math.min(g.r2, old.used.r2), c2: Math.min(g.c2, old.used.c2) }; if (clip.r2 < clip.r1 || clip.c2 < clip.c1) continue; const [v] = await batch(engine, [{ method: 'sheet.read', params: { sheet, range: areaText(clip) } }]); if (v.values.flat().some((x) => x !== null)) throw new Error(`The new result is larger and would cover other cells at ${areaText(clip)} on ${sheet}. Move them and refresh again.`); }
      await batch(engine, [{ command: 'edit.clearContents', params: { range: quoteSheet(sheet) + areaText({ ...a, r1: a.r1 + 1 }) } }, { command: 'table.resize', params: { table, range: areaText(at) } }]);
      if (at.c2 < a.c2) await batch(engine, [{ command: 'edit.clearContents', params: { range: quoteSheet(sheet) + areaText({ ...a, c1: at.c2 + 1, r2: a.r1 }) } }]);
    } else {
      sheet = sheetName(name, d.sheets.map((s) => s.name)); at = { r1: 1, c1: 1, r2: rows + 1, c2: width }; await batch(engine, [{ command: 'home.insertSheet', params: { name: sheet, before: d.activeSheet + 1 } }]);
    }
    const cell = (r, c) => quoteSheet(sheet) + areaText({ r1: r, c1: c, r2: r, c2: c }), step = Math.max(1, Math.floor(50000 / width));
    await batch(engine, [{ command: 'range.setValues', params: { range: cell(at.r1, at.c1), values: [grid.headers], parse: false } }]);
    for (let i = 0; i < grid.rows.length; i += step) await batch(engine, [{ command: 'range.setValues', params: { range: cell(at.r1 + 1 + i, at.c1), values: grid.rows.slice(i, i + step).map((r) => r.map((v) => (typeof v === 'string' && v[0] === '=' ? `'${v}` : v))), parse: false } }]);
    if (!old) { const taken = [...d.sheets.flatMap((s) => s.tables.map((t) => t.name)), ...d.names.map((n) => n.name)]; const [made] = await batch(engine, [{ command: 'insert.table', params: { range: quoteSheet(sheet) + areaText(at), header: true } }]); table = safeName(name, taken); await batch(engine, [{ command: 'table.rename', params: { table: made.table, name: table } }]); }
    const formats = grid.formats.flatMap((f, i) => (f ? [{ command: 'home.numberFormat', params: { range: quoteSheet(sheet) + areaText({ r1: at.r1 + 1, r2: at.r2, c1: at.c1 + i, c2: at.c1 + i }), ...(f === 'datetime' ? { code: 'dd/mm/yyyy hh:mm' } : f === '[%]' ? { code: '0.0%' } : f.startsWith('[') ? { code: f } : { format: f }) } }] : []));
    await batch(engine, [...formats, { command: 'sheet.activate', params: { sheet } }, ...(old ? [] : [{ command: 'home.autofitColumnWidth', params: { sheet, cols: areaText({ ...at, r1: 1, r2: 1048576 }) } }])]);
    await engine.request('deskwork.group', { do: 'end' }); return { table, sheet, rows: grid.rows.length };
  } catch (e) { await engine.request('deskwork.group', { do: 'undo' }).catch(() => {}); throw e; }
}

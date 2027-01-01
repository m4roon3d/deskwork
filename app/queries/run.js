// Runs a query, fetching what it needs from the workbook or from files as it turns out to need it.
import { Lazy, MError, Need, Rec, Row, Table, When, culture, kindOf, open, setCulture, show, textOf } from './values.js';
import { project } from './evaluate.js';
import { readWorkbook } from './workbook.js';

const isDate = (shown) => typeof shown === 'string' && /\d[/.\-\s]\d|[a-z]{3}/i.test(shown);
/** A table or named range on a sheet, as `Excel.CurrentWorkbook` gives it. */
export function fromSheet({ headers, values, shown }) { return new Table(headers, values.map((r, i) => r.map((v, j) => (v && typeof v === 'object' ? new MError('DataFormat.Error', 'The cell holds an error.', v.error) : typeof v === 'number' && isDate(shown[i][j]) && v > 0 && v < 2958466 && /\d{1,4}[/.\-\s](?:\d{1,2}|[a-z]{3,})[/.\-\s]\d{2,4}/i.test(shown[i][j]) ? new When('datetime', v) : v)))); }

/**
 * @param ask gets things from outside: names() -> [text], table(name) -> { headers, values, shown }, file(path) -> bytes
 * @returns the value, with cells still holding M values
 */
export async function runQuery({ members, name, step, source, ask, known, locale }) {
  setCulture(locale ?? 'en-US'); known.tables ??= new Map(); known.files ??= new Map(); known.books ??= new Map();
  for (let tries = 0; tries < 60; tries++) {
    try { const p = project(members, known), v = step ? p.step(source, step) : p.run(name); return settle(v); }
    catch (e) {
      if (!(e instanceof Need)) { if (e instanceof RangeError) throw new MError('Expression.Error', 'This query calls itself too many times.'); throw e; }
      if (e.kind === 'names') known.names = await ask.names(); else if (e.kind === 'table') known.tables.set(e.name, fromSheet(await ask.table(e.name)));
      else if (e.kind === 'file') known.files.set(e.path, await ask.file(e.path)); else if (e.kind === 'book') known.books.set(e.bytes, await readWorkbook(e.bytes));
    }
  }
  throw new MError('Expression.Error', 'This query needs too many files.');
}
/** Makes sure everything in the result is worked out while we can still fetch what it needs. */
function settle(v) { if (v instanceof Table) v.rows = v.rows.map((r) => (r.some((x) => x instanceof Lazy) ? r.map((x) => { try { return open(x); } catch (e) { if (e instanceof MError) return e; throw e; } }) : r)); return v; }

const FORMAT = { date: 'Short Date', datetime: 'datetime', time: 'Time', 'Percentage.Type': 'Percentage' };
/** A query's result as a plain grid: headers, rows of cell values, number formats, and the errors left in it. */
export function toGrid(v) {
  let t = v; if (v instanceof Rec) t = new Table(['Name', 'Value'], v.names.map((n) => [n, v.get(n)])); else if (Array.isArray(v)) t = new Table(['List'], v.map((x) => [x])); else if (!(v instanceof Table)) t = new Table(['Value'], [[v]]);
  let errors = 0, first = null; const formats = t.cols.map((c) => FORMAT[t.types[c]] ?? null);
  const rows = t.rows.map((r, i) => r.map((x, j) => { if (x instanceof MError) { errors++; first ??= { row: i + 1, column: t.cols[j], text: x.message, detail: x.detail === null ? null : show(x.detail) }; return null; } if (x instanceof When) { formats[j] ??= x.k === 'duration' ? '[h]:mm:ss' : FORMAT[x.k]; return x.n; } const k = kindOf(x); return k === 'null' || k === 'number' && !Number.isFinite(x) ? null : ['number', 'logical', 'text'].includes(k) ? x : `[${k[0].toUpperCase()}${k.slice(1)}]`; }));
  return { headers: t.cols, rows, formats, errors, first, types: t.cols.map((c) => t.types[c] ?? 'any') };
}
/** The same grid as text, for the preview. */
export const toText = (v, n) => { const g = v instanceof Table ? v.with(v.rows.slice(0, n)) : v, t = toGrid(g); const src = v instanceof Table ? v.rows : null; return { headers: t.headers, types: t.types, total: src?.length ?? t.rows.length, rows: (src ? src.slice(0, n) : t.rows.slice(0, n)).map((r) => r.map((x) => (x instanceof MError ? { error: x.message } : x instanceof When ? textOf(x) : x === null || x === undefined ? null : ['number', 'logical', 'text'].includes(kindOf(x)) ? textOf(x) : `[${kindOf(x)[0].toUpperCase()}${kindOf(x).slice(1)}]`))) }; };

// What the data model is made of, and how it's turned into something the engine can read.
import { openZip } from '../lib/zip.js';
/** The model Excel keeps in a workbook, or null. */
export const excelModel = async (bytes) => openZip(bytes)?.get('xl/model/item.data') ?? null;
const dated = (v, shown) => typeof v === 'number' && v > 0 && v < 2958466 && /\d{1,4}[/.\-\s](?:\d{1,2}|[a-z]{3,})[/.\-\s]\d{2,4}/i.test(shown);
/** Turns a table read from a sheet into columns, each with the one kind its values have. */
export function toColumns({ headers, values, shown }) {
  return headers.map((name, j) => {
    const col = values.map((r) => (r[j] && typeof r[j] === 'object' ? null : r[j])), full = col.map((v, i) => [v, shown[i][j]]).filter(([v]) => v !== null && v !== '');
    const kind = !full.length ? 'text' : full.every(([v, s]) => dated(v, s)) ? 'date' : full.every(([v]) => Number.isSafeInteger(v)) ? 'whole' : full.every(([v]) => typeof v === 'number') ? 'number' : full.every(([v]) => typeof v === 'boolean') ? 'logical' : 'text';
    return { name, kind, values: kind === 'text' ? col.map((v) => (v === null || v === '' ? null : typeof v === 'boolean' ? String(v).toUpperCase() : String(v))) : col.map((v) => (v === '' ? null : v)) };
  });
}
export const isNumber = (c) => ['whole', 'number', 'currency'].includes(c.kind);
const quoted = (t) => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(t) && !/^(not|in|evaluate|var|return|true|false)$/i.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
/** `Sales[Qty]`, as the engine's pivot fields and DAX spell it. */
export const field = (t, c) => `${t}[${c}]`, dax = (t, c) => `${quoted(t)}[${c.replace(/]/g, ']]')}]`;
export const AGGREGATES = { Sum: 'SUM', Count: 'COUNTA', Average: 'AVERAGE', Min: 'MIN', Max: 'MAX' };
const keys = (c) => c.values.filter((v) => v !== null).map((v) => (typeof v === 'string' ? v.toLowerCase() : v));
/** Pairs of columns that look like they belong together: every value on the one side is different, and most of the other side's are found there. */
export function suggest(tables, relationships) {
  const out = [], linked = (a, b) => relationships.some((r) => [r.from_table, r.to_table].includes(a) && [r.from_table, r.to_table].includes(b));
  const info = tables.flatMap((t) => t.columns.map((c) => { const k = keys(c), set = new Set(k); return { t: t.name, c: c.name, kind: c.kind, set, unique: k.length > 1 && set.size === k.length && k.length === c.values.length, n: k.length }; })).filter((x) => x.kind !== 'logical' && x.n);
  for (const one of info.filter((x) => x.unique)) for (const many of info) {
    if (many.t === one.t || linked(many.t, one.t) || (many.kind === 'text') !== (one.kind === 'text') || (many.kind === 'date') !== (one.kind === 'date') || ['number', 'currency'].includes(many.kind)) continue;
    let hit = 0; for (const v of many.set) if (one.set.has(v)) hit++; const share = hit / many.set.size, alike = many.c.toLowerCase().replace(/[^a-z]/g, '') === one.c.toLowerCase().replace(/[^a-z]/g, '');
    if (share >= 0.8 && (one.kind !== 'whole' || alike || share === 1 && many.set.size > 2 && !one.unique === false && /id|code|no|key/i.test(one.c))) out.push({ from_table: many.t, from_column: many.c, to_table: one.t, to_column: one.c, score: share + (alike ? 1 : 0) + (many.unique ? -0.5 : 0) });
  }
  const best = new Map(); for (const s of out.sort((a, b) => b.score - a.score)) { const k = [s.from_table, s.to_table].sort().join('\n'); if (!best.has(k)) best.set(k, s); } return [...best.values()].slice(0, 5);
}

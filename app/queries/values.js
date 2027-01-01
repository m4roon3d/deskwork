// M's values that JavaScript has no match for, and how values compare, add up and turn into one another.
export class MError extends Error { constructor(reason, message, detail = null) { super(message); this.reason = reason; this.detail = detail; } }
export const fail = (message, detail = null, reason = 'Expression.Error') => { throw new MError(reason, message, detail); };
/** Thrown when a query needs something from outside, such as a table or a file. The caller gets it and starts again. */
export class Need { constructor(what) { Object.assign(this, what); } }
/** A date, time, datetime or duration. `n` is in days; dates and datetimes count from 30 Dec 1899, as Excel does. */
export class When { constructor(k, n) { this.k = k; this.n = n; } }
export const date = (n) => new When('date', Math.floor(n)), datetime = (n) => new When('datetime', n), time = (n) => new When('time', ((n % 1) + 1) % 1), duration = (n) => new When('duration', n);
export const serial = (y, m, d) => { const t = new Date(0); t.setUTCFullYear(y, m - 1, d); return Math.round(t.getTime() / 864e5) + 25569; };
export const parts = (n) => { const ms = Math.round((n - 25569) * 86400000), t = new Date(ms); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), h: t.getUTCHours(), mi: t.getUTCMinutes(), s: t.getUTCSeconds() + t.getUTCMilliseconds() / 1000, w: t.getUTCDay() }; };
/** A record. Fields may be thunks, worked out the first time they're read. */
export class Rec {
  constructor(fields) { this.f = fields instanceof Map ? fields : new Map(Object.entries(fields)); }
  has(n) { return this.f.has(n); }
  get(n) { if (!this.f.has(n)) fail(`The field '${n}' of the record wasn't found.`); let v = this.f.get(n); if (v instanceof Lazy) { v = v.get(); this.f.set(n, v); } return open(v); }
  get names() { return [...this.f.keys()]; }
}
export class Lazy { constructor(make) { this.make = make; } get() { if (this.make) { const m = this.make; this.make = () => fail('A value in this query depends on itself.'); try { this.v = m(); } catch (e) { this.make = m; throw e; } this.make = null; } return this.v; } }
/** An error kept in a cell or field shows itself only when that cell is used. */
export const open = (v) => { if (v instanceof Lazy) v = v.get(); if (v instanceof MError) throw v; return v; };
export class Table {
  constructor(cols, rows, types = {}) { this.cols = cols; this.rows = rows; this.types = types; if (new Set(cols).size !== cols.length) fail('Two columns of a table would have the same name.', cols.find((c, i) => cols.indexOf(c) !== i)); }
  index(name) { const i = this.cols.indexOf(name); return i < 0 ? fail(`The column '${name}' of the table wasn't found.`, name) : i; }
  record(i) { const row = this.rows[i]; return new Row(this, row); }
  with(rows) { return new Table(this.cols, rows, this.types); }
}
/** One row seen as a record, without copying it. */
export class Row extends Rec { constructor(t, row) { super(EMPTY_FIELDS); this.t = t; this.row = row; } has(n) { return this.t.cols.includes(n); } get(n) { const i = this.t.cols.indexOf(n); return i < 0 ? fail(`The field '${n}' of the record wasn't found.`, n) : open(this.row[i]); } get names() { return [...this.t.cols]; } get f() { return new Map(this.t.cols.map((c, i) => [c, this.row[i]])); } set f(x) { /* read from the table */ } }
const EMPTY_FIELDS = new Map();
export class Fn { constructor(call, min = 0, max = Infinity, name = '') { this.call = call; this.min = min; this.max = max; this.name = name; } }
export class Type { constructor(k, more = {}) { this.k = k; Object.assign(this, more); } }

export const kindOf = (v) => (v === null || v === undefined ? 'null' : typeof v === 'number' ? 'number' : typeof v === 'string' ? 'text' : typeof v === 'boolean' ? 'logical' : v instanceof When ? v.k : Array.isArray(v) ? 'list' : v instanceof Table ? 'table' : v instanceof Rec ? 'record' : v instanceof Fn ? 'function' : v instanceof Type ? 'type' : v instanceof Uint8Array ? 'binary' : 'any');
const TITLE = { null: 'Null', number: 'Number', text: 'Text', logical: 'Logical', date: 'Date', datetime: 'DateTime', time: 'Time', duration: 'Duration', list: 'List', table: 'Table', record: 'Record', function: 'Function', type: 'Type', binary: 'Binary', any: 'Any' };
export const title = (k) => TITLE[k] ?? k;
export const show = (v) => { const k = kindOf(v); return k === 'text' ? `"${v.length > 40 ? v.slice(0, 40) + '...' : v}"` : ['null', 'number', 'logical'].includes(k) ? String(v) : v instanceof When ? textOf(v) : `[${title(k)}]`; };
export const need = (v, ...kinds) => (kinds.includes(kindOf(v)) ? v : fail(`We can't turn the value ${show(v)} into type ${title(kinds[0])}.`));

const pad = (n, w = 2) => String(n).padStart(w, '0');
export const fixed = (n) => (Number.isInteger(n) ? String(n) : String(+n.toPrecision(15)));
export let culture = 'en-US'; export const setCulture = (c) => { culture = c; };
/** Month first only where people write it that way. */
const order = (c) => (/^(en-US|en-PH|es-PA|fil|mh|ch)/i.test(c) ? 'mdy' : /^(zh|ja|ko|hu|lt|mn|sv|en-CA|fr-CA|fa|dz|eu)/i.test(c) ? 'ymd' : 'dmy');
const sep = (c) => (/^(de|ru|pl|tr|cs|fi|nb|da-|no|uk|bg|ro|sk|et|lv)/i.test(c) ? '.' : /^(nl|hi|en-IN|kn|ta|te|mr|gu|da)/i.test(c) ? '-' : '/');
export function textOf(v, c = culture) {
  const k = kindOf(v);
  if (k === 'text') return v; if (k === 'number') return fixed(v); if (k === 'logical') return v ? 'true' : 'false'; if (k === 'null') return null;
  if (v instanceof When) {
    const p = parts(k === 'time' ? v.n + 2 : v.n), d = () => { const o = order(c), s = sep(c), wide = o !== 'mdy'; const q = { y: p.y, m: wide ? pad(p.m) : p.m, d: wide ? pad(p.d) : p.d }; return [...o].map((x) => q[x]).join(s); }, sec = Math.round(p.s), t = () => (order(c) === 'mdy' ? `${(p.h + 11) % 12 + 1}:${pad(p.mi)}:${pad(sec)} ${p.h < 12 ? 'AM' : 'PM'}` : `${pad(p.h)}:${pad(p.mi)}:${pad(sec)}`);
    if (k === 'date') return d(); if (k === 'datetime') return `${d()} ${t()}`; if (k === 'time') return order(c) === 'mdy' ? t().replace(/:\d\d (?=[AP])/, ' ') : `${pad(p.h)}:${pad(p.mi)}`;
    const a = Math.abs(v.n), s = Math.round(a * 86400), days = Math.floor(s / 86400); return `${v.n < 0 ? '-' : ''}${days ? days + '.' : ''}${pad(Math.floor(s / 3600) % 24)}:${pad(Math.floor(s / 60) % 60)}:${pad(s % 60)}`;
  }
  return fail(`We can't turn a value of type ${title(k)} into type Text.`);
}
export function numberOf(v, c = culture) {
  const k = kindOf(v); if (k === 'null' || k === 'number') return v; if (k === 'logical') return v ? 1 : 0; if (v instanceof When) return v.n;
  if (k !== 'text') return fail(`We can't turn a value of type ${title(k)} into type Number.`);
  let t = v.trim(); if (!t) return fail('We couldn\'t turn this into a number.', v, 'DataFormat.Error'); const comma = /^(de|fr|es(?!-(MX|US))|it|nl|pt|ru|pl|tr|da|sv|nb|fi|cs|id|vi|uk|ro|hu|bg|el|hr|sk)/i.test(c), neg = /^\(.*\)$/.test(t), pct = /%$/.test(t);
  t = t.replace(/^\((.*)\)$/, '$1').replace(/%$/, '').replace(/[$€£¥₹\s\u00a0\u202f]/g, ''); t = comma ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, '');
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return fail('We couldn\'t turn this into a number.', v, 'DataFormat.Error');
  return (neg ? -1 : 1) * Number(t) / (pct ? 100 : 1);
}
const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
export function whenOf(k, v, c = culture) {
  const from = kindOf(v); if (from === 'null') return null;
  const bad = () => fail(`We couldn't read this as a ${k === 'datetime' ? 'date and time' : k}.`, v, 'DataFormat.Error');
  if (k === 'duration') { if (from === 'duration') return v; if (from === 'number') return duration(v); const m = /^\s*(-)?(?:(\d+)\.)?(\d+):(\d+)(?::(\d+(?:\.\d+)?))?\s*$/.exec(from === 'text' ? v : ''); return m ? duration((m[1] ? -1 : 1) * (+(m[2] ?? 0) + +m[3] / 24 + +m[4] / 1440 + +(m[5] ?? 0) / 86400)) : bad(); }
  if (v instanceof When && from !== 'duration') { if (k === 'time') return from === 'date' ? time(0) : time(v.n); if (from === 'time') return k === 'datetime' ? datetime(v.n) : bad(); return k === 'date' ? date(v.n) : datetime(v.n); }
  if (from === 'number') return k === 'time' ? time(v) : k === 'date' ? date(v) : datetime(v);
  if (from !== 'text') return fail(`We can't turn a value of type ${title(from)} into type ${title(k)}.`);
  let t = v.trim(), clock = 0; const m = /(?:^|[T\s])(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*([AaPp][Mm])?\s*(Z|[+-]\d{2}:?\d{2})?$/.exec(t) ?? /(?:^|\s)(\d{1,2})()()\s*([AaPp][Mm])()$/.exec(t);
  if (m) { let h = +m[1]; if (m[4]) h = h % 12 + (/p/i.test(m[4]) ? 12 : 0); if (h > 23 || +(m[2] || 0) > 59) return bad(); clock = h / 24 + +(m[2] || 0) / 1440 + +(m[3] || 0) / 86400; t = t.slice(0, m.index).trim(); }
  if (k === 'time') return m && !t ? time(clock) : bad(); if (!t) return bad();
  let y, mo, d, x; t = t.replace(/^(mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+/i, '');
  if ((x = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(t) ?? /^(\d{4})(\d{2})(\d{2})$/.exec(t))) [y, mo, d] = [+x[1], +x[2], +x[3]];
  else if ((x = /^(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{2,4})$/.exec(t))) [mo, d, y] = order(c) === 'mdy' ? [+x[1], +x[2], +x[3]] : [+x[2], +x[1], +x[3]];
  else if ((x = /^(\d{1,2})(?:st|nd|rd|th)?[-/. ]*([a-z]{3,9})\.?[-/., ]*(\d{2,4})$/i.exec(t))) [d, mo, y] = [+x[1], MON.indexOf(x[2].slice(0, 3).toLowerCase()) + 1, +x[3]];
  else if ((x = /^([a-z]{3,9})\.?[-/ ]*(\d{1,2})(?:st|nd|rd|th)?,?[-/ ]+(\d{4})$/i.exec(t))) [mo, d, y] = [MON.indexOf(x[1].slice(0, 3).toLowerCase()) + 1, +x[2], +x[3]];
  else if ((x = /^([a-z]{3,9})\.?[-/ ,]+(\d{4})$/i.exec(t))) [mo, d, y] = [MON.indexOf(x[1].slice(0, 3).toLowerCase()) + 1, 1, +x[2]]; else return bad();
  if (y < 100) y += y < 50 ? 2000 : 1900; const n = serial(y, mo, d), back = parts(n); if (back.m !== mo || back.d !== d) return bad();
  return k === 'date' ? date(n) : datetime(n + clock);
}
export const logicalOf = (v) => { const k = kindOf(v); if (k === 'null' || k === 'logical') return v; if (k === 'number') return v !== 0; if (k === 'text' && /^\s*(true|false)\s*$/i.test(v)) return /true/i.test(v); return fail('We couldn\'t read this as true or false.', v, 'DataFormat.Error'); };

const RANK = { null: 0, logical: 1, number: 2, time: 3, date: 4, datetime: 5, duration: 6, text: 7 };
/** Order of two values for sorting. Nulls come first. */
export function compare(a, b) {
  const x = kindOf(a), y = kindOf(b); if (x === 'null' || y === 'null') return x === y ? 0 : x === 'null' ? -1 : 1;
  if (x === y || x === 'date' && y === 'datetime' || x === 'datetime' && y === 'date') { const p = a instanceof When ? a.n : a, q = b instanceof When ? b.n : b; return p < q ? -1 : p > q ? 1 : 0; }
  return x in RANK && y in RANK ? RANK[x] - RANK[y] : fail('These values can\'t be put in order.');
}
export function equal(a, b) {
  const k = kindOf(a); if (k !== kindOf(b)) return false; if (a === b) return true;
  if (a instanceof When) return Math.abs(a.n - b.n) < 1e-9; if (k === 'list') return a.length === b.length && a.every((x, i) => equal(x, b[i]));
  if (k === 'table') return a.rows.length === b.rows.length && a.cols.length === b.cols.length && a.cols.every((c) => b.cols.includes(c)) && a.rows.every((r, i) => a.cols.every((c, j) => equal(r[j], b.rows[i][b.cols.indexOf(c)])));
  if (k === 'record') { const n = a.names; return n.length === b.names.length && n.every((x) => b.has(x) && equal(a.get(x), b.get(x))); }
  return false;
}
/** A text key that is the same for equal values, for grouping and joining. */
export const keyOf = (v) => { const k = kindOf(v); return k === 'text' ? 't' + v : k === 'number' ? 'n' + v : v instanceof When ? `${k}${v.n}` : k === 'list' ? `l${v.map(keyOf).join('\u0001')}` : k === 'record' ? `r${v.names.sort().map((n) => n + keyOf(v.get(n))).join('\u0001')}` : k === 'logical' || k === 'null' ? k + v : fail('These values can\'t be compared.'); };

const MATH = { '+': (a, b) => a + b, '-': (a, b) => a - b, '*': (a, b) => a * b, '/': (a, b) => a / b };
export function calc(op, a, b) {
  const x = kindOf(a), y = kindOf(b);
  if (op === '&') {
    if (x === 'list' && y === 'list') return [...a, ...b]; if (x === 'record' && y === 'record') return new Rec(new Map([...a.f, ...b.f])); if (x === 'table' && y === 'table') return stack([a, b]);
    if (x === 'null' || y === 'null') return null; if (x === 'text' && y === 'text') return a + b; if (x === 'date' && y === 'time') return datetime(a.n + b.n);
    return fail(`We can't join the types ${title(x)} and ${title(y)} with &.${x === 'text' || y === 'text' ? ' Use Text.From to turn a value into text first.' : ''}`);
  }
  if (x === 'null' || y === 'null') return null; if (x === 'number' && y === 'number') return MATH[op](a, b);
  if (op === '+' && y === 'duration' && a instanceof When) return new When(a.k, x === 'time' ? ((a.n + b.n) % 1 + 1) % 1 : x === 'date' ? Math.floor(a.n + b.n) : a.n + b.n); if (op === '+' && x === 'duration' && b instanceof When) return calc('+', b, a);
  if (op === '-' && y === 'duration' && a instanceof When) return new When(a.k, x === 'time' ? ((a.n - b.n) % 1 + 1) % 1 : x === 'date' ? Math.floor(a.n - b.n) : a.n - b.n);
  if (op === '-' && a instanceof When && b instanceof When && (x === y || x !== 'time' && y !== 'time')) return duration(a.n - b.n);
  if (op === '*' && x === 'duration' && y === 'number') return duration(a.n * b); if (op === '*' && y === 'duration' && x === 'number') return duration(b.n * a); if (op === '/' && x === 'duration') return y === 'number' ? duration(a.n / b) : y === 'duration' ? a.n / b.n : fail('A duration can only be divided by a number or a duration.');
  return fail(`We can't use ${op} with the types ${title(x)} and ${title(y)}.`);
}
export function stack(tables) { const cols = []; for (const t of tables) for (const c of t.cols) if (!cols.includes(c)) cols.push(c); const types = Object.assign({}, ...tables.map((t) => t.types).reverse()); return new Table(cols, tables.flatMap((t) => { const at = cols.map((c) => t.cols.indexOf(c)); return at.every((x, i) => x === i) && at.length === t.cols.length ? t.rows : t.rows.map((r) => at.map((i) => (i < 0 ? null : r[i]))); }), types); }

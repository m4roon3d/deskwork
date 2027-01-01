// Cell references: A1 and R1C1 text, and moving the references in a formula the way Excel does.
export const ROWS = 1048576, COLS = 16384;
export const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
export const colNumber = (s) => [...s.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const ok = (a) => a.r1 >= 1 && a.c1 >= 1 && a.r2 <= ROWS && a.c2 <= COLS;
/** 'B2', 'B2:D9', 'B:D' or '2:5' to { r1, c1, r2, c2 }, or null. */
export function parseArea(text) {
  const t = text.trim().replace(/\$/g, ''); let m, a;
  if ((m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/i.exec(t))) a = { c1: colNumber(m[1]), r1: +m[2], c2: colNumber(m[3] ?? m[1]), r2: +(m[4] ?? m[2]) };
  else if ((m = /^([A-Z]{1,3}):([A-Z]{1,3})$/i.exec(t))) a = { c1: colNumber(m[1]), c2: colNumber(m[2]), r1: 1, r2: ROWS };
  else if ((m = /^(\d{1,7}):(\d{1,7})$/.exec(t))) a = { r1: +m[1], r2: +m[2], c1: 1, c2: COLS };
  else return null;
  a = { r1: Math.min(a.r1, a.r2), r2: Math.max(a.r1, a.r2), c1: Math.min(a.c1, a.c2), c2: Math.max(a.c1, a.c2) };
  return ok(a) ? a : null;
}
/** Splits `'My sheet'!A1:B2` into its sheet name (or null) and the rest. */
export function splitSheet(text) {
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.*)$/s.exec(text.trim());
  return m ? { sheet: (m[1]?.replace(/''/g, "'") ?? m[2]).replace(/^\[[^\]]*\]/, ''), ref: m[3] } : { sheet: null, ref: text.trim() };
}
export const quoteSheet = (name) => `'${name.replace(/'/g, "''")}'!`;
export function areaText(a, rowAbs = false, colAbs = false) {
  const r = rowAbs ? '$' : '', c = colAbs ? '$' : '';
  if (a.r1 === 1 && a.r2 === ROWS) return `${c}${colName(a.c1)}:${c}${colName(a.c2)}`;
  if (a.c1 === 1 && a.c2 === COLS) return `${r}${a.r1}:${r}${a.r2}`;
  const one = `${c}${colName(a.c1)}${r}${a.r1}`;
  return a.r1 === a.r2 && a.c1 === a.c2 ? one : `${one}:${c}${colName(a.c2)}${r}${a.r2}`;
}
/** Runs `change` on the parts of a formula that aren't in quotes. */
const outsideQuotes = (f, change) => f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[^"']+/g, (t) => (t[0] === '"' || t[0] === "'" ? t : change(t)));
/** Moves a formula's relative references by rows and columns, as copying the cell would. */
export function shiftFormula(f, dr, dc) {
  if (!dr && !dc) return f;
  const row = (abs, n) => { const x = abs ? +n : +n + dr; return x < 1 || x > ROWS ? null : abs + x; }, col = (abs, s) => { const x = abs ? colNumber(s) : colNumber(s) + dc; return x < 1 || x > COLS ? null : abs + colName(x); };
  return outsideQuotes(f, (t) => t
    .replace(/(?<![\w.$\]])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(.])/gi, (all, ca, c, ra, r) => { const x = col(ca, c), y = row(ra, r); return x && y ? x + y : '#REF!'; })
    .replace(/(?<![\w.$\]:])(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\w(.$:])/gi, (all, a1, c1, a2, c2) => { const x = col(a1, c1), y = col(a2, c2); return x && y ? `${x}:${y}` : '#REF!'; })
    .replace(/(?<![\w.$\]:])(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(.$:])/g, (all, a1, r1, a2, r2) => { const x = row(a1, r1), y = row(a2, r2); return x && y ? `${x}:${y}` : '#REF!'; }));
}
/** Turns an R1C1 formula into A1 for the cell it goes in. One pass, so an A1 result is never read again as R1C1. */
export function fromR1C1(f, r, c) {
  const part = (p, here, name) => (!p ? name(here) : p[0] === '[' ? name(here + +p.slice(1, -1)) : `$${name(+p)}`), N = '(\\[-?\\d+\\]|\\d+)';
  const ref = new RegExp(`(?<![\\w.$\\]])(?:R${N}?C${N}?|C${N}(?::C${N})?|R${N}(?::R${N})?)(?![\\w(.])`, 'gi');
  return outsideQuotes(f, (t) => t.replace(ref, (all, rr, cc, c1, c2, r1, r2) => {
    if (c1) return `${part(c1, c, colName)}:${part(c2 ?? c1, c, colName)}`;
    if (r1 && !/c/i.test(all)) return `${part(r1, r, String)}:${part(r2 ?? r1, r, String)}`;
    return part(cc, c, colName) + part(rr, r, String);
  }));
}
export function toR1C1(f, r, c) {
  const one = (abs, n, here, letter) => (abs ? `${letter}${n}` : n === here ? letter : `${letter}[${n - here}]`);
  return outsideQuotes(f, (t) => t.replace(/(?<![\w.$\]])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(.])/gi, (all, ca, cc, ra, rr) => one(ra, +rr, r, 'R') + one(ca, colNumber(cc), c, 'C')));
}

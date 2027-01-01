// Reads Power Query's language, M, into a tree. Follows the published grammar; `meta` and attributes are read and dropped.
export class MSyntax extends Error { constructor(message, line) { super(`Line ${line}: ${message}`); this.line = line; } }
const ESCAPES = { cr: '\r', lf: '\n', tab: '\t', '#': '#' };
const KEYWORDS = new Set(['and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let', 'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then', 'true', 'try', 'type', 'catch']);
const WORD = /[\p{L}\p{Nl}_][\p{L}\p{Nl}\p{Nd}\p{Mn}\p{Mc}\p{Pc}\p{Cf}_]*(?:\.[\p{L}\p{Nl}_][\p{L}\p{Nl}\p{Nd}\p{Mn}\p{Mc}\p{Pc}\p{Cf}_]*)*/uy, NUMBER = /0[xX][0-9a-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y, PUNCT = /\.\.\.|\.\.|=>|<=|>=|<>|\?\?|[-,;=<>+*/&()[\]{}@?]/y;

const text = (raw) => raw.replace(/""/g, '"').replace(/#\(([^)]*)\)/g, (_, list) => list.split(',').map((x) => ESCAPES[x.trim().toLowerCase()] ?? ESCAPES[x.trim()] ?? String.fromCodePoint(parseInt(x, 16))).join(''));
function lex(src) {
  const out = []; let p = 0, line = 1;
  const at = (re) => { re.lastIndex = p; const m = re.exec(src); return m?.[0]; };
  while (p < src.length) {
    const c = src[p], from = p, l = line; let t;
    if (/\s/.test(c)) { if (c === '\n') line++; p++; continue; }
    if (src.startsWith('//', p)) { while (p < src.length && src[p] !== '\n') p++; continue; }
    if (src.startsWith('/*', p)) { const e = src.indexOf('*/', p + 2); if (e < 0) throw new MSyntax('This comment never ends.', line); line += src.slice(p, e).split('\n').length - 1; p = e + 2; continue; }
    if (c === '"' || src.startsWith('#"', p)) {
      let e = p + (c === '"' ? 1 : 2); const s = e; for (;;) { e = src.indexOf('"', e); if (e < 0) throw new MSyntax('This text never ends. A closing " is missing.', line); if (src[e + 1] !== '"') break; e += 2; }
      t = { k: c === '"' ? 'text' : 'id', v: text(src.slice(s, e)), quoted: c !== '"' }; line += src.slice(p, e).split('\n').length - 1; p = e + 1;
    } else if (c === '#') { p++; const w = at(WORD); if (!w) throw new MSyntax('# isn\'t followed by a name.', line); p += w.length; t = { k: 'id', v: '#' + w }; }
    else if (/[0-9]/.test(c) || c === '.' && /[0-9]/.test(src[p + 1] ?? '')) { let n = at(NUMBER); if (/^\d+\.$/.test(n) && src[p + n.length] === '.') n = n.slice(0, -1); p += n.length; t = { k: 'num', v: Number(n) }; }
    else { const w = at(WORD); if (w) { p += w.length; t = { k: KEYWORDS.has(w) ? 'key' : 'id', v: w }; } else { const o = at(PUNCT); if (!o) throw new MSyntax(`"${c}" isn't expected here.`, line); p += o.length; t = { k: 'op', v: o }; } }
    out.push(Object.assign(t, { line: l, from, to: p }));
  }
  out.push({ k: 'end', v: 'the end', line, from: p, to: p }); return out;
}

/** Parses one expression, or a whole section document into { members: [{ name, expr, source }] }. */
export function parse(src, { section = false } = {}) {
  const toks = lex(src); let i = 0;
  const now = () => toks[i], is = (v, k = null) => toks[i].v === v && (k ? toks[i].k === k : toks[i].k === 'op' || toks[i].k === 'key'), stop = (m) => { throw new MSyntax(m, toks[i].line); };
  const eat = (v) => (is(v) ? toks[i++] : stop(`Expected "${v}" but found ${toks[i].k === 'end' ? 'the end' : `"${src.slice(toks[i].from, toks[i].to).slice(0, 30)}"`}.`)), skip = (v) => is(v) && !!toks[i++];
  const name = () => (now().k === 'id' ? toks[i++].v : stop(`Expected a name but found "${now().v}".`));
  /** A field name may be several words: [Sales Amount]. Returns null and stays put when it isn't one. */
  function field(ends) {
    const from = i; if (now().k === 'id' && now().quoted) { const v = toks[i++].v; if (ends.includes(now().v)) return v; i = from; return null; }
    while (now().k === 'id' || now().k === 'key' || now().k === 'num' || now().v === '-' ) i++;
    if (i === from || !(now().k === 'op' && ends.includes(now().v))) { i = from; return null; }
    return src.slice(toks[from].from, toks[i - 1].to).replace(/\s+/g, ' ');
  }
  function binary(next, ops, left = true) { return () => { let a = next(); while ((now().k === 'op' || now().k === 'key') && ops.includes(now().v)) { const op = toks[i++], b = left ? next() : binary(next, ops, left)(); a = { t: 'bin', op: op.v, a, b, line: op.line }; } return a; }; }
  const list = (close, item) => { const out = []; if (skip(close)) return out; do out.push(item()); while (skip(',')); eat(close); return out; };

  function expression() {
    const t = now();
    if (is('let')) { i++; const vars = []; do { const line = now().line, n = field(['=']) ?? name(); eat('='); const from = now().from, e = expression(); vars.push({ name: n, e, line, source: src.slice(from, toks[i - 1].to) }); } while (skip(',')); eat('in'); return { t: 'let', vars, body: expression(), line: t.line }; }
    if (is('if')) { i++; const c = expression(); eat('then'); const a = expression(); eat('else'); return { t: 'if', c, a, b: expression(), line: t.line }; }
    if (is('each')) { i++; return { t: 'fn', params: [{ name: '_' }], min: 1, body: expression(), each: true, line: t.line }; }
    if (is('error')) { i++; return { t: 'error', e: expression(), line: t.line }; }
    if (is('try')) { i++; const e = expression(); if (skip('otherwise')) return { t: 'try', e, other: expression() }; if (skip('catch')) return { t: 'try', e, caught: expression() }; return { t: 'try', e }; }
    if (is('(')) { const f = lambda(); if (f) return f; }
    return or();
  }
  function lambda() {
    const from = i; let depth = 0, j = i; for (; j < toks.length; j++) { if (toks[j].k === 'op' && '([{'.includes(toks[j].v)) depth++; else if (toks[j].k === 'op' && ')]}'.includes(toks[j].v) && --depth === 0) break; }
    j++; if (toks[j]?.v === 'as' && toks[j].k === 'key') { while (j < toks.length && !(toks[j].k === 'op' && toks[j].v === '=>')) { if (toks[j].k === 'op' && /^[,;)}]$|^=$/.test(toks[j].v)) break; j++; } }
    if (!(toks[j]?.k === 'op' && toks[j].v === '=>')) return null;
    i = from; eat('('); const params = list(')', () => { const optional = now().k === 'id' && now().v === 'optional' && toks[i + 1].k === 'id' && !!toks[i++]; const n = name(); let type = null; if (skip('as')) type = typeName(); return { name: n, optional, type }; });
    if (skip('as')) typeName(); const line = eat('=>').line; return { t: 'fn', params, min: params.filter((p) => !p.optional).length, body: expression(), line };
  }
  const primaryType = (v) => ({ t: 'type', v });
  function typeName() { // after `as` and `is`: nullable X, or one word
    let nullable = false; if (now().k === 'id' && now().v === 'nullable') { i++; nullable = true; }
    const w = now(); if (w.k !== 'id' && !(w.k === 'key' && ['null', 'type'].includes(w.v))) stop('Expected the name of a type.'); i++; return { k: w.v, nullable };
  }
  function type() { // after `type`
    if (now().k === 'id' && now().v === 'nullable') { i++; const x = type(); return { ...x, nullable: true }; }
    if (now().k === 'id' && now().v === 'table') { i++; if (is('[')) return primaryType({ k: 'table', fields: fieldTypes() }); if (now().k === 'id') { i++; } return primaryType({ k: 'table' }); }
    if (now().k === 'id' && now().v === 'function') { i++; if (is('(')) { let d = 0; do { if (is('(')) d++; if (is(')')) d--; i++; } while (d); if (skip('as')) type(); } return primaryType({ k: 'function' }); }
    if (is('[')) return primaryType({ k: 'record', fields: fieldTypes() });
    if (is('{')) { i++; const x = type(); eat('}'); return primaryType({ k: 'list', of: x }); }
    if (is('(')) { i++; const e = expression(); eat(')'); return { t: 'astype', e }; }
    const w = now(); if (w.k === 'id' && !w.v.includes('.')) { i++; return primaryType({ k: w.v }); } if (is('null') || is('type')) { i++; return primaryType({ k: w.v }); }
    return { t: 'astype', e: primary() };
  }
  function fieldTypes() { eat('['); const out = []; if (skip(']')) return out; do { if (skip('...')) break; if (now().v === 'optional') i++; const n = field(['=', ',', ']']) ?? name(); out.push({ name: n, type: skip('=') ? (now().k === 'key' && now().v === 'type' && i++, type()) : primaryType({ k: 'any' }) }); } while (skip(',')); eat(']'); return out; }

  const or = binary(() => and(), ['or']), and = binary(() => isAs(), ['and']);
  function isAs() { let a = coalesce(); while (is('is') || is('as')) { const op = toks[i++]; a = { t: op.v === 'is' ? 'is' : 'as', e: a, type: typeName(), line: op.line }; } return a; }
  const coalesce = binary(() => equality(), ['??'], false), equality = binary(() => relational(), ['=', '<>']), relational = binary(() => additive(), ['<', '<=', '>', '>=']), additive = binary(() => multiplicative(), ['+', '-', '&']), multiplicative = binary(() => meta(), ['*', '/']);
  function meta() { const a = unary(); if (skip('meta')) { const m = unary(); return { t: 'meta', e: a, m }; } return a; }
  function unary() { const t = now(); if (t.k === 'op' && (t.v === '-' || t.v === '+')) { i++; return { t: 'neg', op: t.v, e: unary(), line: t.line }; } if (is('not')) { i++; return { t: 'not', e: unary(), line: t.line }; } return primary(); }
  function primary() {
    let a = head();
    for (;;) {
      const t = now(); if (t.k !== 'op') return a;
      if (t.v === '(') { i++; a = { t: 'call', f: a, args: list(')', expression), line: t.line }; }
      else if (t.v === '{') { i++; const e = expression(); eat('}'); a = { t: 'item', e: a, at: e, maybe: skip('?'), line: t.line }; }
      else if (t.v === '[') { const s = selector(); if (!s) return a; a = { ...s, e: a, line: t.line }; }
      else return a;
    }
  }
  function selector() { // [Name] or [[A],[B]], starting at the bracket
    const from = i; eat('['); if (is('[')) { const names = []; do { eat('['); const n = field([']']); if (n === null) { i = from; return null; } eat(']'); names.push(n); } while (skip(',')); eat(']'); return { t: 'project', names, maybe: skip('?') }; }
    const n = field([']']); if (n === null) { i = from; return null; } eat(']'); return { t: 'field', name: n, maybe: skip('?') };
  }
  function head() {
    const t = now();
    if (t.k === 'num' || t.k === 'text') { i++; return { t: 'lit', v: t.v }; }
    if (t.k === 'id') { i++; return { t: 'id', name: t.v, line: t.line, quoted: t.quoted }; }
    if (t.k === 'key') { if (['true', 'false', 'null'].includes(t.v)) { i++; return { t: 'lit', v: { true: true, false: false, null: null }[t.v] }; } if (t.v === 'type') { i++; return type(); } if (['let', 'if', 'each', 'error', 'try'].includes(t.v)) return expression(); }
    if (is('@')) { i++; return { t: 'id', name: name(), line: t.line }; }
    if (is('(')) { const f = lambda(); if (f) return f; i++; const e = expression(); eat(')'); return e; }
    if (is('{')) { i++; return { t: 'list', items: list('}', () => { const a = expression(); return skip('..') ? { t: 'range', a, b: expression() } : a; }) }; }
    if (is('[')) { const s = selector(); if (s) return { ...s, e: { t: 'id', name: '_', line: t.line }, line: t.line }; eat('['); return { t: 'record', fields: list(']', () => { const n = field(['=']) ?? name(); eat('='); return { name: n, e: expression() }; }) }; }
    if (is('...')) { i++; return { t: 'error', e: { t: 'lit', v: 'This part of the query hasn\'t been written yet.' }, line: t.line }; }
    return stop(t.k === 'end' ? 'The query ends too early.' : `"${src.slice(t.from, t.to)}" isn't expected here.`);
  }
  if (!section) { const e = expression(); if (now().k !== 'end') stop(`"${src.slice(now().from, now().to).slice(0, 30)}" isn't expected here. A comma may be missing on the line before.`); return e; }
  if (is('[')) { let d = 0; do { if (is('[')) d++; if (is(']')) d--; i++; } while (d); }
  eat('section'); if (now().k === 'id') i++; eat(';'); const members = [];
  while (now().k !== 'end') { const start = now().from; if (is('[')) { let d = 0; do { if (is('[')) d++; if (is(']')) d--; i++; } while (d); } skip('shared'); const word = now().from, n = name(), wordEnd = toks[i - 1].to; eat('='); const from = now().from, e = expression(); const to = toks[i - 1].to; eat(';'); members.push({ name: n, expr: e, source: src.slice(from, to), at: { start, word, wordEnd, from, to, end: toks[i - 1].to } }); }
  return { members };
}

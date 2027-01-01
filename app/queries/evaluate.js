// Works out an M expression. Steps and record fields are worked out only when something asks for them, as in Power Query.
import { parse } from './parse.js';
import { Fn, Lazy, MError, Need, Rec, Table, Type, When, calc, compare, equal, fail, kindOf, open, show, title } from './values.js';
import { library } from './library.js';

class Scope { constructor(up, vars) { this.up = up; this.vars = vars; } }
const look = (s, name) => { for (let x = s; x; x = x.up) if (x.vars.has(name)) { const v = x.vars.get(name); return v instanceof Lazy ? v.get() : v; } return undefined; };
const truth = (v) => (typeof v === 'boolean' ? v : fail(`We can't turn the value ${show(v)} into type Logical.`));
const order = (op, a, b) => { if (a === null || b === null) return null; const x = kindOf(a), y = kindOf(b); if (x !== y && !(a instanceof When && b instanceof When) || ['list', 'record', 'table', 'function'].includes(x)) fail(`We can't use ${op} with the types ${title(x)} and ${title(y)}.`); const c = compare(a, b); return op === '<' ? c < 0 : op === '<=' ? c <= 0 : op === '>' ? c > 0 : c >= 0; };
const NUMBERS = { 'Int64.Type': 1, 'Currency.Type': 1, 'Percentage.Type': 1 };
export const isType = (v, t) => t.k === 'any' || (v === null ? t.nullable || t.k === 'null' : t.k === 'anynonnull' || kindOf(v) === t.k || t.k in NUMBERS && typeof v === 'number' || t.k === 'datetimezone' && kindOf(v) === 'datetime');
export const invoke = (f, ...args) => { if (!(f instanceof Fn)) fail(`We can't turn the value ${show(f)} into type Function.`); return f.call(...args); };

/** Turns a tree into a function of the scope it runs in. */
function build(n) {
  switch (n.t) {
    case 'lit': return () => n.v;
    case 'id': return (s) => { const v = look(s, n.name); if (v !== undefined) return open(v); return fail(/^[A-Z]\w*\.\w/.test(n.name) ? `${n.name} isn't available in queries here yet.` : `The name '${n.name}' wasn't recognised. Check its spelling.`, null, 'Expression.Error'); };
    case 'let': { const vars = n.vars.map((v) => [v.name, build(v.e)]), body = build(n.body); return (up) => { const s = new Scope(up, new Map()); for (const [name, f] of vars) s.vars.set(name, new Lazy(() => f(s))); return body(s); }; }
    case 'if': { const c = build(n.c), a = build(n.a), b = build(n.b); return (s) => (truth(c(s)) ? a(s) : b(s)); }
    case 'fn': { const body = build(n.body), names = n.params.map((p) => p.name); return (up) => new Fn((...args) => { if (args.length < n.min || args.length > names.length && !n.each) fail(`${args.length} ${args.length === 1 ? 'value was' : 'values were'} given to a function that takes ${n.min === names.length ? n.min : `${n.min} to ${names.length}`}.`); const vars = new Map(); names.forEach((x, i) => { const v = args[i] ?? null, t = n.params[i].type; if (t && !isType(v, t) && !(n.params[i].optional && v === null)) fail(`We can't turn the value ${show(v)} into type ${title(t.k)}.`); vars.set(x, v); }); return body(new Scope(up, vars)); }, n.min, names.length); }
    case 'error': { const e = build(n.e); return (s) => { const v = e(s); if (v instanceof Rec) throw new MError(v.has('Reason') ? v.get('Reason') : 'Expression.Error', v.has('Message') ? v.get('Message') ?? '' : '', v.has('Detail') ? v.get('Detail') : null); throw new MError('Expression.Error', String(v ?? '')); }; }
    case 'try': { const e = build(n.e), other = n.other && build(n.other), caught = n.caught && build(n.caught); return (s) => { try { const v = e(s); return other || caught ? v : new Rec({ HasError: false, Value: v }); } catch (x) { if (!(x instanceof MError)) throw x; const r = new Rec({ Reason: x.reason, Message: x.message, Detail: x.detail }); if (other) return other(s); if (caught) { const f = caught(s); return f.max ? f.call(r) : f.call(); } return new Rec({ HasError: true, Error: r }); } }; }
    case 'bin': {
      const a = build(n.a), b = build(n.b), op = n.op;
      if (op === 'and') return (s) => { const x = a(s); if (x === false) return false; const y = b(s); if (x !== null) truth(x); if (y !== null) truth(y); return y === false ? false : x === null || y === null ? null : true; };
      if (op === 'or') return (s) => { const x = a(s); if (x === true) return true; const y = b(s); if (x !== null) truth(x); if (y !== null) truth(y); return y === true ? true : x === null || y === null ? null : false; };
      if (op === '??') return (s) => a(s) ?? b(s); if (op === '=') return (s) => equal(a(s), b(s)); if (op === '<>') return (s) => !equal(a(s), b(s));
      if (['<', '<=', '>', '>='].includes(op)) return (s) => order(op, a(s), b(s)); return (s) => calc(op, a(s), b(s));
    }
    case 'neg': { const e = build(n.e); return (s) => { const v = e(s); return v === null ? null : n.op === '+' ? v : kindOf(v) === 'duration' ? new When('duration', -v.n) : typeof v === 'number' ? -v : fail(`We can't use - with type ${title(kindOf(v))}.`); }; }
    case 'not': { const e = build(n.e); return (s) => { const v = e(s); return v === null ? null : !truth(v); }; }
    case 'is': { const e = build(n.e); return (s) => isType(e(s), n.type); }
    case 'as': { const e = build(n.e); return (s) => { const v = e(s); return isType(v, n.type) ? v : fail(`We can't turn the value ${show(v)} into type ${title(n.type.k)}.`); }; }
    case 'meta': return build(n.e);
    case 'type': { const of = n.v.of && build(n.v.of), fields = n.v.fields?.map((f) => [f.name, build(f.type)]); return (s) => new Type(n.v.k, { nullable: !!n.nullable, ...(of ? { of: of(s) } : {}), ...(fields ? { fields: fields.map(([name, t]) => ({ name, type: t(s) })) } : {}) }); }
    case 'astype': { const e = build(n.e); return (s) => { const v = e(s); return v instanceof Type ? v : fail('A type was expected here.'); }; }
    case 'list': { const items = n.items.map((x) => (x.t === 'range' ? { a: build(x.a), b: build(x.b) } : build(x))); return (s) => items.flatMap((f) => { if (typeof f === 'function') { const v = f(s); return [v]; } const a = f.a(s), b = f.b(s), chars = typeof a === 'string', from = chars ? a.codePointAt(0) : a, to = chars ? b.codePointAt(0) : b; if (to - from > 5e6) fail('That list is too long.'); return Array.from({ length: Math.max(0, Math.floor(to - from) + 1) }, (_, i) => (chars ? String.fromCodePoint(from + i) : from + i)); }); }
    case 'record': { const fields = n.fields.map((f) => [f.name, build(f.e)]); return (up) => { const s = new Scope(up, new Map()); for (const [name, f] of fields) s.vars.set(name, new Lazy(() => f(s))); return new Rec(new Map(s.vars)); }; }
    case 'field': { const e = build(n.e); return (s) => { const v = e(s); if (v instanceof Rec) return n.maybe && !v.has(n.name) ? null : v.get(n.name); if (v instanceof Table) { const i = v.cols.indexOf(n.name); return i < 0 ? n.maybe ? null : v.index(n.name) : v.rows.map((r) => r[i]); } if (v === null && n.maybe) return null; return fail(`We can't read the field '${n.name}' of a value of type ${title(kindOf(v))}.`); }; }
    case 'project': { const e = build(n.e); return (s) => { const v = e(s); if (v instanceof Table) { const at = n.names.map((c) => (n.maybe ? v.cols.indexOf(c) : v.index(c))); return new Table(n.names, v.rows.map((r) => at.map((i) => (i < 0 ? null : r[i]))), v.types); } return new Rec(new Map(n.names.map((c) => [c, n.maybe && !v.has(c) ? null : v.get(c)]))); }; }
    case 'item': {
      const e = build(n.e), at = build(n.at);
      return (s) => {
        const v = e(s), i = at(s), none = () => (n.maybe ? null : fail('There weren\'t enough items to find that one.'));
        if (typeof i === 'number') { if (i < 0) fail('An item number can\'t be less than zero.'); if (v instanceof Table) return i < v.rows.length ? v.record(i) : none(); if (Array.isArray(v)) return i < v.length ? open(v[i]) : none(); if (v === null && n.maybe) return null; return fail(`We can't take an item from a value of type ${title(kindOf(v))}.`); }
        if (i instanceof Rec) { const names = i.names, want = names.map((c) => i.get(c)); if (v instanceof Table) { const cols = names.map((c) => v.index(c)), hits = v.rows.filter((r) => cols.every((c, j) => equal(open(r[c]), want[j]))); if (hits.length > 1) fail('The key matched more than one row in the table.'); return hits.length ? v.record(v.rows.indexOf(hits[0])) : n.maybe ? null : fail(`No row matched ${names.map((c) => `${c} = ${show(i.get(c))}`).join(' and ')}.`); } const hit = v.filter((r) => names.every((c, j) => equal(r.get(c), want[j]))); return hit[0] ?? none(); }
        return fail('An item is chosen by number or by key.');
      };
    }
    case 'call': {
      const f = build(n.f), args = n.args.map(build), name = n.f.t === 'id' ? n.f.name : 'The function';
      return (s) => { const g = f(s); if (!(g instanceof Fn)) fail(`We can't turn the value ${show(g)} into type Function.`); if (args.length < g.min || args.length > g.max) fail(`${name} was given ${args.length} ${args.length === 1 ? 'value' : 'values'} but needs ${g.min === g.max ? g.min : g.max === Infinity ? `at least ${g.min}` : `${g.min} to ${g.max}`}.`); return g.call(...args.map((a) => a(s))); };
    }
    default: throw new Error(`no rule for ${n.t}`);
  }
}

/**
 * The queries of a workbook, ready to run.
 * @param members [{ name, source }]
 * @param sources what's already known from outside: { tables: Map, files: Map, names }
 */
export function project(members, sources) {
  const lib = library({ sources, invoke, project, isType, evaluate: (text, env) => build(parse(text))(new Scope(globals, new Map(env ? [...env.f] : []))) }), globals = new Scope(null, lib), vars = new Map(), s = new Scope(globals, vars), trees = new Map();
  for (const m of members) vars.set(m.name, new Lazy(() => { const tree = parse(m.source); trees.set(m.name, tree); return build(tree)(s); }));
  lib.set('#shared', new Rec(new Map([...lib, ...vars])));
  return {
    run: (name) => { const v = look(s, name); return v === undefined ? fail(`There's no query called ${name}.`) : open(v); },
    /** The value of one step of a query: its name in the outermost `let`. */
    step: (source, step) => { const tree = parse(source); if (tree.t !== 'let') return build(tree)(s); return build({ ...tree, body: { t: 'id', name: step } })(s); },
  };
}
/** The named steps of a query, for showing them one by one. */
export const steps = (source) => { const t = parse(source); return t.t === 'let' ? t.vars.map((v) => v.name) : []; };
export { Need };

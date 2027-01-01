// The part of Excel's object model that macros can use here: Application, Workbook, Worksheet, Range and what hangs off them.
import { EMPTY, MISSING, NOTHING, VT, VbaArray, hostClass, toBool, toDate, toDbl, toLng, toStr, vArr, vBool, vDate, vDbl, vErr, vLng, vObj, vStr, vbaError } from 'vba-interpreter/runtime';
import { Cells, blocks, fromJson, key } from './cells.js';
import { CONSTANTS, PALETTE } from './constants.js';
import { COLS, ROWS, areaText, colNumber, fromR1C1, parseArea, quoteSheet, shiftFormula, splitSheet, toR1C1 } from './refs.js';

const then = (p, f) => (p instanceof Promise ? p.then(f) : f(p));
const given = (v) => v !== undefined && v !== MISSING && !(v.vt === VT.Error && v.v === MISSING.v);
const fail = (text, n = 1004) => { throw vbaError(n, text); };
const hex = (n) => '#' + [n & 255, n >> 8 & 255, n >> 16 & 255].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
const bgr = (rgb) => (rgb >> 16 & 255) | (rgb & 0xff00) | (rgb & 255) << 16;
const wide = (a) => a.c2 - a.c1 + 1, tall = (a) => a.r2 - a.r1 + 1, same = (a, b) => a.r1 === b.r1 && a.c1 === b.c1 && a.r2 === b.r2 && a.c2 === b.c2;
const cross = (a, b) => { const x = { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) }; return x.r1 <= x.r2 && x.c1 <= x.c2 ? x : null; };

/** hostClass, but a missing member says which one it was, and members may wait for the editor. */
function kind(def, naming = true) {
  // `lo.DataBodyRange(1, 2)` means a cell of the range, not inputs to DataBodyRange, which takes none.
  for (const m of Object.values(def.members)) if (m.get && !m.let && !m.call && !m.params && m.get.length < 2) m.params = [];
  const known = new Set(Object.keys(def.members).map((k) => k.toLowerCase())), make = hostClass(def);
  return (state) => {
    const o = make(state); o.async = true;
    if (naming) for (const how of ['get', 'let', 'set', 'call']) { const real = o[how]; o[how] = (name, ...rest) => { if (name && !known.has(name.toLowerCase())) throw vbaError(438, `${def.name}.${name} isn't available in macros here yet.`); return real(name, ...rest); }; }
    return o;
  };
}

/** @param page { rpc, status(text), goal(text), saveSoon(), wait(ms) } @param macro { run(name, args), codeNames } */
export async function createExcel({ page, macro }) {
  const book = new Cells(page.rpc), states = new WeakMap();
  await book.refresh();
  const obj = (make, state) => { const o = make(state); states.set(o, state); return vObj(o); };
  const stateOf = (v) => (v?.vt === VT.Object && v.v ? states.get(v.v) : undefined);
  const asRange = (v) => { const s = stateOf(v); return s?.areas ? s : null; };

  // ---- Ranges: { sheet, areas }
  const rng = (sheet, ...areas) => { for (const a of areas) if (a.r1 < 1 || a.c1 < 1 || a.r2 > ROWS || a.c2 > COLS) fail('That range runs off the edge of the sheet.'); return obj(Range, { sheet, areas }); };
  const cellsOf = function* (f) { for (const a of f.areas) for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) yield [r, c]; };
  const usedPart = (f, a) => (f.sheet.used ? cross(a, { ...f.sheet.used, r1: 1, c1: 1 }) : null);
  const readAll = (f) => { let p; for (const a of f.areas) { const q = p ? p.then(() => book.ready(f.sheet, a)) : book.ready(f.sheet, a); p = q ?? p; } return p; };
  function value(f, plainDates) {
    return then(readAll(f), () => {
      const a = f.areas[0], read = (r, c) => { const v = book.get(f.sheet, r, c); return plainDates && v.vt === VT.Date ? vDbl(v.v) : v; };
      if (a.r1 === a.r2 && a.c1 === a.c2) return read(a.r1, a.c1);
      if (tall(a) * wide(a) > 3e6) fail('That range is too big to read in one go.', 7);
      const out = new VbaArray(VT.Variant, [{ lo: 1, hi: tall(a) }, { lo: 1, hi: wide(a) }]);
      for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) { const v = read(r, c); if (v !== EMPTY) out.set([r - a.r1 + 1, c - a.c1 + 1], v); }
      return vArr(out);
    });
  }
  /** What goes in each cell when an array, a range or one value is assigned to a range. */
  function spread(v) {
    if (v.vt === VT.Object) { const from = asRange(v); return from ? then(value(from), spread) : then(v.v ? v.v.get('', []) : EMPTY, spread); }
    if (!(v.v instanceof VbaArray)) return () => v;
    const arr = v.v, b = arr.bounds, NA = vErr(2042);
    return b.length === 1 ? (i, j) => (b[0].lo + j <= b[0].hi ? arr.get([b[0].lo + j]) : NA) : (i, j) => { const y = b[0].lo === b[0].hi ? b[0].lo : b[0].lo + i, x = b[1].lo === b[1].hi ? b[1].lo : b[1].lo + j; return y <= b[0].hi && x <= b[1].hi ? arr.get([y, x]) : NA; };
  }
  function assign(f, v, r1c1 = false) {
    return then(spread(v), (pick) => then(f.sheet.loaded ? undefined : book.load(f.sheet), () => {
      for (const whole of f.areas) {
        const one = !(v.v instanceof VbaArray) && v.vt !== VT.Object, blank = one && pick(0, 0) === EMPTY;
        const a = blank ? usedPart(f, whole) : whole; if (!a) continue;
        if (tall(a) * wide(a) > 3e6) fail('That range is too big to fill in one go.');
        const formula = one && v.vt === VT.String && v.v[0] === '=' ? v.v : null;
        for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) {
          let x = pick(r - a.r1, c - a.c1);
          if (formula) x = vStr(r1c1 ? fromR1C1(formula, r, c) : shiftFormula(formula, r - a.r1, c - a.c1));
          else if (r1c1 && x.vt === VT.String && x.v[0] === '=') x = vStr(fromR1C1(x.v, r, c));
          if (x.vt === VT.Object) { const from = asRange(x); x = from ? book.get(from.sheet, from.areas[0].r1, from.areas[0].c1) : EMPTY; }
          book.put(f.sheet, r, c, x);
        }
      }
    }));
  }
  const formulas = (f, turn) => then(readAll(f), () => {
    const a = f.areas[0], read = (r, c) => { const t = book.formula(f.sheet, r, c); if (t) return vStr(turn(t, r, c)); const v = book.get(f.sheet, r, c); return v === EMPTY ? vStr('') : v.vt === VT.Date ? vDbl(v.v) : v; };
    if (a.r1 === a.r2 && a.c1 === a.c2) return read(a.r1, a.c1);
    const out = new VbaArray(VT.Variant, [{ lo: 1, hi: tall(a) }, { lo: 1, hi: wide(a) }]);
    for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) out.set([r - a.r1 + 1, c - a.c1 + 1], read(r, c));
    return vArr(out);
  });
  function named(text, from) {
    const { sheet: sheetName, ref } = splitSheet(text), sheet = sheetName ? book.find(sheetName) ?? fail(`There's no sheet called ${sheetName}.`, 9) : from;
    const parts = ref.split(',').map((t) => t.trim()); const areas = parts.map((t) => parseArea(splitSheet(t).ref)); if (areas.every(Boolean)) return { sheet, areas };
    const n = book.names.find((x) => x.name.toLowerCase() === ref.toLowerCase() && (!x.scope || x.scope === sheet.name || x.scope === sheet.index)) ?? book.names.find((x) => x.name.toLowerCase() === ref.toLowerCase());
    if (n && /^=/.test(n.refersTo) && !/[(*+/]/.test(n.refersTo.replace(/'[^']*'/g, ''))) return named(n.refersTo.slice(1).replace(/\$/g, ''), sheet);
    const m = /^([^[\]]+)(?:\[(.*)\])?$/.exec(ref);
    for (const s of m ? book.sheets : []) { const t = s.tables.find((x) => x.name.toLowerCase() === m[1].toLowerCase()); if (t) return { sheet: s, areas: [tableArea(t, (m[2] ?? '').replace(/^\[|\]$/g, ''))] }; }
    return fail(`"${text}" isn't a range or a name in this workbook.`);
  }
  function tableArea(t, part) {
    const all = parseArea(t.range), body = { ...all, r1: all.r1 + 1, r2: all.r2 - (t.totals ? 1 : 0) }, p = part.toLowerCase();
    if (!p || p === '#data') return body; if (p === '#all') return all; if (p === '#headers') return { ...all, r2: all.r1 }; if (p === '#totals') return { ...all, r1: all.r2 };
    const i = t.columns.findIndex((c) => c.toLowerCase() === p); if (i < 0) fail(`The table ${t.name} has no column called ${part}.`);
    return { ...body, c1: all.c1 + i, c2: all.c1 + i };
  }
  function rangeFrom(sheet, a, base) {
    if (!a.length) fail('Range needs a cell or a range.', 450);
    const one = (v) => { const r = asRange(v); if (r) return r; const f = named(toStr(v), sheet); return base && !/!/.test(toStr(v)) ? { sheet: f.sheet, areas: f.areas.map((x) => ({ r1: x.r1 + base.r1 - 1, r2: x.r2 + base.r1 - 1, c1: x.c1 + base.c1 - 1, c2: x.c2 + base.c1 - 1 })) } : f; };
    const x = one(a[0]); if (!given(a[1])) return rng(x.sheet, ...x.areas);
    const y = one(a[1]), p = x.areas[0], q = y.areas[0];
    return rng(x.sheet, { r1: Math.min(p.r1, q.r1), c1: Math.min(p.c1, q.c1), r2: Math.max(p.r2, q.r2), c2: Math.max(p.c2, q.c2) });
  }
  const colArg = (v) => (v.vt === VT.String && /^[a-z]{1,3}$/i.test(v.v) ? colNumber(v.v) : toLng(v));
  /** `rng(3)` and `rng(2, "B")`, counted from the range's own corner. */
  function item(f, a) {
    const b = f.areas[0];
    if (given(a[1])) { const r = b.r1 + toLng(a[0]) - 1, c = b.c1 + colArg(a[1]) - 1; return rng(f.sheet, { r1: r, r2: r, c1: c, c2: c }); }
    if (a[0].vt === VT.String && !/^\d+$/.test(a[0].v)) return rangeFrom(f.sheet, a, b);
    const i = toLng(a[0]) - 1;
    if (f.by === 'rows') return obj(Range, { sheet: f.sheet, by: 'rows', areas: [{ ...b, r1: b.r1 + i, r2: b.r1 + i }] });
    if (f.by === 'columns') return obj(Range, { sheet: f.sheet, by: 'columns', areas: [{ ...b, c1: b.c1 + i, c2: b.c1 + i }] });
    const r = b.r1 + Math.floor(i / wide(b)), c = b.c1 + (i % wide(b) + wide(b)) % wide(b); return rng(f.sheet, { r1: r, r2: r, c1: c, c2: c });
  }
  const lines = (sheet, by, area, a) => {
    if (!a.length || !given(a[0])) return obj(Range, { sheet, by, areas: [area] });
    const text = a[0].vt === VT.String ? a[0].v : null;
    if (by === 'rows') { const m = text ? /^\$?(\d+)(?::\$?(\d+))?$/.exec(text) ?? fail('Rows needs a number, or text like "2:5".') : null; const r1 = m ? +m[1] : toLng(a[0]), r2 = m?.[2] ? +m[2] : r1; return obj(Range, { sheet, by, areas: [{ ...area, r1: area.r1 + r1 - 1, r2: area.r1 + r2 - 1 }] }); }
    const m = text ? /^\$?([A-Z]{1,3})(?::\$?([A-Z]{1,3}))?$/i.exec(text) ?? fail('Columns needs a number, or text like "B:D".') : null, c1 = m ? colNumber(m[1]) : toLng(a[0]), c2 = m?.[2] ? colNumber(m[2]) : c1;
    return obj(Range, { sheet, by, areas: [{ ...area, c1: area.c1 + c1 - 1, c2: area.c1 + c2 - 1 }] });
  };
  function end(f, dir) {
    return then(f.sheet.loaded ? undefined : book.load(f.sheet), () => {
      let { r1: r, c1: c } = f.areas[0]; const u = f.sheet.used ?? { r1: 1, c1: 1, r2: 1, c2: 1 }, [dr, dc] = { [-4162]: [-1, 0], [-4121]: [1, 0], [-4159]: [0, -1], [-4161]: [0, 1] }[dir] ?? fail('End needs xlUp, xlDown, xlToLeft or xlToRight.');
      const has = (y, x) => book.has(f.sheet, y, x), last = dr ? (dr > 0 ? ROWS : 1) : dc > 0 ? COLS : 1, far = dr ? (dr > 0 ? u.r2 : u.r1) : dc > 0 ? u.c2 : u.c1;
      const pos = () => (dr ? r : c), sign = dr || dc, go = (n) => { if (dr) r = n; else c = n; }, at = (n) => (dr ? has(n, c) : has(r, n));
      if (pos() === last) return rng(f.sheet, { r1: r, r2: r, c1: c, c2: c });
      if (at(pos()) && at(pos() + sign)) { let n = pos() + sign; while (n !== last && at(n + sign)) n += sign; go(n); }
      else { let n = pos() + sign; const beyond = (x) => (x - far) * sign > 0; if (!beyond(n)) { const near = dr ? (dr > 0 ? u.r1 : u.r2) : dc > 0 ? u.c1 : u.c2; if ((near - n) * sign > 0) n = near; while (!beyond(n) && !at(n)) n += sign; } go(beyond(n) ? last : n); }
      return rng(f.sheet, { r1: r, r2: r, c1: c, c2: c });
    });
  }
  function region(f) {
    return then(f.sheet.loaded ? undefined : book.load(f.sheet), () => {
      const a = { ...f.areas[0], r2: f.areas[0].r1, c2: f.areas[0].c1 }, any = (r1, r2, c1, c2) => { for (let r = Math.max(1, r1); r <= r2; r++) for (let c = Math.max(1, c1); c <= c2; c++) if (book.has(f.sheet, r, c)) return true; return false; };
      for (let grew = true; grew;) {
        grew = false;
        if (a.r1 > 1 && any(a.r1 - 1, a.r1 - 1, a.c1 - 1, a.c2 + 1)) { a.r1--; grew = true; } if (any(a.r2 + 1, a.r2 + 1, a.c1 - 1, a.c2 + 1)) { a.r2++; grew = true; }
        if (a.c1 > 1 && any(a.r1 - 1, a.r2 + 1, a.c1 - 1, a.c1 - 1)) { a.c1--; grew = true; } if (any(a.r1 - 1, a.r2 + 1, a.c2 + 1, a.c2 + 1)) { a.c2++; grew = true; }
      }
      return a;
    });
  }
  const format = (f, command, params, afterValues) => { for (const a of f.areas) book.later(command, { range: book.at(f.sheet, a), ...params }, afterValues); };
  const style = async (f) => { await book.flush(); return (await book.ask([{ method: 'cell.get', params: { sheet: f.sheet.name, cell: areaText({ ...f.areas[0], r2: f.areas[0].r1, c2: f.areas[0].c1 }) } }]))[0]; };
  const rgbOf = (c, none) => (c?.Rgb !== undefined ? vLng(bgr(c.Rgb)) : vLng(none));
  const inFront = async (s) => { if (book.active !== s) book.active = s; };
  const clear = async (f, command) => { for (const a of f.areas) { const p = usedPart(f, a); if (p || command !== 'edit.clearContents') await book.now(command, { range: book.at(f.sheet, a) }); } return EMPTY; };
  async function pasteTo(f, what, more = {}) {
    if (!clip) fail('Nothing has been copied.');
    const a = f.areas[0]; if (clip.sheet.gone) fail('The copied cells are gone.');
    // Several commands that must stay together: copying, going to the sheet, choosing the place and pasting.
    await book.flush(); const run = (command, params) => book.ask([{ command, params }]);
    // Separate blocks, such as the rows a filter left showing, land one after another.
    const parts = clip.areas, down = parts.every((x) => x.c1 === parts[0].c1 && x.c2 === parts[0].c2); let dr = 0, dc = 0;
    if (parts.length > 1 && !down && !parts.every((x) => x.r1 === parts[0].r1 && x.r2 === parts[0].r2)) fail('Those separate blocks can\'t be copied together.');
    for (const source of parts) {
      await run('sheet.activate', { sheet: clip.sheet.name }); book.engineActive = clip.sheet;
      await run(clip.cut ? 'edit.cut' : 'edit.copy', { range: areaText(source) });
      await run('sheet.activate', { sheet: f.sheet.name }); book.engineActive = f.sheet;
      const t = tall(source), w = wide(source), fits = parts.length === 1 && (a.r2 > a.r1 || a.c2 > a.c1) && tall(a) % t === 0 && wide(a) % w === 0;
      await run('selection.set', { range: areaText(fits ? a : { r1: a.r1 + dr, r2: a.r1 + dr, c1: a.c1 + dc, c2: a.c1 + dc }) });
      if (what === 'all' && !Object.keys(more).length) await run('edit.paste', {}); else await run('edit.pasteSpecial', { what, ...more });
      if (down) dr += t; else dc += w;
    }
    book.changed++; book.epoch++; book.forget(); if (clip.cut) clip = null; return EMPTY;
  }
  let clip = null, selection = null;
  const selected = () => selection ?? (selection = { sheet: book.active, areas: String(book.selection ?? 'A1').split(',').map((t) => parseArea(t)).filter(Boolean) });
  const select = async (f) => { if (f.sheet.visible !== 'Visible') fail('A hidden sheet can\'t be selected.'); book.active = f.sheet; selection = { sheet: f.sheet, areas: f.areas }; return vBool(true); };

  const Font = kind({ name: 'Font', members: {
    ...Object.fromEntries([['Bold', 'home.bold', 'bold'], ['Italic', 'home.italic', 'italic'], ['Strikethrough', 'home.strikethrough', 'strike'], ['Superscript', 'home.superscript'], ['Subscript', 'home.subscript']].map(([n, cmd, prop]) => [n, { let: (f, a, v) => format(f, cmd, { on: toBool(v) }), get: async (f) => vBool(!!(await style(f)).style.font[prop]) }])),
    Underline: { let: (f, a, v) => { const n = v.vt === VT.Boolean ? (toBool(v) ? 2 : -4142) : toLng(v); format(f, 'home.underline', { on: n !== -4142, ...(n === -4119 ? { style: 'double' } : {}) }); }, get: async (f) => vLng((await style(f)).style.font.underline === 'None' ? -4142 : 2) },
    Color: { let: (f, a, v) => format(f, 'home.fontColor', { color: hex(toLng(v)) }), get: async (f) => rgbOf((await style(f)).style.font.color, 0) },
    ColorIndex: { let: (f, a, v) => { const n = toLng(v); format(f, 'home.fontColor', { color: n > 0 ? PALETTE[n - 1] : 'auto' }); }, get: async (f) => { const c = (await style(f)).style.font.color; return vLng(c?.Rgb === undefined ? -4105 : PALETTE.indexOf(hex(bgr(c.Rgb))) + 1); } },
    ThemeColor: { let: (f, a, v) => format(f, 'home.fontColor', { color: { theme: toLng(v) - 1, tint: 0 } }) }, TintAndShade: { let() {}, get: () => vLng(0) }, ThemeFont: { let() {} },
    Size: { let: (f, a, v) => format(f, 'home.fontSize', { size: toDbl(v) }), get: async (f) => vDbl((await style(f)).style.font.size) },
    Name: { let: (f, a, v) => format(f, 'home.fontName', { name: toStr(v) }), get: async (f) => vStr((await style(f)).style.font.name) },
    FontStyle: { let: (f, a, v) => { const t = toStr(v).toLowerCase(); format(f, 'home.bold', { on: t.includes('bold') }); format(f, 'home.italic', { on: t.includes('italic') }); } },
  } });
  const Interior = kind({ name: 'Interior', members: {
    Color: { let: (f, a, v) => format(f, 'home.fillColor', { color: hex(toLng(v)) }), get: async (f) => rgbOf((await style(f)).style.fill.fg, 0xffffff) },
    ColorIndex: { let: (f, a, v) => { const n = toLng(v); format(f, 'home.fillColor', { color: n > 0 ? PALETTE[n - 1] : 'none' }); }, get: async (f) => { const s = (await style(f)).style.fill; return vLng(s.pattern === 'None' ? -4142 : PALETTE.indexOf(hex(bgr(s.fg?.Rgb ?? 0))) + 1); } },
    ThemeColor: { let: (f, a, v) => format(f, 'home.fillColor', { color: { theme: toLng(v) - 1, tint: 0 } }) }, TintAndShade: { let() {}, get: () => vLng(0) }, PatternColorIndex: { let() {} }, PatternTintAndShade: { let() {} },
    Pattern: { let: (f, a, v) => { if (toLng(v) === -4142) format(f, 'home.fillColor', { color: 'none' }); }, get: async (f) => vLng((await style(f)).style.fill.pattern === 'None' ? -4142 : 1) },
  } });
  const EDGES = { 7: 'left', 8: 'top', 9: 'bottom', 10: 'right', 11: 'insideVertical', 12: 'insideHorizontal', 5: 'diagonalDown', 6: 'diagonalUp' }, LINES = { 1: 'thin', [-4115]: 'dashed', [-4118]: 'dotted', [-4119]: 'double', 4: 'dashDot', 5: 'dashDotDot' }, WEIGHTS = { 1: 'hair', 2: 'thin', [-4138]: 'medium', 4: 'thick' };
  const drawBorder = (b) => {
    const edge = b.edge ? EDGES[b.edge] : 'all';
    if (b.line === -4142) { if (!b.edge) format(b.f, 'home.borders', { preset: 'none' }); return; }
    if (edge.startsWith('inside')) { const f = { ...b.f, areas: b.f.areas.filter((a) => (edge === 'insideVertical' ? wide(a) : tall(a)) > 1) }; if (f.areas.length) format(f, 'home.borders', { preset: edge, style: line(b), ...(b.color ? { color: b.color } : {}) }); return; }
    format(b.f, 'home.borders', { preset: edge, style: line(b), ...(b.color ? { color: b.color } : {}) });
  };
  const line = (b) => (b.line && b.line !== 1 ? LINES[b.line] : WEIGHTS[b.weight ?? 2]) ?? 'thin';
  const Borders = kind({ name: 'Borders', defaultMember: 'Item', enumerate: function* (b) { for (const e of [7, 8, 9, 10]) yield obj(Borders, { f: b.f, edge: e }); }, members: {
    Item: { get: (b, a) => obj(Borders, { f: b.f, edge: toLng(a[0]) }) },
    LineStyle: { let: (b, a, v) => { b.line = v.vt === VT.Boolean ? (toBool(v) ? 1 : -4142) : toLng(v); drawBorder(b); } }, Weight: { let: (b, a, v) => { b.weight = toLng(v); drawBorder(b); } },
    Color: { let: (b, a, v) => { b.color = hex(toLng(v)); drawBorder(b); } }, ColorIndex: { let: (b, a, v) => { const n = toLng(v); if (n > 0) b.color = PALETTE[n - 1]; else if (n === -4142) b.line = -4142; drawBorder(b); } }, ThemeColor: { let() {} }, TintAndShade: { let() {} },
  } });
  const Validation = kind({ name: 'Validation', members: {
    Add: { params: ['Type', 'AlertStyle', 'Operator', 'Formula1', 'Formula2'], call: (f, a) => { const t = ['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'][toLng(a[0])], x = (v) => toStr(v); format(f, 'data.validation', { type: t, operator: ['between', 'notBetween', 'equal', 'notEqual', 'greater', 'less', 'greaterOrEqual', 'lessOrEqual'][given(a[2]) ? toLng(a[2]) - 1 : 0], ...(given(a[3]) ? { formula1: x(a[3]) } : {}), ...(given(a[4]) ? { formula2: x(a[4]) } : {}), errorStyle: ['stop', 'warning', 'information'][given(a[1]) ? toLng(a[1]) - 1 : 0] }); return EMPTY; } },
    Delete: { call: (f) => { format(f, 'data.validation', { clear: true }); return EMPTY; } },
    ...Object.fromEntries(['IgnoreBlank', 'InCellDropdown', 'InputTitle', 'ErrorTitle', 'InputMessage', 'ErrorMessage', 'ShowInput', 'ShowError'].map((n) => [n, { let() {} }])),
  } });
  const H = { [-4131]: 'home.alignLeft', [-4108]: 'home.alignCenter', [-4152]: 'home.alignRight', [-4130]: 'home.justify' }, V = { [-4160]: 'home.alignTop', [-4108]: 'home.alignMiddle', [-4107]: 'home.alignBottom' };
  const criteria = (v) => { const m = /^(<>|>=|<=|=|>|<)?(.*)$/s.exec(toStr(v)); return { op: m[1] ?? '=', value: m[2] }; };
  const ruleOrder = (v) => (given(v) && toLng(v) === 2 ? 'desc' : 'asc');
  const headerArg = (v) => (given(v) ? toLng(v) === 1 : false);
  const columnOf = (r) => areaText({ r1: 1, r2: ROWS, c1: r.c1, c2: r.c1 }).split(':')[0];
  const shiftWay = (f, v, down, other) => { const a = f.areas[0]; if (a.c1 === 1 && a.c2 === COLS) return 'row'; if (a.r1 === 1 && a.r2 === ROWS) return 'column'; return given(v) ? ([-4121, -4162].includes(toLng(v)) ? down : other) : tall(a) <= wide(a) ? down : other; };
  const finder = (f, a) => then(readAll(f), () => {
    const what = a[0].vt === VT.Date ? String(a[0].v) : toStr(a[0]), exact = given(a[3]) && toLng(a[3]) === 1, strict = given(a[6]) && toBool(a[6]), byFormula = given(a[2]) ? toLng(a[2]) === -4123 : false;
    const pattern = new RegExp(`${exact ? '^' : ''}${what.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~([*?~])|\*|\?/g, (t, lit) => (lit ? `\\${lit}` : t === '*' ? '[^]*' : '[^]'))}${exact ? '$' : ''}`, strict ? '' : 'i');
    const spots = []; for (const area of f.areas) { const p = usedPart(f, area); if (!p) continue; for (const [r, c] of cellsOf({ areas: [p] })) { const k = key(r, c), text = byFormula && book.formula(f.sheet, r, c) || f.sheet.shown.get(k) || (book.has(f.sheet, r, c) ? textOf(book.get(f.sheet, r, c)) : ''); if (text !== '' && (pattern.test(text) || a[0].vt === VT.Date && book.get(f.sheet, r, c).v === a[0].v)) spots.push([r, c]); } }
    if (given(a[4]) ? toLng(a[4]) === 2 : false) spots.sort((x, y) => x[1] - y[1] || x[0] - y[0]);
    return spots;
  });
  /** The editor lists what shows column by column; Excel gives whole rows. */
  const joinAcross = (areas) => { const out = []; for (const a of areas.sort((x, y) => x.r1 - y.r1 || x.c1 - y.c1)) { const near = out.findLast((o) => o.r1 === a.r1 && o.r2 === a.r2 && o.c2 + 1 === a.c1); if (near) near.c2 = a.c2; else out.push({ ...a }); } return out; };
  const textOf = (v) => (v.vt === VT.Empty ? '' : v.vt === VT.Error ? '#N/A' : toStr(v));
  const spot = (f, [r, c]) => rng(f.sheet, { r1: r, r2: r, c1: c, c2: c });
  const findNext = (f, step) => { const t = book.findState; if (!t) return NOTHING; return then(finder(t.f, t.a), (s) => { if (!s.length) return NOTHING; const i = s.findIndex(([r, c]) => r === f.r && c === f.c); return spot(t.f, s[(i + step + s.length) % s.length]); }); };

  const Range = kind({ name: 'Range', defaultMember: '_Default', identity: (f) => `${f.sheet.name}!${f.areas.map((a) => areaText(a)).join()}`,
    enumerate: function* (f) {
      if (f.by) { for (const a of f.areas) for (let i = f.by === 'rows' ? a.r1 : a.c1; i <= (f.by === 'rows' ? a.r2 : a.c2); i++) yield obj(Range, { sheet: f.sheet, by: f.by, areas: [f.by === 'rows' ? { ...a, r1: i, r2: i } : { ...a, c1: i, c2: i }] }); return; }
      for (const [r, c] of cellsOf(f)) yield spot(f, [r, c]);
    },
    members: {
      _Default: { get: (f, a) => (a.length ? item(f, a) : value(f)), let: (f, a, v) => (a.length ? assign(stateOf(item(f, a)), v) : assign(f, v)) },
      Item: { get: item, let: (f, a, v) => assign(stateOf(item(f, a)), v) },
      Value: { get: (f) => value(f), let: (f, a, v) => assign(f, v) }, Value2: { get: (f) => value(f, true), let: (f, a, v) => assign(f, v) },
      Formula: { get: (f) => formulas(f, (t) => t), let: (f, a, v) => assign(f, v) }, Formula2: { get: (f) => formulas(f, (t) => t), let: (f, a, v) => assign(f, v) }, FormulaLocal: { get: (f) => formulas(f, (t) => t), let: (f, a, v) => assign(f, v) },
      FormulaR1C1: { get: (f) => formulas(f, toR1C1), let: (f, a, v) => assign(f, v, true) }, Formula2R1C1: { get: (f) => formulas(f, toR1C1), let: (f, a, v) => assign(f, v, true) },
      FormulaArray: { let: async (f, a, v) => { const x = f.areas[0]; await book.now('cell.set', { sheet: f.sheet.name, cell: areaText({ ...x, r2: x.r1, c2: x.c1 }), input: toStr(v), array: true }); } },
      HasFormula: { get: (f) => then(readAll(f), () => { let yes = 0, n = 0; for (const [r, c] of cellsOf(f)) { n++; if (book.formula(f.sheet, r, c)) yes++; } return yes === n ? vBool(true) : yes ? { vt: VT.Null, v: null } : vBool(false); }) },
      Text: { get: async (f) => { await book.flush(); const a = f.areas[0]; const [r] = await book.ask([{ method: 'sheet.read', params: { sheet: f.sheet.name, range: areaText({ ...a, r2: a.r1, c2: a.c1 }), formatted: true } }]); return vStr(r.values[0]?.[0] ?? ''); } },
      Row: { get: (f) => vLng(f.areas[0].r1) }, Column: { get: (f) => vLng(f.areas[0].c1) },
      Rows: { params: ['Index'], get: (f, a) => lines(f.sheet, 'rows', f.areas[0], a) }, Columns: { params: ['Index'], get: (f, a) => lines(f.sheet, 'columns', f.areas[0], a) },
      Cells: { params: ['RowIndex', 'ColumnIndex'], get: (f, a) => (a.length && given(a[0]) ? item({ ...f, by: null }, a) : rng(f.sheet, ...f.areas)) },
      Range: { get: (f, a) => rangeFrom(f.sheet, a, f.areas[0]) },
      Count: { get: (f) => { const n = f.by ? f.areas.reduce((s, a) => s + (f.by === 'rows' ? tall(a) : wide(a)), 0) : f.areas.reduce((s, a) => s + tall(a) * wide(a), 0); return n > 2147483647 ? fail('Overflow', 6) : vLng(n); } }, CountLarge: { get: (f) => vDbl(f.areas.reduce((s, a) => s + tall(a) * wide(a), 0)) },
      Areas: { get: (f, a) => { const list = f.areas.map((x) => rng(f.sheet, x)); return a.length ? list[toLng(a[0]) - 1] : obj(List, { name: 'Areas', items: list }); } },
      Offset: { params: ['RowOffset', 'ColumnOffset'], get: (f, a) => { const dr = given(a[0]) ? toLng(a[0]) : 0, dc = given(a[1]) ? toLng(a[1]) : 0; return rng(f.sheet, ...f.areas.map((x) => ({ r1: x.r1 + dr, r2: x.r2 + dr, c1: x.c1 + dc, c2: x.c2 + dc }))); } },
      Resize: { params: ['RowSize', 'ColumnSize'], get: (f, a) => { const x = f.areas[0], h = given(a[0]) ? toLng(a[0]) : tall(x), w = given(a[1]) ? toLng(a[1]) : wide(x); if (h < 1 || w < 1) fail('Resize needs at least one row and one column.'); return rng(f.sheet, { ...x, r2: x.r1 + h - 1, c2: x.c1 + w - 1 }); } },
      End: { params: ['Direction'], get: (f, a) => end(f, toLng(a[0])) },
      EntireRow: { get: (f) => obj(Range, { sheet: f.sheet, by: 'rows', areas: f.areas.map((a) => ({ ...a, c1: 1, c2: COLS })) }) }, EntireColumn: { get: (f) => obj(Range, { sheet: f.sheet, by: 'columns', areas: f.areas.map((a) => ({ ...a, r1: 1, r2: ROWS })) }) },
      CurrentRegion: { get: (f) => then(region(f), (a) => rng(f.sheet, a)) },
      Address: { params: ['RowAbsolute', 'ColumnAbsolute', 'ReferenceStyle', 'External'], get: (f, a) => { const r = !given(a[0]) || toBool(a[0]), c = !given(a[1]) || toBool(a[1]); return vStr((given(a[3]) && toBool(a[3]) ? `[${book.title}]${f.sheet.name}!` : '') + f.areas.map((x) => areaText(x, r, c)).join()); } },
      Worksheet: { get: (f) => sheetObj(f.sheet) }, Parent: { get: (f) => sheetObj(f.sheet) },
      Select: { call: select }, Activate: { call: async (f) => { const now = selected(), a = f.areas[0]; return now.sheet === f.sheet && now.areas.some((x) => cross(x, a)) ? (selection = { ...now, cell: a }, vBool(true)) : select(f); } }, Show: { call: select },
      ClearContents: { call: (f) => then(assign(f, EMPTY), () => EMPTY) }, Clear: { call: (f) => clear(f, 'edit.clearAll') }, ClearFormats: { call: (f) => clear(f, 'edit.clearFormats') }, ClearComments: { call: (f) => clear(f, 'edit.clearComments') }, ClearNotes: { call: (f) => clear(f, 'edit.clearComments') }, ClearHyperlinks: { call: (f) => clear(f, 'edit.clearHyperlinks') },
      Delete: { params: ['Shift'], call: async (f, a) => { for (const x of [...f.areas].sort((p, q) => q.r1 - p.r1 || q.c1 - p.c1)) await book.now('home.deleteCells', { range: book.at(f.sheet, x), shift: shiftWay({ areas: [x] }, a[0], 'up', 'left') }); return vBool(true); } },
      Insert: { params: ['Shift', 'CopyOrigin'], call: async (f, a) => { if (clip && !clip.cut) { const c = clip; await book.now('home.insertCells', { range: book.at(f.sheet, f.areas[0]), shift: shiftWay(f, a[0], 'down', 'right') }); if (c.sheet === f.sheet && c.areas[0].r1 >= f.areas[0].r1 && f.areas[0].c2 === COLS) clip = { ...c, areas: [{ ...c.areas[0], r1: c.areas[0].r1 + tall(f.areas[0]), r2: c.areas[0].r2 + tall(f.areas[0]) }] }; return pasteTo(f, 'all'); } for (const x of f.areas) await book.now('home.insertCells', { range: book.at(f.sheet, x), shift: shiftWay({ areas: [x] }, a[0], 'down', 'right') }); return vBool(true); } },
      Copy: { params: ['Destination'], call: async (f, a) => { const before = clip; clip = { sheet: f.sheet, areas: f.areas }; if (!given(a[0])) return vBool(true); const to = asRange(a[0]) ?? fail('Copy needs a range to copy to.'); await pasteTo(to, 'all'); clip = before; return vBool(true); } },
      Cut: { params: ['Destination'], call: async (f, a) => { clip = { sheet: f.sheet, areas: f.areas, cut: true }; if (given(a[0])) await pasteTo(asRange(a[0]) ?? fail('Cut needs a range to move to.'), 'all'); return vBool(true); } },
      PasteSpecial: { params: ['Paste', 'Operation', 'SkipBlanks', 'Transpose'], call: (f, a) => pasteTo(f, given(a[0]) ? { [-4104]: 'all', [-4123]: 'formulas', [-4163]: 'values', [-4122]: 'formats', [-4144]: 'comments', 6: 'validation', 7: 'allExceptBorders', 8: 'columnWidths', 11: 'formulasAndNumberFormats', 12: 'valuesAndNumberFormats' }[toLng(a[0])] ?? 'all' : 'all', { ...(given(a[1]) && toLng(a[1]) !== -4142 ? { operation: { 2: 'add', 3: 'subtract', 4: 'multiply', 5: 'divide' }[toLng(a[1])] } : {}), ...(given(a[2]) && toBool(a[2]) ? { skipBlanks: true } : {}), ...(given(a[3]) && toBool(a[3]) ? { transpose: true } : {}) }) },
      AutoFill: { params: ['Destination', 'Type'], call: async (f, a) => { const to = asRange(a[0]); await book.on(f.sheet, 'edit.autoFill', { source: areaText(f.areas[0]), target: areaText(to.areas[0]), mode: { 1: 'copy', 2: 'series', 3: 'formats', 4: 'values', 5: 'days', 6: 'weekdays', 7: 'months', 8: 'years', 9: 'linearTrend', 10: 'growthTrend' }[given(a[1]) ? toLng(a[1]) : 0] ?? 'series' }); return vBool(true); } },
      FillDown: { call: async (f) => { await book.now('edit.fillDown', { range: book.at(f.sheet, f.areas[0]) }); return vBool(true); } }, FillRight: { call: async (f) => { await book.now('edit.fillRight', { range: book.at(f.sheet, f.areas[0]) }); return vBool(true); } },
      Sort: { params: ['Key1', 'Order1', 'Key2', 'Type', 'Order2', 'Key3', 'Order3', 'Header', 'OrderCustom', 'MatchCase', 'Orientation'], call: async (f, a) => { const keys = [[a[0], a[1]], [a[2], a[4]], [a[5], a[6]]].filter(([k]) => given(k)).map(([k, o]) => ({ column: columnOf((asRange(k) ?? named(toStr(k), f.sheet)).areas[0]), order: ruleOrder(o) })); const x = f.areas[0], one = x.r1 === x.r2 && x.c1 === x.c2; const area = one ? await region(f) : x; await book.on(f.sheet, 'data.sort', { range: areaText(area), header: headerArg(a[7]), keys: keys.length ? keys : [{ column: columnOf(area), order: 'asc' }], ...(given(a[9]) ? { matchCase: toBool(a[9]) } : {}) }); return vBool(true); } },
      AutoFilter: { params: ['Field', 'Criteria1', 'Operator', 'Criteria2', 'VisibleDropDown'], call: async (f, a) => {
        await book.refresh(); const x = f.areas[0], area = x.r1 === x.r2 && x.c1 === x.c2 ? await region(f) : x;
        if (!given(a[0])) { await book.on(f.sheet, 'data.filter', { range: areaText(area) }, false); await book.refresh(); return vBool(true); }
        if (!f.sheet.filter) await book.on(f.sheet, 'data.filter', { range: areaText(area) }, false);
        const column = columnOf({ c1: area.c1 + toLng(a[0]) - 1 }), op = given(a[2]) ? toLng(a[2]) : 0; let how;
        if (!given(a[1])) how = { clear: true };
        else if (a[1].v instanceof VbaArray) how = { values: [...function* (arr) { for (let i = arr.bounds[0].lo; i <= arr.bounds[0].hi; i++) yield toStr(arr.get([i])); }(a[1].v)] };
        else if ([3, 4, 5, 6].includes(op)) how = { top: { count: toLng(a[1]), bottom: op === 4 || op === 6, percent: op > 4 } };
        else { const p = criteria(a[1]), q = given(a[3]) ? criteria(a[3]) : null; how = p.op === '=' && p.value === '' ? { blanks: true, values: [] } : { custom: { op: p.op, value: p.value, ...(q ? { op2: q.op, value2: q.value, and: op !== 2 } : {}) } }; }
        await book.on(f.sheet, 'data.filterBy', { column, ...how }, false); await book.refresh(); return vBool(true);
      } },
      RemoveDuplicates: { params: ['Columns', 'Header'], call: async (f, a) => { const x = f.areas[0], list = !given(a[0]) ? null : a[0].v instanceof VbaArray ? Array.from({ length: a[0].v.bounds[0].hi - a[0].v.bounds[0].lo + 1 }, (_, i) => toLng(a[0].v.get([a[0].v.bounds[0].lo + i]))) : [toLng(a[0])]; await book.on(f.sheet, 'data.removeDuplicates', { range: areaText(x), header: headerArg(a[1]), ...(list ? { columns: list.map((n) => columnOf({ c1: x.c1 + n - 1 })) } : {}) }); return EMPTY; } },
      Find: { params: ['What', 'After', 'LookIn', 'LookAt', 'SearchOrder', 'SearchDirection', 'MatchCase'], call: (f, a) => then(finder(f, a), (s) => { book.findState = { f, a }; if (!s.length) return NOTHING; const back = given(a[5]) && toLng(a[5]) === 2, after = given(a[1]) ? asRange(a[1]).areas[0] : null, byCol = given(a[4]) && toLng(a[4]) === 2, past = (p) => (after ? (byCol ? p[1] - after.c1 || p[0] - after.r1 : p[0] - after.r1 || p[1] - after.c1) : p[0] - f.areas[0].r1 || p[1] - f.areas[0].c1); return spot(f, back ? [...s].reverse().find((p) => past(p) < 0) ?? s.at(-1) : s.find((p) => past(p) > 0) ?? s[0]); }) },
      FindNext: { params: ['After'], call: (f, a) => { const x = given(a[0]) ? asRange(a[0]).areas[0] : f.areas[0]; return findNext({ r: x.r1, c: x.c1 }, 1); } }, FindPrevious: { params: ['After'], call: (f, a) => { const x = given(a[0]) ? asRange(a[0]).areas[0] : f.areas[0]; return findNext({ r: x.r1, c: x.c1 }, -1); } },
      Replace: { params: ['What', 'Replacement', 'LookAt', 'SearchOrder', 'MatchCase'], call: (f, a) => then(finder(f, [a[0], MISSING, vLng(-4123), a[2] ?? MISSING, MISSING, MISSING, a[4] ?? MISSING]), (s) => { const strict = given(a[4]) && toBool(a[4]), what = new RegExp(toStr(a[0]).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~([*?~])|\*|\?/g, (t, lit) => (lit ? `\\${lit}` : t === '*' ? '[^]*' : '[^]')), strict ? 'g' : 'gi'), by = toStr(a[1]); for (const [r, c] of s) book.put(f.sheet, r, c, vStr((book.formula(f.sheet, r, c) ?? textOf(book.get(f.sheet, r, c))).replace(what, () => by))); return vBool(true); }) },
      SpecialCells: { params: ['Type', 'Value'], call: async (f, a) => {
        await readAll(f); const t = toLng(a[0]), u = f.sheet.used ?? { r1: 1, c1: 1, r2: 1, c2: 1 }; if (t === 11) return spot(f, [u.r2, u.c2]);
        const one = f.areas.length === 1 && tall(f.areas[0]) * wide(f.areas[0]) === 1, whole = one ? [u] : f.areas.map((x) => cross(x, u)).filter(Boolean); let keys = [];
        if (t === 12) { await book.flush(); for (const x of whole) { const prior = book.engineActive; await book.ask([{ command: 'sheet.activate', params: { sheet: f.sheet.name } }, { command: 'selection.set', params: { range: areaText(x) } }, { command: 'edit.goToSpecial', params: { kind: 'visible' } }]); const d = await page.rpc('document.inspect', {}); book.engineActive = f.sheet; if (prior !== f.sheet) await book.ask([{ command: 'sheet.activate', params: { sheet: prior.name } }]), book.engineActive = prior; const got = d.selection.split(',').map(parseArea).filter(Boolean); if (got.length) return obj(Range, { sheet: f.sheet, areas: joinAcross(got) }); } fail('No cells were found.'); }
        for (const x of whole) for (const [r, c] of cellsOf({ areas: [x] })) { const isF = !!book.formula(f.sheet, r, c), full = book.has(f.sheet, r, c); if (t === 4 ? !full : t === -4123 ? isF : t === 2 ? full && !isF : false) keys.push(key(r, c)); }
        if (![4, 2, -4123].includes(t)) fail('That kind of SpecialCells isn\'t available in macros here yet.'); if (!keys.length) fail('No cells were found.');
        return obj(Range, { sheet: f.sheet, areas: blocks(keys) });
      } },
      Font: { get: (f) => obj(Font, f) }, Interior: { get: (f) => obj(Interior, f) }, Borders: { params: ['Index'], get: (f, a) => obj(Borders, { f, edge: a.length && given(a[0]) ? toLng(a[0]) : null }) }, Validation: { get: (f) => obj(Validation, f) },
      BorderAround: { params: ['LineStyle', 'Weight', 'ColorIndex', 'Color'], call: (f, a) => { format(f, 'home.borders', { preset: 'outside', style: line({ line: given(a[0]) ? toLng(a[0]) : 1, weight: given(a[1]) ? toLng(a[1]) : 2 }), ...(given(a[3]) ? { color: hex(toLng(a[3])) } : {}) }); return vBool(true); } },
      HorizontalAlignment: { let: (f, a, v) => { const n = toLng(v), c = H[n]; if (c) format(f, c, {}); else format(f, 'home.formatCells', { style: { align: { h: 'General' } } }); }, get: async (f) => vLng({ Left: -4131, Center: -4108, Right: -4152, Justify: -4130 }[(await style(f)).style.align.h] ?? 1) },
      VerticalAlignment: { let: (f, a, v) => { const c = V[toLng(v)]; if (c) format(f, c, {}); }, get: async (f) => vLng({ Top: -4160, Center: -4108 }[(await style(f)).style.align.v] ?? -4107) },
      WrapText: { let: (f, a, v) => format(f, 'home.wrapText', { on: toBool(v) }), get: async (f) => vBool((await style(f)).style.align.wrap) }, ShrinkToFit: { let: (f, a, v) => format(f, 'home.shrinkToFit', { on: toBool(v) }) }, Orientation: { let() {} }, AddIndent: { let() {} }, IndentLevel: { let() {} }, ReadingOrder: { let() {} },
      Locked: { let: (f, a, v) => format(f, 'home.lockCell', { on: toBool(v) }) },
      NumberFormat: { let: (f, a, v) => { format(f, 'home.numberFormat', { code: toStr(v) }, true); for (const x of f.areas) { const p = usedPart(f, x); if (p && tall(p) * wide(p) < 1e5) for (const [r, c] of cellsOf({ areas: [p] })) { const cell = f.sheet.vals.get(key(r, c)); if (cell?.vt === VT.Double && /[dy]/i.test(toStr(v).replace(/\[[^\]]*\]|"[^"]*"/g, ''))) f.sheet.vals.set(key(r, c), vDate(cell.v)); else if (cell?.vt === VT.Date && !/[dyhm]/i.test(toStr(v).replace(/\[[^\]]*\]|"[^"]*"/g, '').replace(/general/i, ''))) f.sheet.vals.set(key(r, c), vDbl(cell.v)); } } }, get: async (f) => { const n = (await style(f)).style.num_fmt; return vStr(typeof n === 'string' ? n : n?.code ?? n?.Custom ?? 'General'); } },
      Style: { let: (f, a, v) => format(f, 'home.cellStyle', { name: toStr(v) }) },
      Merge: { params: ['Across'], call: (f, a) => { format(f, given(a[0]) && toBool(a[0]) ? 'home.mergeAcross' : 'home.mergeCells', {}, true); book.forget(); return EMPTY; } }, UnMerge: { call: (f) => { format(f, 'home.unmergeCells', {}); return EMPTY; } }, MergeCells: { let: (f, a, v) => format(f, toBool(v) ? 'home.mergeCells' : 'home.unmergeCells', {}, true), get: async (f) => vBool(!!(await style(f)).merge) }, MergeArea: { get: async (f) => { const m = (await style(f)).merge; return rng(f.sheet, m ? parseArea(m) : f.areas[0]); } },
      ColumnWidth: { let: (f, a, v) => { for (const x of f.areas) book.later('home.columnWidth', { sheet: f.sheet.name, cols: areaText({ ...x, r1: 1, r2: ROWS }), chars: toDbl(v) }); }, get: () => vDbl(8.43) }, RowHeight: { let: (f, a, v) => { for (const x of f.areas) book.later('home.rowHeight', { sheet: f.sheet.name, rows: `${x.r1}:${x.r2}`, points: toDbl(v) }); }, get: () => vDbl(15) },
      AutoFit: { call: async (f) => { for (const x of f.areas) { const byRow = f.by === 'rows' || x.c1 === 1 && x.c2 === COLS; book.later(byRow ? 'home.autofitRowHeight' : 'home.autofitColumnWidth', { sheet: f.sheet.name, ...(byRow ? { rows: `${x.r1}:${Math.min(x.r2, f.sheet.used?.r2 ?? x.r1)}` } : { cols: areaText({ ...x, r1: 1, r2: ROWS, c2: Math.max(x.c1, Math.min(x.c2, f.sheet.used?.c2 ?? x.c1)) }) }) }, true); } return vBool(true); } },
      Hidden: { let: (f, a, v) => { for (const x of f.areas) { const byRow = f.by === 'rows' || x.c1 === 1 && x.c2 === COLS, on = toBool(v); book.later(byRow ? (on ? 'home.hideRows' : 'home.unhideRows') : on ? 'home.hideColumns' : 'home.unhideColumns', { sheet: f.sheet.name, ...(byRow ? { rows: `${x.r1}:${x.r2}` } : { cols: areaText({ ...x, r1: 1, r2: ROWS }) }) }); } } },
      AddComment: { params: ['Text'], call: (f, a) => { format(f, 'review.newNote', { text: given(a[0]) ? toStr(a[0]) : '' }); book.queue.at(-1).params = { cell: book.at(f.sheet, { ...f.areas[0], r2: f.areas[0].r1, c2: f.areas[0].c1 }), text: given(a[0]) ? toStr(a[0]) : '' }; return EMPTY; } },
      Calculate: { call: async () => { await book.flush(); return EMPTY; } }, Dirty: { call: () => EMPTY },
      ListObject: { get: (f) => { const t = f.sheet.tables.find((x) => cross(parseArea(x.range), f.areas[0])); return t ? obj(Table, { sheet: f.sheet, t }) : NOTHING; } },
      Name: { let: async (f, a, v) => { await book.now('formulas.defineName', { name: toStr(v), refersTo: `=${quoteSheet(f.sheet.name)}${areaText(f.areas[0], true, true)}` }, false); await book.refresh(); } },
      Width: { get: (f) => vDbl(wide(f.areas[0]) * 48) }, Height: { get: (f) => vDbl(tall(f.areas[0]) * 15) }, Left: { get: (f) => vDbl((f.areas[0].c1 - 1) * 48) }, Top: { get: (f) => vDbl((f.areas[0].r1 - 1) * 15) },
    } });

  // ---- Collections, tables, names
  const List = kind({ name: 'Collection', defaultMember: 'Item', enumerate: (l) => l.items, members: { Count: { get: (l) => vLng(l.items.length) }, Item: { get: (l, a) => l.items[toLng(a[0]) - 1] ?? fail('Subscript out of range', 9) } } });
  const freshTable = (s) => { const t = s.sheet.tables.find((x) => x.name === s.t.name); if (t) s.t = t; return s.t; };
  const TableColumn = kind({ name: 'ListColumn', members: { Name: { get: (c) => vStr(c.name), let: (c, a, v) => { const x = parseArea(freshTable(c.of).range); book.put(c.of.sheet, x.r1, x.c1 + c.i, v); } }, Index: { get: (c) => vLng(c.i + 1) }, Range: { get: (c) => { const x = parseArea(freshTable(c.of).range); return rng(c.of.sheet, { ...x, c1: x.c1 + c.i, c2: x.c1 + c.i }); } }, DataBodyRange: { get: (c) => rng(c.of.sheet, tableArea(freshTable(c.of), c.name)) } } });
  const tableColumns = (s) => s.t.columns.map((name, i) => obj(TableColumn, { of: s, name, i }));
  const TableColumns = kind({ name: 'ListColumns', defaultMember: 'Item', enumerate: (s) => tableColumns(s), members: { Count: { get: (s) => vLng(freshTable(s).columns.length) }, Item: { get: (s, a) => { const t = freshTable(s), i = a[0].vt === VT.String ? t.columns.findIndex((c) => c.toLowerCase() === a[0].v.toLowerCase()) : toLng(a[0]) - 1; return tableColumns(s)[i] ?? fail('That table has no such column.', 9); } } } });
  const TableRow = kind({ name: 'ListRow', members: { Range: { get: (r) => { const x = tableArea(freshTable(r.of), ''); return rng(r.of.sheet, { ...x, r1: x.r1 + r.i, r2: x.r1 + r.i }); } }, Index: { get: (r) => vLng(r.i + 1) }, Delete: { call: async (r) => { const x = tableArea(freshTable(r.of), ''); await book.now('home.deleteCells', { range: book.at(r.of.sheet, { ...x, r1: x.r1 + r.i, r2: x.r1 + r.i }), shift: 'up' }); await book.refresh(); return EMPTY; } } } });
  const TableRows = kind({ name: 'ListRows', defaultMember: 'Item', members: { Count: { get: (s) => { const x = tableArea(freshTable(s), ''); return vLng(tall(x)); } }, Item: { get: (s, a) => obj(TableRow, { of: s, i: toLng(a[0]) - 1 }) }, Add: { params: ['Position', 'AlwaysInsert'], call: async (s, a) => { const t = freshTable(s), x = parseArea(t.range), i = given(a[0]) ? toLng(a[0]) - 1 : tall(x) - 1 - (t.totals ? 1 : 0); if (given(a[0]) || t.totals) await book.now('home.insertCells', { range: book.at(s.sheet, { ...x, r1: x.r1 + 1 + i, r2: x.r1 + 1 + i }), shift: 'down' }); else await book.now('table.resize', { table: t.name, range: areaText({ ...x, r2: x.r2 + 1 }) }); await book.refresh(); return obj(TableRow, { of: s, i }); } } } });
  const Table = kind({ name: 'ListObject', defaultMember: 'Name', members: {
    Name: { get: (s) => vStr(s.t.name), let: async (s, a, v) => { await book.now('table.rename', { table: s.t.name, name: toStr(v) }, false); await book.refresh(); s.t = s.sheet.tables.find((t) => t.name === toStr(v)) ?? s.t; } },
    Range: { get: (s) => rng(s.sheet, parseArea(freshTable(s).range)) }, DataBodyRange: { get: (s) => { const x = tableArea(freshTable(s), ''); return x.r2 < x.r1 ? NOTHING : rng(s.sheet, x); } }, HeaderRowRange: { get: (s) => rng(s.sheet, tableArea(freshTable(s), '#headers')) },
    ListColumns: { get: (s, a) => { const o = obj(TableColumns, s); return a.length ? o.v.get('Item', a) : o; } }, ListRows: { get: (s, a) => { const o = obj(TableRows, s); return a.length ? o.v.get('Item', a) : o; } },
    TableStyle: { let: (s, a, v) => book.later('table.style', { table: s.t.name, style: toStr(v) }) }, ShowTotals: { let: async (s, a, v) => { await book.now('table.totalRow', { table: s.t.name, on: toBool(v) }); await book.refresh(); }, get: (s) => vBool(!!freshTable(s).totals) },
    Resize: { params: ['Range'], call: async (s, a) => { await book.now('table.resize', { table: s.t.name, range: areaText(asRange(a[0]).areas[0]) }); await book.refresh(); return EMPTY; } }, Unlist: { call: async (s) => { await book.now('table.convertToRange', { table: s.t.name }); await book.refresh(); return EMPTY; } }, Parent: { get: (s) => sheetObj(s.sheet) },
  } });
  const Tables = kind({ name: 'ListObjects', defaultMember: 'Item', enumerate: (s) => s.tables.map((t) => obj(Table, { sheet: s, t })), members: { Count: { get: (s) => vLng(s.tables.length) }, Item: { get: (s, a) => { const t = a[0].vt === VT.String ? s.tables.find((x) => x.name.toLowerCase() === a[0].v.toLowerCase()) : s.tables[toLng(a[0]) - 1]; return t ? obj(Table, { sheet: s, t }) : fail('There\'s no such table on this sheet.', 9); } },
    Add: { params: ['SourceType', 'Source', 'LinkSource', 'XlListObjectHasHeaders', 'Destination', 'TableStyleName'], call: async (s, a) => { const from = given(a[1]) ? asRange(a[1]) : selected(), sheet = from.sheet; await book.now('insert.table', { range: book.at(sheet, from.areas[0]), header: !given(a[3]) || toLng(a[3]) !== 2 }, false); const old = sheet.tables.map((t) => t.name); await book.refresh(); return obj(Table, { sheet, t: sheet.tables.find((t) => !old.includes(t.name)) ?? sheet.tables.at(-1) }); } } } });
  const Name = kind({ name: 'Name', members: { Name: { get: (n) => vStr(n.name) }, RefersTo: { get: (n) => vStr(n.refersTo) }, RefersToRange: { get: (n) => { const f = named(n.refersTo.slice(1).replace(/\$/g, ''), book.active); return rng(f.sheet, ...f.areas); } }, Value: { get: (n) => vStr(n.refersTo) } } });
  const Names = kind({ name: 'Names', defaultMember: 'Item', enumerate: () => book.names.map((n) => obj(Name, n)), members: { Count: { get: () => vLng(book.names.length) }, Item: { get: (s, a) => { const n = a[0].vt === VT.String ? book.names.find((x) => x.name.toLowerCase() === a[0].v.toLowerCase()) : book.names[toLng(a[0]) - 1]; return n ? obj(Name, n) : fail('There\'s no such name.'); } }, Add: { params: ['Name', 'RefersTo'], call: async (s, a) => { const r = asRange(a[1]); await book.now('formulas.defineName', { name: toStr(a[0]), refersTo: r ? `=${quoteSheet(r.sheet.name)}${areaText(r.areas[0], true, true)}` : toStr(a[1]) }, false); await book.refresh(); return obj(Name, book.names.find((n) => n.name.toLowerCase() === toStr(a[0]).toLowerCase())); } } } });
  const Pivot = kind({ name: 'PivotTable', members: { Name: { get: (p) => vStr(p.name) }, RefreshTable: { call: async (p) => { await book.now('pivot.refresh', { pivot: p.id }); return vBool(true); } }, PivotCache: { get: (p) => obj(PivotCache, p), call: (p) => obj(PivotCache, p) } } });
  const PivotCache = kind({ name: 'PivotCache', members: { Refresh: { call: async (p) => { await book.now('pivot.refresh', { pivot: p.id }); return EMPTY; } } } });
  const pivots = async (s) => { await book.flush(); return (await book.ask([{ command: 'pivot.list', params: {} }]))[0].filter((p) => p.sheet === s.name || p.sheet === s.index); };

  // ---- Sheets and the workbook
  const SortFields = kind({ name: 'SortFields', members: { Clear: { call: (s) => { s.sort.keys = []; return EMPTY; } }, Count: { get: (s) => vLng(s.sort.keys.length) }, ...Object.fromEntries(['Add', 'Add2'].map((n) => [n, { params: ['Key', 'SortOn', 'Order', 'CustomOrder', 'DataOption'], call: (s, a) => { s.sort.keys.push({ column: columnOf(asRange(a[0]).areas[0]), order: ruleOrder(a[2]) }); return EMPTY; } }])) } });
  const Sort = kind({ name: 'Sort', members: { SortFields: { get: (s) => obj(SortFields, s) }, SetRange: { params: ['Rng'], call: (s, a) => { s.sort.area = asRange(a[0]).areas[0]; return EMPTY; } }, Header: { let: (s, a, v) => { s.sort.header = toLng(v) === 1; } }, MatchCase: { let: (s, a, v) => { s.sort.matchCase = toBool(v); } }, Orientation: { let() {} }, SortMethod: { let() {} }, Apply: { call: async (s) => { const t = s.sort; if (!t.area && !s.filter) fail('SetRange comes before Apply.'); await book.on(s, 'data.sort', { range: t.area ? areaText(t.area) : s.filter, header: t.area ? !!t.header : true, keys: t.keys, matchCase: !!t.matchCase }); return EMPTY; } } } });
  const PageSetup = kind({ name: 'PageSetup', members: { Orientation: { let: async (s, a, v) => { await book.on(s, 'pageLayout.orientation', { orientation: toLng(v) === 2 ? 'landscape' : 'portrait' }, false); } }, PrintArea: { let: async (s, a, v) => { const t = toStr(v); await book.on(s, 'pageLayout.printArea', t ? { range: t.replace(/\$/g, '') } : { clear: true }, false); } }, ...Object.fromEntries(['LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin', 'HeaderMargin', 'FooterMargin', 'LeftHeader', 'CenterHeader', 'RightHeader', 'LeftFooter', 'CenterFooter', 'RightFooter', 'Zoom', 'FitToPagesWide', 'FitToPagesTall', 'PaperSize', 'PrintTitleRows', 'PrintTitleColumns', 'CenterHorizontally', 'CenterVertically', 'PrintGridlines', 'PrintHeadings', 'PrintQuality', 'Order', 'BlackAndWhite', 'Draft'].map((n) => [n, { let: () => page.skipped(`PageSetup.${n}`) }])) } });
  const Tab = kind({ name: 'Tab', members: { Color: { let: (s, a, v) => book.later('sheet.tabColor', { sheet: s.name, color: hex(toLng(v)) }) }, ColorIndex: { let: (s, a, v) => { const n = toLng(v); book.later('sheet.tabColor', { sheet: s.name, color: n > 0 ? PALETTE[n - 1] : 'none' }); } }, ThemeColor: { let() {} }, TintAndShade: { let() {} } } });
  const Links = kind({ name: 'Hyperlinks', members: { Add: { params: ['Anchor', 'Address', 'SubAddress', 'ScreenTip', 'TextToDisplay'], call: (s, a) => { const r = asRange(a[0]), t = given(a[1]) && toStr(a[1]) ? toStr(a[1]) : given(a[2]) ? toStr(a[2]) : ''; book.later('insert.link', { cell: book.at(r.sheet, r.areas[0]), target: t, ...(given(a[4]) ? { text: toStr(a[4]) } : {}), ...(given(a[3]) ? { tooltip: toStr(a[3]) } : {}) }, true); return EMPTY; } } } });
  const grid = { r1: 1, c1: 1, r2: ROWS, c2: COLS };
  const sheetAt = (s, a, what) => { const before = given(a[0]) ? stateOf(a[0]) : null, after = given(a[1]) ? stateOf(a[1]) : null; return before ? before.index : after ? after.index + 1 : what; };
  const Sheet = kind({ name: 'Worksheet', identity: (s) => s, members: {
    Name: { get: (s) => vStr(s.name), let: async (s, a, v) => { const to = toStr(v); await book.flush(); await book.ask([{ command: 'sheet.rename', params: { sheet: s.name, name: to } }]); s.name = to; book.changed++; await book.refresh(); } },
    CodeName: { get: (s) => vStr(Object.entries(macro.codeNames).find(([, n]) => n === s.name)?.[0] ?? '') }, Index: { get: (s) => vLng(s.index + 1) }, Parent: { get: () => workbook }, Type: { get: () => vLng(-4167) },
    Range: { get: (s, a) => rangeFrom(s, a) }, Cells: { params: ['RowIndex', 'ColumnIndex'], get: (s, a) => (a.length && given(a[0]) ? item({ sheet: s, areas: [grid] }, a) : rng(s, grid)) },
    Rows: { params: ['Index'], get: (s, a) => lines(s, 'rows', grid, a) }, Columns: { params: ['Index'], get: (s, a) => lines(s, 'columns', grid, a) },
    UsedRange: { get: (s) => then(s.loaded ? undefined : book.load(s), () => rng(s, s.used ?? { r1: 1, c1: 1, r2: 1, c2: 1 })) },
    Activate: { call: async (s) => { await inFront(s); selection = null; selection = { sheet: s, areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }] }; return EMPTY; } }, Select: { params: ['Replace'], call: async (s) => { if (s.visible !== 'Visible') fail('A hidden sheet can\'t be selected.'); await inFront(s); selection = { sheet: s, areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }] }; return EMPTY; } },
    Delete: { call: async (s) => { if (book.sheets.length === 1) fail('A workbook needs at least one sheet.'); await book.now('home.deleteSheet', { sheet: s.name }); await book.refresh(); selection = null; return vBool(true); } },
    Copy: { params: ['Before', 'After'], call: async (s, a) => { if (!given(a[0]) && !given(a[1])) fail('Macros here can\'t copy a sheet into a new workbook yet. Add Before or After to keep it in this one.'); const old = new Set(book.sheets.map((x) => x.name)); await book.now('sheet.move', { sheet: s.name, to: sheetAt(s, a), copy: true }); await book.refresh(); book.active = book.sheets.find((x) => !old.has(x.name)) ?? book.active; return EMPTY; } },
    Move: { params: ['Before', 'After'], call: async (s, a) => { const to = sheetAt(s, a, book.sheets.length); await book.now('sheet.move', { sheet: s.name, to: to > s.index ? to - 1 : to }, false); await book.refresh(); return EMPTY; } },
    Visible: { get: (s) => vLng({ Visible: -1, Hidden: 0, VeryHidden: 2 }[s.visible] ?? -1), let: async (s, a, v) => { const on = v.vt === VT.Boolean ? toBool(v) : toLng(v) === -1; await book.now(on ? 'sheet.unhide' : 'sheet.hide', { sheet: s.name }, false); await book.refresh(); } },
    Next: { get: (s) => (book.sheets[s.index + 1] ? sheetObj(book.sheets[s.index + 1]) : NOTHING) }, Previous: { get: (s) => (book.sheets[s.index - 1] ? sheetObj(book.sheets[s.index - 1]) : NOTHING) },
    Paste: { params: ['Destination', 'Link'], call: async (s, a) => { const to = given(a[0]) ? asRange(a[0]) : selected().sheet === s ? selected() : { sheet: s, areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }] }; return pasteTo(to, 'all'); } },
    ListObjects: { get: (s, a) => { const o = obj(Tables, s); return a.length ? o.v.get('Item', a) : o; } },
    PivotTables: { get: async (s, a) => { const all = await pivots(s); if (!a.length) return obj(List, { items: all.map((p) => obj(Pivot, p)) }); const p = a[0].vt === VT.String ? all.find((x) => x.name.toLowerCase() === a[0].v.toLowerCase()) : all[toLng(a[0]) - 1]; return p ? obj(Pivot, p) : fail('There\'s no such PivotTable on this sheet.'); } },
    Names: { get: () => obj(Names, {}) }, Hyperlinks: { get: (s) => obj(Links, s) }, PageSetup: { get: (s) => obj(PageSetup, s) }, Tab: { get: (s) => obj(Tab, s) },
    Sort: { get: (s) => { s.sort ??= { keys: [] }; return obj(Sort, s); } },
    AutoFilterMode: { get: (s) => vBool(!!s.filter), let: async (s, a, v) => { await book.refresh(); if (s.filter && !toBool(v)) { await book.on(s, 'data.filter', { range: s.filter }, false); await book.refresh(); } } }, FilterMode: { get: (s) => vBool(!!s.filter) }, ShowAllData: { call: async (s) => { await book.on(s, 'data.clearFilter', {}, false); return EMPTY; } },
    Protect: { params: ['Password'], call: async (s, a) => { await book.on(s, 'review.protectSheet', given(a[0]) ? { password: toStr(a[0]) } : {}, false); return EMPTY; } }, Unprotect: { params: ['Password'], call: async (s, a) => { await book.on(s, 'review.unprotectSheet', given(a[0]) ? { password: toStr(a[0]) } : {}, false); return EMPTY; } }, ProtectContents: { get: (s) => vBool(!!s.isProtected) },
    Calculate: { call: async () => { await book.flush(); return EMPTY; } }, EnableCalculation: { let() {}, get: () => vBool(true) }, Evaluate: { get: (s, a) => evaluate(toStr(a[0]), s) }, DisplayPageBreaks: { let() {}, get: () => vBool(false) }, ScrollArea: { let() {} },
  } });
  const objects = new Map(), sheetObj = (s) => { let o = objects.get(s); if (!o) objects.set(s, o = obj(Sheet, s)); return o; };
  const sheetBy = (v) => { if (stateOf(v)) return v; const s = v.vt === VT.String ? book.find(v.v) : book.sheets[toLng(v) - 1]; return s ? sheetObj(s) : fail(v.vt === VT.String ? `There's no sheet called ${v.v}.` : 'Subscript out of range', 9); };
  const Sheets = kind({ name: 'Sheets', defaultMember: 'Item', enumerate: () => book.sheets.map(sheetObj), members: { Count: { get: () => vLng(book.sheets.length) }, Item: { get: (_, a) => sheetBy(a[0]) }, Select: { call: () => EMPTY },
    Add: { params: ['Before', 'After', 'Count', 'Type'], call: async (_, a) => { let made; for (let i = given(a[2]) ? toLng(a[2]) : 1; i > 0; i--) { const at = sheetAt(null, a, book.active.index); const r = await book.now('home.insertSheet', { before: at }, false); await book.refresh(); made = book.find(r.name); book.active = made; selection = { sheet: made, areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }] }; } return sheetObj(made); } } } });
  const sheetsGet = (_, a) => (a.length ? sheetBy(a[0]) : obj(Sheets, {}));
  const bookMembers = {
    Worksheets: { get: sheetsGet }, Sheets: { get: sheetsGet }, ActiveSheet: { get: () => sheetObj(book.active) }, Names: { get: (_, a) => (a.length ? obj(Names, {}).v.get('Item', a) : obj(Names, {})) },
  };
  const Workbook = kind({ name: 'Workbook', members: { ...bookMembers,
    Name: { get: () => vStr(page.fileName()) }, FullName: { get: () => vStr(page.fileName()) }, Path: { get: () => vStr('') }, Saved: { get: () => vBool(book.changed === 0), let() {} }, Save: { call: () => { page.saveSoon(); return EMPTY; } }, Activate: { call: () => EMPTY },
    RefreshAll: { call: async () => { await book.now('data.refreshAll', {}); return EMPTY; } }, Close: { call: () => fail('Macros here can\'t close the workbook.') }, SaveAs: { call: () => fail('Macros here can\'t save under a new name. Use Save when the macro has finished.') }, SaveCopyAs: { call: () => fail('Macros here can\'t save a copy. Use Save when the macro has finished.') },
  } });
  const workbook = obj(Workbook, {});
  const Books = kind({ name: 'Workbooks', defaultMember: 'Item', enumerate: () => [workbook], members: { Count: { get: () => vLng(1) }, Item: { get: () => workbook }, Open: { call: () => fail('Macros here can\'t open other workbooks yet.') }, Add: { call: () => fail('Macros here can\'t make a new workbook yet. Add a sheet instead.') } } });

  // ---- Worksheet functions, worked out by the spreadsheet itself
  const literal = (v) => {
    if (!given(v)) return ''; const r = asRange(v); if (r) return r.areas.length === 1 ? book.at(r.sheet, r.areas[0]) : `(${r.areas.map((a) => book.at(r.sheet, a)).join(',')})`;
    if (v.v instanceof VbaArray) { const b = v.v.bounds, row = (i) => { const out = []; for (let j = b.at(-1).lo; j <= b.at(-1).hi; j++) out.push(literal(v.v.get(b.length === 1 ? [j] : [i, j])) || '""'); return out.join(','); }; if (b.length === 1) return `{${row()}}`; const rows = []; for (let i = b[0].lo; i <= b[0].hi; i++) rows.push(row(i)); return `{${rows.join(';')}}`; }
    switch (v.vt) { case VT.String: return `"${v.v.replace(/"/g, '""')}"`; case VT.Boolean: return v.v ? 'TRUE' : 'FALSE'; case VT.Empty: return ''; case VT.Error: return '#N/A'; default: return String(toDbl(v)); }
  };
  const fromResult = (r) => { if (!Array.isArray(r)) return fromJson(r); const rows = Array.isArray(r[0]) ? r : [r], out = new VbaArray(VT.Variant, rows.length === 1 ? [{ lo: 1, hi: rows[0].length }] : [{ lo: 1, hi: rows.length }, { lo: 1, hi: rows[0].length }]); rows.forEach((row, i) => row.forEach((x, j) => out.set(rows.length === 1 ? [j + 1] : [i + 1, j + 1], fromJson(x)))); return vArr(out); };
  const evaluate = async (text, s) => { const t = text.trim(); try { const f = named(t, s); return rng(f.sheet, ...f.areas); } catch { /* not a reference, so it's a formula */ } await book.flush(); const [r] = await book.ask([{ command: 'formulas.evaluate', params: { formula: t[0] === '=' ? t : `=${t}`, cell: `${quoteSheet(s.name)}A1` } }]); return fromResult(r); };
  const QUICK = { SUM: (n) => n.reduce((a, b) => a + b, 0), MAX: (n) => (n.length ? n.reduce((a, b) => Math.max(a, b)) : 0), MIN: (n) => (n.length ? n.reduce((a, b) => Math.min(a, b)) : 0), AVERAGE: (n) => (n.length ? n.reduce((a, b) => a + b, 0) / n.length : null), COUNT: (n) => n.length };
  /** Numbers for the common totals, without a trip to the editor when the cells are already here. */
  function quick(name, args) {
    const nums = []; let odd = false;
    const take = (v, loose) => { if (v.vt === VT.Error) odd = true; else if ([VT.Double, VT.Date, VT.Long, VT.Integer, VT.Single, VT.Currency, VT.Byte, VT.Decimal].includes(v.vt)) nums.push(toDbl(v)); else if (!loose && v.vt !== VT.Empty) odd = true; };
    const ranges = args.map(asRange); let p; for (const r of ranges.filter(Boolean)) { const q = p ? p.then(() => readAll(r)) : readAll(r); p = q ?? p; }
    return then(p, () => { args.forEach((v, i) => { const r = ranges[i]; if (r) for (const a of r.areas) { const part = usedPart(r, a); if (part) for (const [y, x] of cellsOf({ areas: [part] })) { const cell = r.sheet.vals.get(key(y, x)); if (cell) take(cell, true); } } else if (v.v instanceof VbaArray) { const b = v.v.bounds; if (b.length === 1) for (let j = b[0].lo; j <= b[0].hi; j++) take(v.v.get([j]), true); else for (let y = b[0].lo; y <= b[0].hi; y++) for (let x = b[1].lo; x <= b[1].hi; x++) take(v.v.get([y, x]), true); } else take(v, false); }); const n = odd ? null : QUICK[name](nums); return n === null ? undefined : vDbl(n); });
  }
  const call = (name, args, strict) => {
    const ask = async () => { await book.flush(); const [r] = await book.ask([{ command: 'formulas.evaluate', params: { formula: `=${name}(${args.map(literal).join(',')})`, cell: `${quoteSheet(book.active.name)}XFD1048576` } }]); const v = fromResult(r); if (strict && v.vt === VT.Error) fail(`Unable to get the ${name} property of the WorksheetFunction class`); return v; };
    return QUICK[name] ? then(quick(name, args), (v) => v ?? ask()) : ask();
  };
  const list = (await page.rpc('engine.execute', { command: 'formulas.functions', params: {} })).map((f) => f.name);
  const functions = (strict) => Object.fromEntries(list.map((n) => [n.replace(/\./g, '_'), { get: (_, a) => call(n, a, strict), call: (_, a) => call(n, a, strict) }]));
  const WorksheetFunction = kind({ name: 'WorksheetFunction', members: functions(true) });

  // ---- Application, and the names that need no object in front
  const kept = { ScreenUpdating: vBool(true), Calculation: vLng(-4105), DisplayAlerts: vBool(true), EnableEvents: vBool(true), CutCopyMode: vBool(false), Interactive: vBool(true), EnableCancelKey: vLng(1), AskToUpdateLinks: vBool(true), Cursor: vLng(-4143), DisplayStatusBar: vBool(true), CalculateBeforeSave: vBool(true), PrintCommunication: vBool(true), EnableAnimations: vBool(true) };
  const Window = kind({ name: 'Window', members: { FreezePanes: { let: async (_, a, v) => { const c = selected().areas[0]; await book.on(book.active, toBool(v) ? 'view.freezePanes' : 'view.unfreezePanes', toBool(v) ? { cell: areaText({ ...c, r2: c.r1, c2: c.c1 }) } : {}, false); } }, DisplayGridlines: { let: async (_, a, v) => { await book.on(book.active, 'view.gridlines', { on: toBool(v) }, false); } }, SplitRow: { let: (w, a, v) => { w.row = toLng(v); } }, SplitColumn: { let: (w, a, v) => { w.col = toLng(v); } }, Zoom: { let: async (_, a, v) => { await book.on(book.active, 'view.zoom', { percent: toLng(v) }, false); } }, ScrollRow: { let() {}, get: () => vLng(1) }, ScrollColumn: { let() {}, get: () => vLng(1) }, SmallScroll: { call: () => EMPTY }, LargeScroll: { call: () => EMPTY }, WindowState: { let() {}, get: () => vLng(-4137) }, DisplayHeadings: { let() {} }, SelectedSheets: { get: () => obj(List, { items: [sheetObj(book.active)] }) } } });
  const join = (args, how) => { const rs = args.filter(given).map((v) => asRange(v) ?? fail('That needs ranges.', 5)); if (rs.some((r) => r.sheet !== rs[0].sheet)) fail('Those ranges are on different sheets.'); return how(rs); };
  const shared = {
    Range: { get: (_, a) => rangeFrom(book.active, a) }, Cells: { params: ['RowIndex', 'ColumnIndex'], get: (_, a) => sheetObj(book.active).v.get('Cells', a) }, Rows: { get: (_, a) => lines(book.active, 'rows', grid, a) }, Columns: { get: (_, a) => lines(book.active, 'columns', grid, a) },
    ActiveCell: { get: () => { const s = selected(), c = s.cell ?? s.areas[0]; return rng(s.sheet, { ...c, r2: c.r1, c2: c.c1 }); } }, Selection: { get: () => { const s = selected(); return rng(s.sheet, ...s.areas); } }, ActiveWorkbook: { get: () => workbook }, ThisWorkbook: { get: () => workbook }, Workbooks: { get: (_, a) => (a.length ? workbook : obj(Books, {})) }, ActiveWindow: { get: () => obj(Window, {}) },
    WorksheetFunction: { get: () => functionObj }, Evaluate: { get: (_, a) => evaluate(toStr(a[0]), book.active) },
    Union: { get: (_, a) => join(a, (rs) => { const out = []; for (const r of rs) for (const x of r.areas) if (!out.some((o) => same(o, x))) { const near = out.find((o) => o.c1 === x.c1 && o.c2 === x.c2 && (o.r2 + 1 === x.r1 || x.r2 + 1 === o.r1) || o.r1 === x.r1 && o.r2 === x.r2 && (o.c2 + 1 === x.c1 || x.c2 + 1 === o.c1)); if (near) Object.assign(near, { r1: Math.min(near.r1, x.r1), r2: Math.max(near.r2, x.r2), c1: Math.min(near.c1, x.c1), c2: Math.max(near.c2, x.c2) }); else out.push({ ...x }); } return obj(Range, { sheet: rs[0].sheet, by: rs.every((r) => r.by === rs[0].by) ? rs[0].by : null, areas: out }); }) },
    Intersect: { get: (_, a) => join(a, (rs) => { let areas = rs[0].areas; for (const r of rs.slice(1)) areas = areas.flatMap((x) => r.areas.map((y) => cross(x, y)).filter(Boolean)); return areas.length ? rng(rs[0].sheet, ...areas) : NOTHING; }) },
    Calculate: { call: async () => { await book.flush(); return EMPTY; } },
    Run: { call: async (_, a) => macro.run(toStr(a[0]).replace(/^.*!/, ''), a.slice(1)) },
  };
  const functionObj = obj(WorksheetFunction, {});
  const Application = kind({ name: 'Application', defaultMember: 'Name', members: { ...functions(false), ...bookMembers, ...shared,
    ...Object.fromEntries(Object.keys(kept).map((n) => [n, { get: () => kept[n], let: (_, a, v) => { kept[n] = v; if (n === 'CutCopyMode' && !toBool(v)) clip = null; } }])),
    StatusBar: { get: () => kept.bar ?? vBool(false), let: (_, a, v) => { kept.bar = v; page.status(v.vt === VT.Boolean ? '' : toStr(v)); } },
    Name: { get: () => vStr('Microsoft Excel') }, Version: { get: () => vStr('16.0') }, UserName: { get: () => vStr('Deskwork user') }, OperatingSystem: { get: () => vStr('Web') }, PathSeparator: { get: () => vStr('\\') }, DecimalSeparator: { get: () => vStr('.') }, ThousandsSeparator: { get: () => vStr(',') }, Visible: { let() {}, get: () => vBool(true) }, CalculateFull: { call: async () => { await book.flush(); return EMPTY; } }, CalculationState: { get: () => vLng(0) },
    Goto: { params: ['Reference', 'Scroll'], call: (_, a) => { const r = asRange(a[0]) ?? named(toStr(a[0]), book.active); return select(r); } }, Wait: { call: async (_, a) => { await page.wait(Math.max(0, Math.min(6e4, (toDate(a[0]) - toDate(fromNow())) * 864e5))); return vBool(true); } },
    InputBox: { params: ['Prompt', 'Title', 'Default', 'Left', 'Top', 'HelpFile', 'HelpContextID', 'Type'], call: async (_, a) => { const t = given(a[7]) ? toLng(a[7]) : 2, x = await page.input(toStr(a[0]), given(a[1]) ? toStr(a[1]) : 'Input', given(a[2]) ? toStr(a[2]) : ''); if (x === null) return vBool(false); if (t & 8) { const f = named(x, book.active); return rng(f.sheet, ...f.areas); } if (t & 1 && !(t & 2)) { const n = Number(x.replace(/,/g, '')); return Number.isFinite(n) ? vDbl(n) : fail('That isn\'t a number.', 13); } return vStr(x); } },
    OnTime: { call: () => fail('Macros here can\'t run later on a timer.') }, OnKey: { call: () => EMPTY }, Quit: { call: () => fail('Macros here can\'t close the app.') }, GetOpenFilename: { get: () => fail('Macros here can\'t open other files yet.') }, GetSaveAsFilename: { get: () => fail('Macros here can\'t choose where to save.') }, FileDialog: { get: () => fail('Macros here can\'t open other files yet.') }, SendKeys: { call: () => fail('Macros here can\'t press keys.') },
  } });
  const fromNow = () => { const d = new Date(); return vDate((d.getTime() - d.getTimezoneOffset() * 6e4) / 864e5 + 25569); };
  const application = obj(Application, {});
  const Global = kind({ name: 'Global', members: { ...bookMembers, ...shared, Application: { get: () => application }, ...Object.fromEntries(Object.entries(CONSTANTS).map(([n, v]) => [n, { get: () => vLng(v) }])) } }, false);
  const documentObjects = { ThisWorkbook: workbook.v }, globals = { Application: application.v, ThisWorkbook: workbook.v };
  for (const [code, name] of Object.entries(macro.codeNames)) { const s = book.find(name); if (s) { documentObjects[code] = sheetObj(s).v; globals[code] = sheetObj(s).v; } }
  return {
    book, globals, documentObjects, globalObject: Global({}),
    /** Sends what's left, and shows the sheet and cells the macro ended on. */
    async finish() {
      await book.flush();
      if (book.active && !book.active.gone && (book.engineActive !== book.active || selection)) await book.ask([{ command: 'sheet.activate', params: { sheet: book.active.name }, optional: true }, ...(selection && !selection.sheet.gone && selection.sheet === book.active ? [{ command: 'selection.set', params: { range: selection.areas.map((a) => areaText(a)).join() }, optional: true }] : [])]);
    },
  };
}

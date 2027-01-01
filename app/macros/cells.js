// A macro's view of the workbook. Cells are read from the editor in blocks and kept here, and changes go back in
// batches, because each trip to the editor waits for it to draw a frame.
import { EMPTY, VT, toDbl, vBool, vDate, vDbl, vErr, vStr, vbaError } from 'vba-interpreter/runtime';
import { areaText, quoteSheet } from './refs.js';

const WIDE = 32768, MAX_READ = 250000;
export const key = (r, c) => r * WIDE + c;
const ERRORS = { '#NULL!': 2000, '#DIV/0!': 2007, '#VALUE!': 2015, '#REF!': 2023, '#NAME?': 2029, '#NUM!': 2036, '#N/A': 2042 };
const errorText = (n) => Object.keys(ERRORS).find((k) => ERRORS[k] === n) ?? '#N/A';
const MONTHS = /jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec/i;
/** Text Excel reads as something else when a macro puts it in a cell: numbers, dates, True, errors. */
const TYPED = /^\s*(?:[-+(]?\s*[.\d$€£₹¥%]|'|#|(?:true|false)\s*$|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec))/i;

/** Whether a number shows as a date. The day and year of the number must appear in what the cell shows. */
function looksLikeDate(n, shown) {
  if (typeof shown !== 'string' || n < 0 || n > 2958465.99) return false;
  if (/^\s*\d{1,2}:\d{2}/.test(shown)) return true;
  const digits = shown.match(/\d+/g) ?? []; if (!digits.length || (!MONTHS.test(shown) && !/\d[/.\-\s年]\s?\d/.test(shown))) return false;
  const d = new Date(Math.round((Math.floor(n) - 25569) * 864e5)), year = String(d.getUTCFullYear()), day = String(d.getUTCDate()), month = d.getUTCMonth() + 1;
  const has = (x) => digits.some((g) => +g === +x); const y = digits.some((g) => g === year || g === year.slice(2));
  return MONTHS.test(shown) ? y || has(day) : y && has(month) || has(day) && has(month);
}
export const fromJson = (v, shown) => {
  if (v === null || v === undefined) return EMPTY;
  if (typeof v === 'number') return looksLikeDate(v, shown) ? vDate(v) : vDbl(v);
  if (typeof v === 'string') return vStr(v);
  if (typeof v === 'boolean') return vBool(v);
  return vErr(ERRORS[v.error] ?? 2015);
};

export class Cells {
  /** @param rpc asks the editor: (method, params) => Promise */
  constructor(rpc) { this.rpc = rpc; this.sheets = []; this.queue = []; this.writes = new Map(); this.dates = new Map(); this.epoch = 0; this.changed = 0; }

  async refresh() {
    const d = await this.rpc('document.inspect', {}), old = this.sheets;
    this.sheets = d.sheets.map((s, i) => { const kept = old.find((o) => o.name === s.name) ?? { vals: new Map(), forms: new Map(), shown: new Map(), loaded: false, used: null }; return Object.assign(kept, { name: s.name, index: i, visible: s.visibility, tables: s.tables, filter: s.autofilter, isProtected: s.protected, gone: false }); });
    for (const o of old) if (!this.sheets.includes(o)) o.gone = true;
    this.names = d.names; this.title = d.title; this.selection = d.selection;
    this.engineActive = this.sheets[d.activeSheet]; if (!this.active || this.active.gone) this.active = this.engineActive;
    return d;
  }
  find(name) { const n = name.toLowerCase(); return this.sheets.find((s) => s.name.toLowerCase() === n); }
  at(s, a) { return quoteSheet(s.name) + areaText(a); }
  forget() { for (const s of this.sheets) s.loaded = false; }

  // Reading
  /** Makes an area ready to read. Returns a promise only when the editor has to be asked. */
  ready(s, a, allOf = false) {
    if (s.gone) throw vbaError(424, 'That sheet has been deleted.');
    if (!s.loaded) return this.load(s);
    let old = 0; const u = s.used, n = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
    if (!u || !s.forms.size) return undefined;
    const stale = (k) => s.forms.has(k) && s.forms.get(k).seen !== this.epoch;
    if (n < s.forms.size) { for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) if (stale(key(r, c))) old++; }
    else for (const [k, f] of s.forms) { const r = Math.floor(k / WIDE), c = k % WIDE; if (f.seen !== this.epoch && r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) old++; }
    if (!old) return undefined;
    const clip = { r1: a.r1, c1: a.c1, r2: Math.min(a.r2, u.r2), c2: Math.min(a.c2, u.c2) };
    return !allOf && (clip.r2 - clip.r1 + 1) * (clip.c2 - clip.c1 + 1) < 2000 ? this.load(s, clip) : this.load(s);
  }
  async load(s, area = null) {
    await this.flush();
    const params = (a) => (a ? { sheet: s.name, range: areaText(a) } : { sheet: s.name });
    if (!area) {
      const d = await this.rpc('document.inspect', {}), used = d.sheets.find((x) => x.name === s.name)?.usedRange;
      s.vals.clear(); s.forms.clear(); s.shown.clear(); s.loaded = true;
      if (!used) { s.used = null; return; }
      const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(used), col = (x) => [...x].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      s.used = { c1: col(m[1]), r1: +m[2], c2: col(m[3] ?? m[1]), r2: +(m[4] ?? m[2]) };
      area = s.used;
    }
    const step = Math.max(1, Math.floor(MAX_READ / (area.c2 - area.c1 + 1)));
    for (let r = area.r1; r <= area.r2; r += step) {
      const part = { ...area, r1: r, r2: Math.min(area.r2, r + step - 1) }, p = params(part);
      const [vals, shown, forms] = (await this.ask([{ method: 'sheet.read', params: p }, { method: 'sheet.read', params: { ...p, formatted: true } }, { method: 'sheet.read', params: { ...p, formulas: true } }])).map((x) => x.values);
      vals.forEach((row, i) => row.forEach((v, j) => {
        const k = key(part.r1 + i, part.c1 + j), f = forms[i][j];
        if (typeof f === 'string' && f[0] === '=' && f !== v) s.forms.set(k, { text: f, seen: this.epoch }); else s.forms.delete(k);
        if (v === null) { s.vals.delete(k); s.shown.delete(k); } else { s.vals.set(k, fromJson(v, shown[i][j])); if (typeof v !== 'string') s.shown.set(k, shown[i][j]); else s.shown.delete(k); }
      }));
    }
  }
  get(s, r, c) { return s.vals.get(key(r, c)) ?? EMPTY; }
  has(s, r, c) { const k = key(r, c); return s.vals.has(k) || s.forms.has(k); }
  formula(s, r, c) { return s.forms.get(key(r, c))?.text; }

  // Writing
  /** Puts a value in one cell, as `Range.Value = x` does. The sheet must be loaded. */
  put(s, r, c, v) {
    const k = key(r, c); let input;
    switch (v.vt) {
      case VT.Empty: case VT.Null: input = null; break;
      case VT.String: input = v.v === '' ? null : v.v; break;
      case VT.Boolean: input = !!v.v; break;
      case VT.Date: input = toDbl(v); this.area(this.dates, s).add(k); break;
      case VT.Error: input = errorText(v.v); break;
      default: input = toDbl(v);
    }
    this.area(this.writes, s).set(k, input); this.epoch++; this.changed++;
    s.shown.delete(k); s.forms.delete(k);
    if (input === null) return void s.vals.delete(k);
    // What the editor makes of typed text, and what a formula comes to, is only known by asking it.
    if (v.vt === VT.String && (input[0] === '=' && input.length > 1 || TYPED.test(input))) { s.forms.set(k, { text: input, seen: -1 }); s.vals.set(k, vStr(input)); }
    else s.vals.set(k, v.vt === VT.Date || v.vt === VT.Error || v.vt === VT.String || v.vt === VT.Boolean ? v : vDbl(input));
    const u = s.used; s.used = u ? { r1: Math.min(u.r1, r), c1: Math.min(u.c1, c), r2: Math.max(u.r2, r), c2: Math.max(u.c2, c) } : { r1: r, c1: c, r2: r, c2: c };
  }
  area(map, s) { let x = map.get(s); if (!x) map.set(s, x = map === this.dates ? new Set() : new Map()); return x; }
  /** Turns waiting cell values into as few blocks as it can. */
  settle() {
    for (const [s, cells] of this.writes) {
      for (const b of blocks([...cells.keys()])) { const values = []; for (let r = b.r1; r <= b.r2; r++) { const row = []; for (let c = b.c1; c <= b.c2; c++) row.push(cells.get(key(r, c))); values.push(row); } this.queue.push({ command: 'range.setValues', params: { range: quoteSheet(s.name) + areaText({ ...b, r2: b.r1, c2: b.c1 }), values } }); }
    }
    for (const [s, set] of this.dates) for (const b of blocks([...set].filter((k) => typeof this.writes.get(s)?.get(k) === 'number'))) this.queue.push({ command: 'home.numberFormat', params: { range: this.at(s, b), format: 'Short Date' }, optional: true });
    this.writes.clear(); this.dates.clear();
  }
  /** Queues a command that doesn't change what other cells hold, such as making text bold. */
  later(command, params, afterValues = false) { if (afterValues) this.settle(); this.queue.push({ command, params }); this.changed++; }
  /** Runs a command now. `moves` means cells may have moved or changed, so everything is read again. */
  async now(command, params, moves = true) {
    await this.flush(); this.changed++;
    const [r] = await this.ask([{ command, params }]);
    if (moves) { this.epoch++; this.forget(); }
    return r;
  }
  /** For commands that only work on the sheet in front. */
  async on(s, command, params, moves = true) {
    if (this.engineActive !== s) { await this.flush(); await this.ask([{ command: 'sheet.activate', params: { sheet: s.name } }]); this.engineActive = s; }
    return this.now(command, params, moves);
  }
  async flush() {
    this.settle(); if (!this.queue.length) return;
    const all = this.queue; this.queue = [];
    for (let i = 0; i < all.length; i += 2000) await this.ask(all.slice(i, i + 2000));
  }
  async ask(requests) {
    const replies = await this.rpc('deskwork.batch', { requests: requests.map(({ command, method, params }) => (command ? { command, params } : { method, params })) });
    return replies.map((r, i) => { if ('error' in r && !requests[i].optional) throw vbaError(1004, String(r.error).replace(/^invalid parameters for `[^`]*`: /, '')); return r.ok; });
  }
}

/** Groups cell keys into rectangles: runs along each row, then equal runs in rows that follow each other. */
export function blocks(keys) {
  keys.sort((a, b) => a - b); const done = []; let open = [];
  for (let i = 0; i < keys.length;) {
    const r = Math.floor(keys[i] / WIDE), runs = [];
    while (i < keys.length && Math.floor(keys[i] / WIDE) === r) { const c1 = keys[i] % WIDE; let c2 = c1; while (keys[++i] === r * WIDE + c2 + 1) c2++; runs.push({ r1: r, r2: r, c1, c2 }); }
    const next = [];
    for (const run of runs) { const above = open.find((o) => o.r2 === r - 1 && o.c1 === run.c1 && o.c2 === run.c2); if (above) { above.r2 = r; next.push(above); } else next.push(run); }
    done.push(...open.filter((o) => !next.includes(o))); open = next;
  }
  return [...done, ...open];
}

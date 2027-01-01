// Keeps track of what a workbook open in Grid holds besides its sheets, and puts it in the file on every save.
import { freshHead } from './vba.js';
import { NOTHING, modulesWith, putInside, readInside } from './store.js';
import { ask } from '../side.js';
import { extOf } from '../files.js';
import { hasMacros } from '../macros/project.js';

/** Changes that weren't saved yet, from this version or an earlier one that kept them in the browser only. */
export function patchFrom(kept = {}) {
  const { macro, ...k } = kept;
  if (Array.isArray(k.queries)) { const list = k.queries; k.queries = { set: list.filter((q) => q.edited).map(({ name, source }) => ({ name, source })), gone: [], renamed: {} }; k.tables = Object.fromEntries(list.filter((q) => q.table).map((q) => [q.name, q.table])); if (!list.length) { delete k.queries; delete k.tables; } }
  if (macro?.trim() && !k.macros) k.macros = { set: [{ name: 'MyMacros', kind: 'standard', source: freshHead('MyMacros') + macro }], gone: [] };
  return k;
}
export class Inside {
  constructor(engine) { this.engine = engine; this.now = { ...NOTHING }; this.main = undefined; this.plain = false; }
  async open(file) {
    this.name = file?.name; if (!file) return;
    this.now = await readInside(file.bytes.slice(0)).catch((e) => { console.error(e); return { ...NOTHING, broken: true }; });
  }
  /** Which workbook the editor is showing. Null when the editor can't say. */
  async books() { try { const [r] = await this.engine.request('deskwork.batch', { requests: [{ command: 'window.list', params: {} }] }); return Array.isArray(r.ok) ? r.ok : r.ok?.windows ?? null; } catch { return null; } }
  /** Called once the editor has been given the file. It opens it a little later, next to or instead of a blank "Book1". */
  async opened() {
    for (let i = 0; this.main === undefined && i < 300; i++) { const now = await this.books(); if (now) this.find(now); if (this.main === undefined) await new Promise((ok) => { setTimeout(ok, i < 50 ? 100 : 1000); }); }
  }
  find(now) {
    if (!this.name) { this.main = now.find((b) => b.active)?.doc; return; }
    const stem = (t) => t.replace(/\.[^.]+$/, '').replace(/ \(imported\)$/, ''), named = now.filter((b) => /\.\w+$/.test(b.title)), mine = named.find((b) => stem(b.title) === stem(this.name)) ?? (named.length === 1 ? named[0] : null); this.main = mine?.doc;
  }
  /** Whether the editor is showing some other workbook, opened from its own File menu. Saving that one must not replace this file. */
  async elsewhere() { const now = await this.books(); if (!now) return false; if (this.main === undefined) this.find(now); return now.find((b) => b.active)?.doc !== this.main; }
  modules(patch) { return modulesWith(this.now, patch.macros); }

  /** That other workbook as a file. Only the editor knows its macros, so it is asked for them. */
  async other(name, bytes) {
    const [r] = await this.engine.request('deskwork.batch', { requests: [{ command: 'file.saveBytes', params: { format: 'xlsm' } }] }), b = r.ok && Uint8Array.from(atob(r.ok.base64), (c) => c.charCodeAt(0));
    return b && hasMacros(b) ? { name: r.ok.name, bytes: b.buffer } : { name, bytes };
  }

  /** Gives { name, bytes, left, skipped } to store, or null when the person changed their mind. `left` is what stays unsaved. */
  async save(name, bytes, file, patch) {
    const ext = extOf(file?.name ?? name), stem = (file?.name ?? name).replace(/\.[^.]+$/, ''), has = this.now.project || this.modules(patch).some((m) => m.source); let macros = ext === 'xlsm';
    if (this.now.broken && macros && !this.plain) { if (await ask('This workbook can\'t be saved with its macros', 'Its macros couldn\'t be read, so they can\'t be saved. The original file still has them.', ['Save a copy without macros', 'Cancel'], 1) === 'Cancel') return null; this.plain = true; }
    if (this.now.broken) macros = false;
    if (has && ext !== 'xlsm' && !this.plain) {
      const say = await ask('Save the macros too?', `Excel keeps macros only in .xlsm files. This saves a new file, ${stem}.xlsm, with the macros in it.`, ['Save as .xlsm', 'Save without macros', 'Cancel'], 0);
      if (say === 'Cancel') return null; macros = say === 'Save as .xlsm'; this.plain = !macros;
    }
    const r = await putInside(bytes, this.now, patch, { macros }), lost = (this.now.loose ?? []).filter((m) => (m.kind === 'document' || m.kind === 'form') && /^\s*(?:(?:public|private|friend|static)\s+)*(?:sub|function|property)\b/im.test(m.source)).map((m) => m.name);
    this.now = { ...r.inside, ...(macros ? {} : { project: this.now.project, codes: this.now.codes, book: this.now.book, loose: this.now.loose, locked: this.now.locked }) };
    const left = {}; if (!macros && patch.macros) left.macros = patch.macros; const bad = new Set(r.skipped.map((s) => s.name)); if (bad.size) left.queries = { set: patch.queries.set.filter((q) => bad.has(q.name)), gone: [], renamed: Object.fromEntries(Object.entries(patch.queries.renamed ?? {}).filter(([, to]) => bad.has(to))) };
    const keepName = file && extOf(file.name) === (macros ? 'xlsm' : 'xlsx'); return { name: keepName ? file.name : `${stem}.${macros ? 'xlsm' : 'xlsx'}`, bytes: r.bytes, left, skipped: r.skipped, lost: macros ? lost : [] };
  }
}

// What a workbook holds besides its sheets: macros, queries and the data model. Grid's engine keeps some of it only as it
// was when the file was opened and drops the rest, so everything here is put back, with any changes, each time a file is saved.
import { parse } from '../queries/parse.js';
import { openZip } from '../lib/zip.js';
import { openContainer, readProject } from '../macros/project.js';
import { Package, attr, plain, xml } from './package.js';
import { SCHEMA, isMashup, utf16, writeMashup } from './mashup.js';
import { freshHead, isBook, isLocked, readModules, splitHead, writeProject } from './vba.js';

const OURS = 'https://m4roon3d.github.io/deskwork/2027/workbook', isOurs = (text) => text.includes(`xmlns="${OURS}"`);
const MACRO_BOOK = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml', VBA = 'application/vnd.ms-office.vbaProject';
export const NOTHING = { project: null, codes: new Map(), book: null, mashup: null, own: {}, locked: false };
const sheetTags = (book) => [...book.matchAll(/<sheet\b[^>]*>/g)].map(([t]) => ({ id: attr(t, 'sheetId'), name: attr(t, 'name'), rel: attr(t, 'r:id') }));

/** Reads it all from a file's bytes. */
export async function readInside(bytes) {
  if (!openZip(bytes)) { const s = openContainer(new Uint8Array(bytes)); return { ...NOTHING, loose: s ? readProject(s) : [], locked: !!s && isLocked(s) }; }
  const p = new Package(bytes), book = await p.text('xl/workbook.xml');
  if (!book) { const part = p.names.find((n) => /(^|\/)vbaProject\.bin$/i.test(n)), s = part && openContainer(await p.get(part)); return { ...NOTHING, loose: s ? readProject(s) : [], locked: !!s && isLocked(s) }; } // .xlsb
  const out = { ...NOTHING, codes: new Map(), own: {} }, links = await p.links(), vba = links.find((l) => l.kind === 'vbaProject');
  if (vba && p.has(vba.path)) {
    out.project = await p.get(vba.path); try { const s = openContainer(out.project); out.locked = !!s && isLocked(s); } catch (e) { console.warn(e); } out.book = attr(/<workbookPr\b[^>]*>/.exec(book)?.[0] ?? '', 'codeName') ?? null;
    for (const t of sheetTags(book)) { const path = links.find((l) => l.id === t.rel)?.path, code = path && attr(/<sheetPr\b[^>]*>/.exec((await p.zip.text(path, 65536)) ?? '')?.[0] ?? '', 'codeName'); if (code) out.codes.set(t.id, code); }
  }
  for (const c of await p.customParts()) { if (isMashup(c.text)) out.mashup = c.text; else if (isOurs(c.text)) try { out.own = JSON.parse(plain(/<state>([^<]*)<\/state>/.exec(c.text)[1])); } catch (e) { console.warn(e); } }
  return out;
}

/** The modules a save would write: what the file has, with the changes made here. */
export function modulesWith(inside, patch) {
  const list = inside.project ? readModules(inside.project) : (inside.loose ?? []).filter((m) => m.kind !== 'document' && m.kind !== 'form'), set = patch?.set ?? [], gone = patch?.gone ?? [];
  return [...list.filter((m) => !gone.includes(m.name) || set.some((x) => x.name === m.name)).map((m) => ({ ...m, ...set.find((x) => x.name === m.name) })), ...set.filter((x) => !list.some((m) => m.name === x.name))];
}
const changed = (patch) => !!(patch?.set?.length || patch?.gone?.length);

/**
 * Puts everything into `bytes`, a workbook Grid's engine just wrote. `patch` is what was changed here:
 * { macros: { set, gone }, queries: { set, gone, renamed }, tables, model }. `macros: false` leaves all macros out, and
 * `macros: true` makes the kind of file that can hold them even if there are none.
 * Gives { bytes, inside, skipped }, where `inside` is what the new file holds.
 */
export async function putInside(bytes, inside, patch = {}, { macros } = {}) {
  const p = new Package(bytes), skipped = [], links = await p.links();
  await putMacros(p, links, inside, macros === false ? null : patch.macros, macros);
  const parts = await p.customParts(), old = parts.find((c) => isMashup(c.text)), ours = parts.filter((c) => isOurs(c.text));
  const q = patch.queries, good = (q?.set ?? []).filter((x) => { try { parse(x.source); return true; } catch (e) { skipped.push({ name: x.name, why: e.message, line: e.line }); return false; } });
  const gone = q?.gone ?? [], names = Object.fromEntries(Object.entries(q?.renamed ?? {}).filter(([from, to]) => from !== to && !skipped.some((s) => s.name === to)));
  let mashup = inside.mashup ?? old?.text ?? null; if (good.length || (mashup && (gone.length || Object.keys(names).length))) mashup = await writeMashup(mashup, { set: good, gone, renamed: names });
  if (mashup && mashup !== old?.text) await p.putCustom(old?.name, utf16(mashup), SCHEMA);
  const renamed = { ...inside.renamed }; for (const [from, to] of Object.entries(names)) { const first = Object.keys(renamed).find((k) => renamed[k] === from) ?? from; renamed[first] = to; }
  if (Object.keys(renamed).length && p.has('xl/connections.xml')) await p.edit('xl/connections.xml', (t) => t.replace(/<connection\b[^]*?(?:<\/connection>|\/>)/g, (c) => { const at = /Location=(?:&quot;)?([^;"&]+)/.exec(c)?.[1], to = at && renamed[plain(at)]; return to ? c.replaceAll(`Location=${at}`, () => `Location=${xml(to)}`).replaceAll(`[${at}]`, () => `[${xml(to)}]`).replace(`name="Query - ${at}"`, () => `name="Query - ${xml(to)}"`) : c; }));
  const own = { ...inside.own, ...(patch.model ? { model: patch.model } : {}), ...(patch.tables ? { tables: patch.tables } : {}) };
  for (const o of ours) await p.removeCustom(o.name);
  if (own.model?.tables?.length || own.model?.measures?.length || Object.keys(own.tables ?? {}).length) await p.putCustom(null, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<deskwork xmlns="${OURS}"><about>Queries' tables and the data model made in Deskwork</about><state>${xml(JSON.stringify(own))}</state></deskwork>`, OURS);
  const out = await p.bytes(); return { bytes: out.buffer, inside: { ...await readInside(out), renamed }, skipped };
}

async function putMacros(p, links, inside, patch, wanted) {
  const at = links.find((l) => l.kind === 'vbaProject')?.path ?? 'xl/vbaProject.bin', had = links.some((l) => l.kind === 'vbaProject');
  const any = inside.project || changed(patch) || inside.loose?.some((m) => m.kind !== 'document' && m.kind !== 'form');
  if (wanted === false || !any) { if (wanted) await p.type('xl/workbook.xml', MACRO_BOOK); if (had && wanted === false) { await p.unlink(at); await p.remove(at); await p.type('xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'); } return; }
  const sheets = sheetTags(await p.text('xl/workbook.xml')).map((t) => ({ ...t, path: links.find((l) => l.id === t.rel)?.path })), codes = new Map(inside.codes); let { project } = inside, book = inside.book;
  const own = new Map(); for (const s of sheets) { const c = attr(/<sheetPr\b[^>]*>/.exec((s.path && await p.zip.text(s.path, 65536)) ?? '')?.[0] ?? '', 'codeName'); if (c) own.set(s.id, c); } // A chart sheet is copied whole, so it still has its own.
  if (!project || changed(patch)) {
    if (inside.locked) throw new Error('This workbook\'s macros are locked with a password, so they can\'t be changed here.');
    let list = modulesWith(inside, patch);
    // The workbook and every sheet have a module of their own, which goes when the sheet does.
    const here = new Set(sheets.map((s) => s.id)), left = [...codes].filter(([id]) => !here.has(id)).map(([, c]) => c.toLowerCase()); list = list.filter((m) => !(m.kind === 'document' && left.includes(m.name.toLowerCase())));
    const taken = () => new Set(list.map((m) => m.name.toLowerCase())), docs = []; let n = 1;
    if (!list.some(isBook)) { const name = taken().has('thisworkbook') ? 'ThisWorkbook1' : 'ThisWorkbook'; docs.push({ name, kind: 'document', source: freshHead(name, 'book') }); book = name; } else book ??= list.find(isBook).name;
    for (const s of sheets) { const c = codes.get(s.id) ?? own.get(s.id); if (c && taken().has(c.toLowerCase())) { codes.set(s.id, c); continue; } const used = new Set([...taken(), ...docs.map((m) => m.name.toLowerCase())]); while (used.has(`sheet${n}`)) n++; codes.set(s.id, `Sheet${n}`); docs.push({ name: `Sheet${n}`, kind: 'document', source: freshHead(`Sheet${n}`, 'sheet') }); }
    const first = list.findIndex((m) => m.kind !== 'document'); list.splice(first < 0 ? list.length : first, 0, ...docs); project = writeProject(project, list);
  }
  p.set(at, project); if (!had) await p.link('vbaProject', 'vbaProject.bin', 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'); await p.type(at, VBA); await p.type('xl/workbook.xml', MACRO_BOOK);
  const named = (tag, code) => (/\scodeName="/.test(tag) ? tag.replace(/\scodeName="[^"]*"/, () => ` codeName="${xml(code)}"`) : tag.replace(/^<[\w:]+/, (t) => `${t} codeName="${xml(code)}"`));
  if (book) await p.edit('xl/workbook.xml', (t) => (/<workbookPr\b/.test(t) ? t.replace(/<workbookPr\b[^>]*>/, (x) => named(x, book)) : t.replace(/(<workbook\b[^>]*>(?:\s*<fileVersion\b[^>]*\/>)?(?:\s*<fileSharing\b[^>]*\/>)?)/, (x) => `${x}<workbookPr codeName="${xml(book)}"/>`)));
  for (const s of sheets) { const code = codes.get(s.id); if (code && s.path && own.get(s.id) !== code) await p.edit(s.path, (t) => (/<sheetPr\b/.test(t.slice(0, 65536)) ? t.replace(/<sheetPr\b[^>]*>/, (x) => named(x, code)) : t.replace(/<(?:work|chart)sheet\b[^>]*>/, (x) => `${x}<sheetPr codeName="${xml(code)}"/>`))); }
}
/** A module made here, as the file will hold it. */
export const moduleText = (m, old) => { const [lead] = splitHead(old?.source ?? ''); return (lead || freshHead(m.name, m.kind)) + splitHead(m.source)[1]; };

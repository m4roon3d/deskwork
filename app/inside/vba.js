// Writes a VBA project: the Office binary container ([MS-CFB]) and the project in it ([MS-OVBA]). It holds source code
// only, never compiled code, as the format asks of programs other than Office. Excel compiles it when it opens the file.
import { decompress, findStreams, openContainer, readDirectory, readProject } from '../macros/project.js';

/** [MS-OVBA] 2.4.1.3: the opposite of decompress(). */
export function compress(src) {
  const out = [1];
  for (let from = 0; from < src.length; from += 4096) {
    const end = Math.min(from + 4096, src.length), head = out.length, seen = new Map(); out.push(0, 0);
    for (let p = from; p < end;) {
      const flagAt = out.length; out.push(0);
      for (let bit = 0; bit < 8 && p < end; bit++) {
        let bits = 4; while ((1 << bits) < p - from) bits++;
        const most = Math.min((0xffff >> bits) + 3, end - p); let best = 0, back = 0;
        if (most >= 3) { const places = seen.get(src[p] | src[p + 1] << 8 | src[p + 2] << 16) ?? []; for (let j = places.length - 1; j >= Math.max(0, places.length - 48); j--) { const c = places[j]; let n = 0; while (n < most && src[c + n] === src[p + n]) n++; if (n > best) { best = n; back = p - c; if (n === most) break; } } }
        const step = best >= 3 ? best : 1;
        if (best >= 3) { const token = (back - 1) << (16 - bits) | (best - 3); out.push(token & 255, token >> 8); out[flagAt] |= 1 << bit; } else out.push(src[p]);
        for (let i = 0; i < step; i++, p++) if (p + 2 < end) { const k = src[p] | src[p + 1] << 8 | src[p + 2] << 16; if (seen.has(k)) seen.get(k).push(p); else seen.set(k, [p]); }
      }
    }
    if (out.length - head - 2 > 4096) { out.length = head + 2; for (let i = 0; i < 4096; i++) out.push(from + i < end ? src[from + i] : 0); out[head] = 0xff; out[head + 1] = 0x3f; continue; }
    const size = out.length - head - 3; out[head] = size & 255; out[head + 1] = size >> 8 | 0xb0;
  }
  return Uint8Array.from(out);
}

/** An Office binary file holding { path: bytes }. */
export function buildContainer(streams, folders = new Map()) {
  const S = 512, MINI = 64, CUT = 4096, END = 0xfffffffe, FREE = 0xffffffff, root = { name: 'Root Entry', type: 5, kids: [] };
  const folder = (path) => { let at = root, full = ''; for (const part of path.split('/').filter(Boolean)) { full += `${part}/`; let n = at.kids.find((k) => k.type === 1 && k.name === part); if (!n) at.kids.push(n = { name: part, type: 1, kids: [], id: folders.get(full) }); at = n; } return at; };
  for (const [path, bytes] of Object.entries(streams)) { const cut = path.lastIndexOf('/') + 1; folder(path.slice(0, cut)).kids.push({ name: path.slice(cut), type: 2, bytes, kids: [] }); }
  for (const path of folders.keys()) folder(path);
  // Each folder's contents are a red-black tree ordered by name length, then by name.
  const entries = [root], order = (a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1);
  (function number(n) { for (const k of n.kids) { k.at = entries.length; entries.push(k); } for (const k of n.kids) number(k); })(root);
  const tree = (list, depth, red) => { if (!list.length) return null; const mid = list.length >> 1, n = list[mid]; n.red = depth === red; n.left = tree(list.slice(0, mid), depth + 1, red); n.right = tree(list.slice(mid + 1), depth + 1, red); return n; };
  for (const n of entries) if (n.kids.length) { const full = Math.log2(n.kids.length + 1); n.child = tree([...n.kids].sort(order), 0, Number.isInteger(full) ? -1 : Math.floor(full)); }
  const fat = [], body = [], put = (bytes) => { if (!bytes.length) return END; const n = Math.ceil(bytes.length / S), first = fat.length; for (let i = 0; i < n; i++) fat.push(i === n - 1 ? END : first + i + 1); const b = new Uint8Array(n * S); b.set(bytes); body.push(b); return first; };
  const small = [], miniFat = []; let smallSize = 0;
  for (const n of entries) if (n.type === 2) {
    if (!n.bytes.length) n.start = END; else if (n.bytes.length >= CUT) n.start = put(n.bytes);
    else { const c = Math.ceil(n.bytes.length / MINI), b = new Uint8Array(c * MINI); b.set(n.bytes); n.start = miniFat.length; for (let i = 0; i < c; i++) miniFat.push(i === c - 1 ? END : n.start + i + 1); small.push(b); smallSize += b.length; }
  }
  const store = new Uint8Array(smallSize); { let o = 0; for (const b of small) { store.set(b, o); o += b.length; } } root.start = put(store); root.size = smallSize;
  const words = (list, fill) => { const n = Math.ceil(list.length / 128) * 128, a = new Uint8Array(n * 4), v = new DataView(a.buffer); for (let i = 0; i < n; i++) v.setUint32(i * 4, list[i] ?? fill, true); return a; };
  const miniAt = put(words(miniFat, FREE)), miniCount = Math.ceil(miniFat.length / 128), dir = new Uint8Array(Math.ceil(entries.length / 4) * S), dv = new DataView(dir.buffer);
  for (let i = 0; i < dir.length / 128; i++) {
    const o = i * 128, n = entries[i]; for (const f of [68, 72, 76]) dv.setUint32(o + f, FREE, true); if (!n) continue;
    for (let c = 0; c < n.name.length; c++) dv.setUint16(o + c * 2, n.name.charCodeAt(c), true); dv.setUint16(o + 64, n.name.length * 2 + 2, true); dir[o + 66] = n.type; dir[o + 67] = n.red ? 0 : 1;
    if (n.left) dv.setUint32(o + 68, n.left.at, true); if (n.right) dv.setUint32(o + 72, n.right.at, true); if (n.child) dv.setUint32(o + 76, n.child.at, true); if (n.id) dir.set(n.id, o + 80);
    dv.setUint32(o + 116, n.type === 1 ? 0 : n.start, true); dv.setUint32(o + 120, n.type === 2 ? n.bytes.length : n.size ?? 0, true);
  }
  const dirAt = put(dir); let fatCount = 1; while (fatCount * 128 < fat.length + fatCount) fatCount++; if (fatCount > 109) throw new Error('These macros are too large to save.');
  const fatAt = fat.length; for (let i = 0; i < fatCount; i++) fat.push(0xfffffffd); body.push(words(fat, FREE));
  const head = new Uint8Array(S), h = new DataView(head.buffer); head.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  h.setUint16(24, 0x3e, true); h.setUint16(26, 3, true); h.setUint16(28, 0xfffe, true); h.setUint16(30, 9, true); h.setUint16(32, 6, true); h.setUint32(44, fatCount, true); h.setUint32(48, dirAt, true); h.setUint32(56, CUT, true); h.setUint32(60, miniAt, true); h.setUint32(64, miniCount, true); h.setUint32(68, END, true);
  for (let i = 0; i < 109; i++) h.setUint32(76 + i * 4, i < fatCount ? fatAt + i : FREE, true);
  const out = new Uint8Array(S + body.reduce((n, b) => n + b.length, 0)); out.set(head); let o = S; for (const b of body) { out.set(b, o); o += b.length; }
  return out;
}

// Text in a VBA project is in the project's own code page, which browsers can read but not write.
const pages = new Map();
function encoder(page) {
  if (page === 'utf-8') return (s) => new TextEncoder().encode(s);
  let map = pages.get(page);
  if (!map) {
    pages.set(page, map = new Map()); const d = new TextDecoder(page), add = (...b) => { const c = d.decode(Uint8Array.from(b)); if (c.length === 1 && c !== '\ufffd' && !map.has(c)) map.set(c, b); };
    for (let i = 0; i < 256; i++) add(i); if (!/^(windows|mac)/.test(page)) for (let a = 0x81; a < 0xff; a++) for (let b = 0x40; b < 0xff; b++) add(a, b);
  }
  return (s) => { const out = []; for (const c of s) out.push(...(map.get(c) ?? [63])); return Uint8Array.from(out); };
}
const wide = (s) => { const b = new Uint8Array(s.length * 2), v = new DataView(b.buffer); for (let i = 0; i < s.length; i++) v.setUint16(i * 2, s.charCodeAt(i), true); return b; };
const join = (...parts) => { const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0)); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; } return out; };
const record = (id, body = new Uint8Array(0)) => { const h = new Uint8Array(6), v = new DataView(h.buffer); v.setUint16(0, id, true); v.setUint32(2, body.length, true); return join(h, body); };
const num = (n, size) => { const b = new Uint8Array(size), v = new DataView(b.buffer); if (size === 2) v.setUint16(0, n, true); else v.setUint32(0, n, true); return b; };

/** [MS-OVBA] 2.4.3: how the project's protection settings are written. */
export function seal(data, id, seed = Math.floor(Math.random() * 256)) {
  const key = [...id].reduce((n, c) => n + c.charCodeAt(0), 0) & 255, out = [seed, seed ^ 2, seed ^ key]; let plain = key, e1 = out[2], e2 = out[1];
  const put = (b) => { const c = b ^ (e2 + plain & 255); out.push(c); e2 = e1; e1 = c; plain = b; };
  for (let i = (seed & 6) / 2; i > 0; i--) put(7); for (const b of num(data.length, 4)) put(b); for (const b of data) put(b);
  return out.map((b) => b.toString(16).padStart(2, '0')).join('').toUpperCase();
}
export function unseal(hex) {
  const b = hex.match(/../g).map((x) => parseInt(x, 16)), seed = b[0], key = seed ^ b[2]; let plain = key, e1 = b[2], e2 = b[1]; const all = [];
  for (const c of b.slice(3)) { const v = c ^ (e2 + plain & 255); all.push(v); e2 = e1; e1 = c; plain = v; }
  return all.slice((seed & 6) / 2 + 4);
}
/** Whether someone locked this project with a password. */
export function isLocked(streams) {
  const at = findStreams(streams); if (!at?.project) return false; const t = new TextDecoder('windows-1252').decode(streams[at.project]), of = (k) => new RegExp(`^${k}="([0-9A-F]+)"`, 'm').exec(t)?.[1];
  const state = of('CMG'), password = of('DPB'); return !!(state && unseal(state)[0] & 1 || password && unseal(password).length > 1);
}

const LIBRARIES = [['stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'], ['Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library']];
function blankDirectory() {
  const a = (s) => new TextEncoder().encode(s), none = new Uint8Array(0), name = a('VBAProject');
  const version = new Uint8Array(12), v = new DataView(version.buffer); v.setUint16(0, 9, true); v.setUint32(2, 4, true); v.setUint32(6, 1, true); v.setUint16(10, 1, true);
  return join(record(1, num(1, 4)), record(2, num(0x409, 4)), record(0x14, num(0x409, 4)), record(3, num(1252, 2)), record(4, name), record(5), record(0x40), record(6), record(0x3d), record(7, num(0, 4)), record(8, num(0, 4)), version, record(0xc), record(0x3c, none),
    ...LIBRARIES.flatMap(([n, lib]) => [record(0x16, a(n)), record(0x3e, wide(n)), record(0xd, join(num(lib.length, 4), a(lib), new Uint8Array(6)))]));
}
const head = (name, base, [predeclared, exposed, derived, custom]) => `Attribute VB_Name = "${name}"\r\n${base ? `Attribute VB_Base = "0{${base}}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = ${predeclared}\r\nAttribute VB_Exposed = ${exposed}\r\nAttribute VB_TemplateDerived = ${derived}\r\nAttribute VB_Customizable = ${custom}\r\n` : ''}`;
const BOOK = '00020819-0000-0000-C000-000000000046', SHEET = '00020820-0000-0000-C000-000000000046', CLASS = 'FCFB3D2A-A0FA-1068-A738-08002B3371B5';
export const freshHead = (name, kind) => (kind === 'class' ? head(name, CLASS, ['False', 'False', 'False', 'False']) : kind === 'book' ? head(name, BOOK, ['True', 'True', 'False', 'True']) : kind === 'sheet' ? head(name, SHEET, ['True', 'True', 'False', 'True']) : head(name, '', []));
/** A module's code without the lines Excel hides, and those lines. */
export const splitHead = (source) => { const h = /^(?:Attribute VB_[^\r\n]*(?:\r\n|\r|\n))*/.exec(source)[0]; return [h, source.slice(h.length)]; };
export const isBook = (m) => m.kind === 'document' && (m.source.includes(BOOK) || (!m.source.includes(SHEET) && /^ThisWorkbook$/i.test(m.name)));

/**
 * Makes the project again with these modules. `modules` is the whole list: { name, kind, source }.
 * Forms, references and settings in `bytes`, the project there was, stay as they are.
 */
export function writeProject(bytes, modules) {
  const folders = new Map(), old = bytes ? openContainer(bytes, folders) : {}, at = bytes ? findStreams(old) : { base: 'VBA/', dir: 'VBA/dir', root: '', project: 'PROJECT' }; if (!at) throw new Error('The macros in this workbook can\'t be changed here.');
  const { page, before, modules: had } = bytes ? readDirectory(decompress(old[at.dir])) : { page: 'windows-1252', before: blankDirectory(), modules: [] }, enc = encoder(page), strip = (path) => path.slice(at.root.length);
  const known = new Map(had.map((m) => [m.name.toLowerCase(), m])), out = {}, keep = new Map([...folders].filter(([p]) => p.startsWith(at.root) && p !== at.root).map(([p, id]) => [strip(p), id]));
  // Everything that isn't code stays: what forms look like, licences, and so on.
  for (const [path, b] of Object.entries(old)) if (path.startsWith(at.root) && !path.startsWith(at.base) && !/^PROJECT(wm)?$/.test(strip(path))) out[strip(path)] = b;
  const gone = had.filter((m) => !modules.some((x) => x.name.toLowerCase() === m.name.toLowerCase())).map((m) => m.name);
  for (const g of gone) { for (const p of Object.keys(out)) if (p.startsWith(`${g}/`)) delete out[p]; for (const p of keep.keys()) if (p.startsWith(`${g}/`)) keep.delete(p); }
  const dir = [before, record(0xf, num(modules.length, 2)), record(0x13, num(0xffff, 2))], names = [];
  for (const m of modules) {
    const was = known.get(m.name.toLowerCase()), stream = was?.stream ?? m.name, n = enc(m.name), about = was?.about ?? '';
    dir.push(record(0x19, n), record(0x47, wide(m.name)), record(0x1a, enc(stream)), record(0x32, wide(stream)), record(0x1c, enc(about)), record(0x48, wide(about)), record(0x31, num(0, 4)), record(0x1e, num(was?.help ?? 0, 4)), record(0x2c, num(0xffff, 2)), record(m.kind === 'standard' ? 0x21 : 0x22), ...(was?.flags ?? []).map((f) => record(f)), record(0x2b));
    names.push(n, [0], wide(m.name), [0, 0]); out[`VBA/${stream}`] = compress(enc(m.source.replace(/\r\n|\r|\n/g, '\r\n')));
  }
  out['VBA/dir'] = compress(join(...dir, record(0x10))); out['VBA/_VBA_PROJECT'] = Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, 0, 0); out.PROJECTwm = join(...names, [0, 0]);
  const text = new TextDecoder(page); let lines;
  if (bytes) lines = text.decode(old[at.project]).split(/\r?\n/);
  else { const id = `{${crypto.randomUUID().toUpperCase()}}`; lines = [`ID="${id}"`, 'Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"', `CMG="${seal([0, 0, 0, 0], id)}"`, `DPB="${seal([0], id)}"`, `GC="${seal([255], id)}"`, '', '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '', '[Workspace]', '']; }
  const lost = new Set(gone.map((g) => g.toLowerCase())), of = (l) => /^(?:Document|Module|Class|BaseClass)=([^/]+)/i.exec(l)?.[1].toLowerCase(), space = lines.findIndex((l) => /^\[Workspace\]/i.test(l));
  lines = lines.filter((l, i) => !(lost.has(of(l)) || (space >= 0 && i > space && lost.has(/^([^=]+)=/.exec(l)?.[1].toLowerCase()))));
  const fresh = modules.filter((m) => !known.has(m.name.toLowerCase())), last = lines.reduce((n, l, i) => (of(l) ? i : n), lines.findIndex((l) => /^ID=/i.test(l)));
  lines.splice(last + 1, 0, ...fresh.map((m) => (m.kind === 'document' ? `Document=${m.name}/&H00000000` : m.kind === 'class' ? `Class=${m.name}` : `Module=${m.name}`)));
  const end = lines.findIndex((l) => /^\[Workspace\]/i.test(l)); if (end >= 0) lines.splice(end + 1, 0, ...fresh.map((m) => `${m.name}=0, 0, 0, 0, C`));
  out.PROJECT = enc(lines.join('\r\n'));
  return buildContainer(out, keep);
}
export const readModules = (bytes) => { const s = openContainer(bytes); return s ? readProject(s) : []; };

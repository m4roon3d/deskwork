// Reads the macros out of a workbook: the Office binary container ([MS-CFB]) and the VBA project in it ([MS-OVBA]).
import { openZip } from '../lib/zip.js';

/** The streams of an Office binary file as { path: bytes }, or null when it isn't one. `folders` collects each folder's class id. */
export function openContainer(bytes, folders) {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), u32 = (o) => v.getUint32(o, true), u16 = (o) => v.getUint16(o, true);
  if (bytes.length < 512 || u32(0) !== 0xe011cfd0 || u32(4) !== 0xe11ab1a1) return null;
  const size = 1 << u16(30), mini = 1 << u16(32), sector = (n) => (n + 1) * size, per = size / 4, END = 0xfffffffa;
  const fatSectors = []; for (let i = 0; i < 109; i++) { const s = u32(76 + i * 4); if (s < END) fatSectors.push(s); }
  for (let s = u32(68), n = 0; s < END && n++ < 1e5;) { for (let i = 0; i < per - 1; i++) { const x = u32(sector(s) + i * 4); if (x < END) fatSectors.push(x); } s = u32(sector(s) + (per - 1) * 4); }
  const next = (s) => u32(sector(fatSectors[Math.floor(s / per)]) + (s % per) * 4);
  const chain = (s) => { const parts = [], seen = new Set(); for (; s < END && !seen.has(s) && sector(s) < bytes.length; s = next(s)) { seen.add(s); parts.push(bytes.subarray(sector(s), sector(s) + size)); } const out = new Uint8Array(parts.length * size); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; } return out; };
  const dir = chain(u32(48)), dv = new DataView(dir.buffer), miniFat = chain(u32(60)), mf = new DataView(miniFat.buffer);
  const entry = (i) => { const o = i * 128, len = Math.max(0, dv.getUint16(o + 64, true) - 2); return { name: new TextDecoder('utf-16le').decode(dir.subarray(o, o + len)), type: dir[o + 66], left: dv.getUint32(o + 68, true), right: dv.getUint32(o + 72, true), child: dv.getUint32(o + 76, true), start: dv.getUint32(o + 116, true), size: dv.getUint32(o + 120, true) }; };
  const root = entry(0), store = chain(root.start), cutoff = u32(56), out = {}, seen = new Set();
  const read = (e) => {
    if (e.size >= cutoff) return chain(e.start).slice(0, e.size);
    const b = new Uint8Array(e.size);
    for (let s = e.start, o = 0, n = 0; s < END && o < e.size && n++ < 1e6; s = mf.getUint32(s * 4, true), o += mini) b.set(store.subarray(s * mini, s * mini + Math.min(mini, e.size - o)), o);
    return b;
  };
  (function walk(i, path) {
    if (i >= dir.length / 128 || seen.has(i)) return; seen.add(i);
    const e = entry(i); walk(e.left, path);
    if (e.type === 2) out[path + e.name] = read(e); else if (e.type === 1) { folders?.set(`${path}${e.name}/`, dir.slice(i * 128 + 80, i * 128 + 96)); walk(e.child, `${path}${e.name}/`); }
    walk(e.right, path);
  })(root.child, '');
  return out;
}

/** [MS-OVBA] 2.4.1: 4096-byte chunks of literals and back-references. */
export function decompress(src, at = 0) {
  if (src[at] !== 1) throw new Error('not compressed VBA');
  const out = [];
  for (let p = at + 1; p + 1 < src.length;) {
    const head = src[p] | src[p + 1] << 8, end = Math.min(src.length, p + (head & 0xfff) + 3); p += 2;
    if (!(head & 0x8000)) { for (; p < end; p++) out.push(src[p]); continue; }
    const from = out.length;
    while (p < end) {
      const flags = src[p++];
      for (let bit = 0; bit < 8 && p < end; bit++) {
        if (!(flags >> bit & 1)) { out.push(src[p++]); continue; }
        const token = src[p] | src[p + 1] << 8; p += 2;
        let bits = 4; while ((1 << bits) < out.length - from) bits++;
        const lengthMask = 0xffff >> bits, back = (token >> (16 - bits)) + 1;
        for (let n = (token & lengthMask) + 3, i = out.length - back; n > 0; n--) out.push(out[i++]);
      }
    }
  }
  return Uint8Array.from(out);
}

const PAGES = { 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 874: 'windows-874', 10000: 'macintosh', 65001: 'utf-8' };
export const pageName = (cp) => PAGES[cp] ?? (cp >= 1250 && cp <= 1258 ? `windows-${cp}` : 'windows-1252');
/** The project's directory: what comes before its modules, as bytes, and each module's record. */
export function readDirectory(d) {
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength), out = { page: 'windows-1252', before: d, modules: [] };
  let text = new TextDecoder('windows-1252'), now = null;
  for (let p = 0; p + 6 <= d.length;) {
    const id = v.getUint16(p, true); let size = v.getUint32(p + 2, true); if (id === 0xf) out.before = d.subarray(0, p); p += 6;
    if (id === 9) size = 6; // The version record gives its reserved field as its size.
    const body = d.subarray(p, p + size); p += size;
    if (id === 3) { out.page = pageName(v.getUint16(p - size, true)); text = new TextDecoder(out.page); }
    else if (id === 0x19) out.modules.push(now = { name: text.decode(body), stream: '', offset: 0, procedural: true, flags: [] });
    else if (id === 0x47 && now) now.name = new TextDecoder('utf-16le').decode(body);
    else if (id === 0x1a && now) now.stream = text.decode(body);
    else if (id === 0x32 && now) now.stream = new TextDecoder('utf-16le').decode(body);
    else if (id === 0x48 && now) now.about = new TextDecoder('utf-16le').decode(body);
    else if (id === 0x31 && now) now.offset = new DataView(body.buffer, body.byteOffset, 4).getUint32(0, true);
    else if (id === 0x1e && now) now.help = new DataView(body.buffer, body.byteOffset, 4).getUint32(0, true);
    else if (id === 0x22 && now) now.procedural = false;
    else if ((id === 0x25 || id === 0x28) && now) now.flags.push(id);
  }
  return out;
}
export const findStreams = (streams) => { const dir = Object.keys(streams).find((k) => /(^|\/)VBA\/dir$/i.test(k)); return dir && { dir, base: dir.slice(0, -3), root: dir.slice(0, -7), project: Object.keys(streams).find((k) => /(^|\/)PROJECT$/.test(k)) }; };
/** The project's modules: [{ name, kind, source }], in the project's order. */
export function readProject(streams) {
  const at = findStreams(streams); if (!at) return [];
  const { page, modules } = readDirectory(decompress(streams[at.dir])), text = new TextDecoder(page), kinds = new Map();
  for (const line of at.project ? text.decode(streams[at.project]).split(/\r?\n/) : []) {
    const m = /^(Document|Module|Class|BaseClass)=([^/]+)/i.exec(line); if (m) kinds.set(m[2].toLowerCase(), { document: 'document', module: 'standard', class: 'class', baseclass: 'form' }[m[1].toLowerCase()]);
  }
  return modules.map((m) => {
    const raw = streams[at.base + m.stream]; if (!raw) return null;
    return { name: m.name, kind: kinds.get(m.name.toLowerCase()) ?? (m.procedural ? 'standard' : 'class'), source: text.decode(decompress(raw, m.offset)) };
  }).filter(Boolean);
}

const attr = (tag, name) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
const plain = (s) => s?.replace(/&(lt|gt|quot|apos|amp);/g, (_, k) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[k]));
/** Everything a macro needs from the file: its modules, and which sheet each `Sheet1`-style code name means. */
export async function readMacros(buffer) {
  const bytes = new Uint8Array(buffer), direct = openContainer(bytes);
  if (direct) return { modules: readProject(direct), codeNames: {} };
  const zip = openZip(bytes), part = zip?.names.find((n) => /(^|\/)vbaProject\.bin$/i.test(n));
  if (!part) return { modules: [], codeNames: {} };
  const streams = openContainer(await zip.get(part)), codeNames = {};
  const [book, rels] = [await zip.text('xl/workbook.xml'), await zip.text('xl/_rels/workbook.xml.rels')];
  if (book && rels) {
    const targets = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map(([t]) => [attr(t, 'Id'), attr(t, 'Target')]));
    for (const [tag] of book.matchAll(/<sheet\b[^>]*>/g)) {
      const path = targets.get(attr(tag, 'r:id')) ?? '', start = await zip.text(path.startsWith('/') ? path.slice(1) : `xl/${path}`, 4096).catch(() => null);
      const code = start && attr(/<sheetPr\b[^>]*>/.exec(start)?.[0] ?? '', 'codeName'); if (code) codeNames[code] = plain(attr(tag, 'name'));
    }
  }
  return { modules: streams ? readProject(streams) : [], codeNames };
}

/** Whether a workbook has macros, without reading them. */
export const hasMacros = (buffer) => !!openZip(buffer)?.names.some((n) => /(^|\/)vbaProject\.bin$/i.test(n));

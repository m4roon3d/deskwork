// Changes files inside a workbook. Everything that isn't touched is copied across exactly as it was.
import { openZip } from '../lib/zip.js';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const te = new TextEncoder();
export const attr = (tag, name) => plain(new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]);
export const plain = (s) => s?.replace(/&(?:(lt|gt|quot|apos|amp)|#(\d+)|#x([\da-f]+));/gi, (_, k, d, h) => (k ? { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[k.toLowerCase()] : String.fromCodePoint(d ? Number(d) : parseInt(h, 16))));
export const xml = (s) => String(s).replace(/[<>&"]/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' }[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[\r\n\t]/g, (c) => `&#${c.charCodeAt(0)};`);

let table;
function crc32(b) {
  table ??= Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ n >>> 1 : n >>> 1; return n; });
  let c = -1; for (let i = 0; i < b.length; i++) c = table[(c ^ b[i]) & 255] ^ c >>> 8; return (c ^ -1) >>> 0;
}
async function deflate(b) {
  let out; try { out = new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer()); } catch { return null; }
  return out.length < b.length ? out : null;
}
/** Builds a zip from [{ name, method, crc, full, raw }]. */
export function zip(files) {
  const parts = [], index = []; let at = 0;
  for (const f of files) {
    const name = te.encode(f.name), head = new Uint8Array(30 + name.length), v = new DataView(head.buffer);
    v.setUint32(0, 0x04034b50, true); v.setUint16(4, 20, true); v.setUint16(6, 0x800, true); v.setUint16(8, f.method, true); v.setUint16(12, 0x21, true);
    v.setUint32(14, f.crc, true); v.setUint32(18, f.raw.length, true); v.setUint32(22, f.full, true); v.setUint16(26, name.length, true); head.set(name, 30);
    const c = new Uint8Array(46 + name.length), w = new DataView(c.buffer);
    w.setUint32(0, 0x02014b50, true); w.setUint16(4, 20, true); c.set(head.subarray(4, 28), 6); w.setUint32(42, at, true); c.set(name, 46);
    parts.push(head, f.raw); index.push(c); at += head.length + f.raw.length;
  }
  const size = index.reduce((n, c) => n + c.length, 0), end = new Uint8Array(22), v = new DataView(end.buffer);
  v.setUint32(0, 0x06054b50, true); v.setUint16(8, files.length, true); v.setUint16(10, files.length, true); v.setUint32(12, size, true); v.setUint32(16, at, true);
  const out = new Uint8Array(at + size + 22); let o = 0; for (const p of [...parts, ...index, end]) { out.set(p, o); o += p.length; }
  return out;
}
export async function pack(name, content) {
  const b = typeof content === 'string' ? te.encode(content) : content, small = await deflate(b);
  return { name, method: small ? 8 : 0, crc: crc32(b), full: b.length, raw: small ?? b };
}

export class Package {
  constructor(bytes) { this.zip = openZip(bytes); if (!this.zip) throw new Error('This isn\'t a workbook.'); this.changed = new Map(); }
  get names() { return [...new Set([...this.zip.names, ...this.changed.keys()])].filter((n) => this.changed.get(n) !== null); }
  has(name) { return this.changed.has(name) ? this.changed.get(name) !== null : this.zip.names.includes(name); }
  async get(name) { const c = this.changed.get(name); return c === undefined ? this.zip.get(name) : typeof c === 'string' ? te.encode(c) : c; }
  async text(name) { const b = await this.get(name); return b && new TextDecoder().decode(b); }
  set(name, content) { this.changed.set(name, content); }
  /** Takes a part out, with its own relationships and its entry in the list of types. */
  async remove(name) { this.changed.set(name, null); const r = name.replace(/([^/]+)$/, '_rels/$1.rels'); if (this.has(r)) this.changed.set(r, null); await this.edit('[Content_Types].xml', (t) => t.replace(/<Override\b[^>]*\/>/g, (o) => (attr(o, 'PartName') === `/${name}` ? '' : o))); }
  async edit(name, change) { const t = await this.text(name) ?? ''; const next = change(t); if (next !== t) this.set(name, next); }
  async type(name, type) {
    await this.edit('[Content_Types].xml', (t) => { const line = `<Override PartName="/${name}" ContentType="${type}"/>`; let found = false; t = t.replace(/<Override\b[^>]*\/>/g, (o) => { if (attr(o, 'PartName') !== `/${name}`) return o; found = true; return line; }); return found ? t : t.replace('</Types>', `${line}</Types>`); });
  }
  /** What the workbook points to: [{ id, kind, path }]. */
  async links() {
    return [...(await this.text('xl/_rels/workbook.xml.rels') ?? '').matchAll(/<Relationship\b[^>]*>/g)].map(([t]) => { const to = attr(t, 'Target') ?? ''; return { id: attr(t, 'Id'), kind: (attr(t, 'Type') ?? '').split('/').pop(), path: to.startsWith('/') ? to.slice(1) : `xl/${to}`.replace(/[^/]+\/\.\.\//g, '') }; });
  }
  async link(kind, target, uri = REL + kind) {
    const used = new Set((await this.links()).map((l) => l.id)); let n = used.size + 1; while (used.has(`rId${n}`)) n++;
    await this.edit('xl/_rels/workbook.xml.rels', (t) => t.replace('</Relationships>', `<Relationship Id="rId${n}" Type="${uri}" Target="${target}"/></Relationships>`));
  }
  async unlink(path) { const gone = (await this.links()).filter((l) => l.path === path).map((l) => l.id); await this.edit('xl/_rels/workbook.xml.rels', (t) => t.replace(/<Relationship\b[^>]*\/>/g, (r) => (gone.includes(attr(r, 'Id')) ? '' : r))); }
  async bytes() {
    const files = [];
    for (const name of this.zip.names) if (!this.changed.has(name)) files.push(this.zip.raw(name)); else if (this.changed.get(name) !== null) files.push(await pack(name, this.changed.get(name)));
    for (const [name, c] of this.changed) if (c !== null && !this.zip.names.includes(name)) files.push(await pack(name, c));
    return zip(files);
  }

  // Custom XML parts: Office's own place for data that other programs keep in a file.
  async customParts() {
    const out = []; for (const name of this.names.filter((n) => /^customXml\/item\d+\.xml$/i.test(n))) { const b = await this.get(name); out.push({ name, text: new TextDecoder(b[0] === 0xff && b[1] === 0xfe ? 'utf-16le' : b[0] === 0xfe && b[1] === 0xff ? 'utf-16be' : 'utf-8').decode(b) }); } return out;
  }
  async putCustom(name, content, schema) {
    if (name) return this.set(name, content);
    let n = 1; while (this.has(`customXml/item${n}.xml`) || this.has(`customXml/itemProps${n}.xml`)) n++;
    const id = crypto.randomUUID().toUpperCase();
    this.set(`customXml/item${n}.xml`, content);
    this.set(`customXml/itemProps${n}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n<ds:datastoreItem ds:itemID="{${id}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${schema}"/></ds:schemaRefs></ds:datastoreItem>`);
    this.set(`customXml/_rels/item${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}customXmlProps" Target="itemProps${n}.xml"/></Relationships>`);
    await this.type(`customXml/itemProps${n}.xml`, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml');
    await this.edit('[Content_Types].xml', (t) => (/<Default\b[^>]*Extension="xml"/i.test(t) ? t : t.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="xml" ContentType="application/xml"/>')));
    await this.link('customXml', `../customXml/item${n}.xml`);
  }
  async removeCustom(name) { const props = name.replace(/item(\d+)\.xml$/, 'itemProps$1.xml'); await this.unlink(name); await this.remove(name); if (this.has(props)) await this.remove(props); }
}

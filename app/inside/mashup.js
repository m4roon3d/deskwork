// Writes queries into a workbook the way Power Query keeps them ([MS-QDEFF]), so Excel lists them under Queries & Connections.
import { parse } from '../queries/parse.js';
import { Package, pack, plain, xml, zip } from './package.js';
export const SCHEMA = 'http://schemas.microsoft.com/DataMashup', isMashup = (text) => /<(?:\w+:)?DataMashup\b/.test(text);
const te = new TextEncoder(), td = new TextDecoder(), DECL = '<?xml version="1.0" encoding="utf-8"?>';
const PERMISSIONS = `${DECL}<PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>`;
const ITEMS = `${DECL}<LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item></Items></LocalPackageMetadataFile>`;
const blank = async () => zip(await Promise.all([pack('Config/Package.xml', `${DECL}<Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns="http://schemas.microsoft.com/DataMashup"><Version>2.72.0.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>en-US</Culture></Package>`),
  pack('[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>`), pack('Formulas/Section1.m', 'section Section1;\r\n')]));
const int = (n) => { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, n, true); return b; };
const join = (parts) => { const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0)); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; } return out; };
/** The pieces of the container: the package of code, who may run it, what Excel remembers about each query, and a checksum. */
async function split(text) {
  const code = text && /<(?:\w+:)?DataMashup\b[^>]*>([\sA-Za-z0-9+/=]+)</.exec(text)?.[1]; if (!code) return { parts: await blank(), permissions: te.encode(PERMISSIONS), items: ITEMS, content: new Uint8Array(0) };
  const b = Uint8Array.from(atob(code.replace(/\s/g, '')), (c) => c.charCodeAt(0)), v = new DataView(b.buffer); let p = 4; const take = () => { const n = v.getUint32(p, true), out = b.subarray(p + 4, p + 4 + n); p += 4 + n; return out; };
  const parts = take(), permissions = take(), meta = take(), m = new DataView(meta.buffer, meta.byteOffset, meta.byteLength), size = meta.length >= 8 ? m.getUint32(4, true) : 0, at = 8 + size, more = meta.length >= at + 4 ? m.getUint32(at, true) : 0;
  return { parts, permissions, items: size ? td.decode(meta.subarray(8, at)) : ITEMS, content: meta.subarray(at + 4, at + 4 + more) };
}
const word = (n) => (/^[\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{N}_]*)*$/u.test(n) && !/^(?:and|as|each|else|error|false|if|in|is|let|meta|not|null|or|otherwise|section|shared|then|true|try|type)$/.test(n) ? n : `#"${n.replace(/"/g, '""')}"`);
/** Changes the code text query by query, so comments and anything else between them stays. */
export function editSection(code, { set = [], gone = [], renamed = {} }) {
  const { members } = parse(code, { section: true }), cuts = [];
  for (const m of members) {
    const to = renamed[m.name], q = set.find((x) => x.name === (to ?? m.name)); if (to) { cuts.push([m.at.word, m.at.wordEnd, word(to)]); m.name = to; }
    if (gone.includes(m.name) && !q && !to) cuts.push([m.at.start, m.at.end + /^\s*/.exec(code.slice(m.at.end))[0].length, '']); else if (q && q.source.trim() !== code.slice(m.at.from, m.at.to)) cuts.push([m.at.from, m.at.to, q.source.trim()]);
  }
  let out = code; for (const [from, to, text] of cuts.sort((a, b) => b[0] - a[0])) out = out.slice(0, from) + text + out.slice(to);
  if (!out.endsWith('\n')) out += '\r\n';
  for (const q of set) if (!members.some((m) => m.name === q.name)) out += `\r\nshared ${word(q.name)} = ${q.source.trim()};\r\n`;
  return out;
}
const named = (s) => { try { return decodeURIComponent(s.replace(/&amp;/g, '&')); } catch { return s; } };
const path = (n) => `Section1/${encodeURIComponent(n)}`;
/** Gives the custom part's new text, as Excel writes it. `text` is the part there was, or null. */
export async function writeMashup(text, patch) {
  const was = await split(text), box = new Package(was.parts), code = (await box.text('Formulas/Section1.m') ?? 'section Section1;\r\n').replace(/^\ufeff/, ''), next = editSection(code, patch); if (next === code && text) return text;
  parse(next, { section: true }); box.set('Formulas/Section1.m', next); const parts = await box.bytes(); let { items } = was;
  const names = parse(next, { section: true }).members.map((m) => m.name), before = new Set(parse(code, { section: true }).members.map((m) => m.name));
  // Excel's notes on queries that are gone go too. New queries start as "connection only".
  items = items.replace(/<Item>[^]*?<\/Item>/g, (t) => { const at = /<ItemPath>([^<]*)<\/ItemPath>/.exec(t)?.[1], n = at && named(at.split('/')[1] ?? ''); const to = patch.renamed?.[n]; if (to) return t.replace(/<ItemPath>[^<]*/, () => `<ItemPath>${xml([path(to), ...at.split('/').slice(2).map(plain)].join('/'))}`); return n && before.has(n) && !names.includes(n) ? '' : t; }).replace(/<Items\s*\/>/, '<Items></Items>');
  items = items.replace('</Items>', names.filter((n) => !before.has(n) && !Object.values(patch.renamed ?? {}).includes(n)).map((n) => `<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${xml(path(n))}</ItemPath></ItemLocation><StableEntries><Entry Type="IsPrivate" Value="l0" /><Entry Type="FillEnabled" Value="l0" /><Entry Type="FillObjectType" Value="sConnectionOnly" /><Entry Type="FillToDataModelEnabled" Value="l0" /></StableEntries></Item><Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${xml(path(n))}/Source</ItemPath></ItemLocation><StableEntries /></Item>`).join('') + '</Items>');
  // The checksum is tied to the Windows account that wrote it. One zero byte is the format's way to say there isn't one.
  const meta = te.encode(items), bytes = join([int(0), int(parts.length), parts, int(was.permissions.length), was.permissions, int(meta.length + was.content.length + 12), int(0), int(meta.length), meta, int(was.content.length), was.content, int(1), Uint8Array.of(0)]);
  let s = ''; for (let i = 0; i < bytes.length; i += 32768) s += String.fromCharCode(...bytes.subarray(i, i + 32768));
  const open = /<(?:\w+:)?DataMashup\b[^>]*>/.exec(text ?? '')?.[0] ?? `<DataMashup xmlns="${SCHEMA}">`, tag = /<((?:\w+:)?DataMashup)/.exec(open)[1];
  return `<?xml version="1.0" encoding="utf-16"?>${open}${btoa(s)}</${tag}>`;
}
export const utf16 = (s) => { const b = new Uint8Array(s.length * 2 + 2), v = new DataView(b.buffer); v.setUint16(0, 0xfeff, true); for (let i = 0; i < s.length; i++) v.setUint16(i * 2 + 2, s.charCodeAt(i), true); return b; };

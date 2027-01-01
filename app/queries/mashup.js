// Finds a workbook's queries ([MS-QDEFF]) and which table on a sheet each one fills.
import { openZip } from '../lib/zip.js';
import { parse } from './parse.js';
const attr = (tag, name) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1], plain = (s) => s?.replace(/&(lt|gt|quot|apos|amp);/g, (_, k) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[k]));
const readXml = (b) => new TextDecoder(b[0] === 0xff && b[1] === 0xfe ? 'utf-16le' : b[0] === 0xfe && b[1] === 0xff ? 'utf-16be' : 'utf-8').decode(b);
export async function readQueries(buffer) {
  const zip = openZip(buffer); if (!zip) return [];
  let code = null;
  for (const n of zip.names.filter((x) => /^customXml\/item\d+\.xml$/i.test(x))) {
    const m = /<DataMashup\b[^>]*?>([\sA-Za-z0-9+/=]+)<\/DataMashup>/.exec(readXml(await zip.get(n))); if (!m) continue;
    const b = Uint8Array.from(atob(m[1].replace(/\s/g, '')), (c) => c.charCodeAt(0)), size = new DataView(b.buffer).getUint32(4, true); code = await openZip(b.slice(8, 8 + size))?.text('Formulas/Section1.m'); break;
  }
  if (!code) return [];
  const { members } = parse(code.replace(/^\ufeff/, ''), { section: true }), fills = new Map(), connections = new Map();
  for (const [t] of ((await zip.text('xl/connections.xml')) ?? '').matchAll(/<connection\b[^]*?(?:<\/connection>|\/>)/g)) { const from = /Location=(?:&quot;|")?([^;"&]+)/i.exec(t)?.[1] ?? /^Query - (.*)$/.exec(plain(attr(t, 'name')) ?? '')?.[1]; if (from) connections.set(attr(t, 'id'), plain(from)); }
  for (const n of zip.names.filter((x) => /^xl\/tables\/_rels\/.*\.rels$/.test(x))) { const q = /Target="(?:\.\.|\/xl)\/(queryTables\/[^"]+)"/.exec(await zip.text(n))?.[1], table = await zip.text(n.replace('_rels/', '').replace(/\.rels$/, '')); if (!q || !table) continue; const query = connections.get(attr((await zip.text(`xl/${q}`)) ?? '', 'connectionId')); if (query) fills.set(query, plain(attr(table, 'displayName'))); }
  return members.map((m) => ({ name: m.name, source: m.source, table: fills.get(m.name) ?? null }));
}

// Reads the cells of an .xlsx file chosen as a source, as the tables `Excel.Workbook` gives: one for each sheet and one for each table.
import { openZip } from '../lib/zip.js';
import { MError, Table, date, datetime, time } from './values.js';
const plain = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|quot|apos|amp));/gi, (_, x, d, n) => (x ? String.fromCodePoint(parseInt(x, 16)) : d ? String.fromCodePoint(+d) : { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[n])).replace(/_x([0-9A-F]{4})_/g, (_, x) => String.fromCharCode(parseInt(x, 16)));
const attr = (tag, name) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
const texts = (xml) => [...xml.replace(/<rPh\b[^]*?<\/rPh>/g, '').matchAll(/<t\b[^>]*?(?:\/>|>([^]*?)<\/t>)/g)].map((m) => plain(m[1] ?? '')).join('');
const col = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const DATES = { 14: 'date', 15: 'date', 16: 'date', 17: 'date', 18: 'time', 19: 'time', 20: 'time', 21: 'time', 22: 'datetime', 45: 'time', 46: 'time', 47: 'time' };
const kindOfFormat = (code) => { const c = code.replace(/"[^"]*"|\\.|\[(?!h|m|s)[^\]]*\]/gi, '').split(';')[0], d = /[dy]|mmm/i.test(c), t = /[hs]/i.test(c); return d && t ? 'datetime' : d ? 'date' : t ? 'time' : null; };

export async function readWorkbook(bytes) {
  const zip = openZip(bytes); if (!zip || !zip.names.includes('xl/workbook.xml')) throw new MError('DataFormat.Error', 'That file isn\'t an Excel workbook this can read. Save it as .xlsx and choose it again.');
  const [book, rels, strings, styles] = await Promise.all(['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml', 'xl/styles.xml'].map((n) => zip.text(n)));
  const shared = strings ? [...strings.matchAll(/<si\b[^>]*?(?:\/>|>([^]*?)<\/si>)/g)].map((m) => texts(m[1] ?? '')) : [], target = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map(([t]) => [attr(t, 'Id'), attr(t, 'Target')]));
  const custom = new Map([...(styles ?? '').matchAll(/<numFmt\b[^>]*>/g)].map(([t]) => [attr(t, 'numFmtId'), kindOfFormat(plain(attr(t, 'formatCode') ?? ''))])), xfs = [...(/<cellXfs\b[^]*?<\/cellXfs>/.exec(styles ?? '')?.[0] ?? '').matchAll(/<xf\b[^>]*>/g)].map(([t]) => { const id = attr(t, 'numFmtId'); return custom.has(id) ? custom.get(id) : DATES[id] ?? null; });
  const off = /<workbookPr\b[^>]*date1904="(?:1|true)"/.test(book) ? 1462 : 0, make = { date, datetime, time: (n) => (n < 1 ? time(n) : datetime(n)) }, out = [], tables = [];
  for (const [tag] of book.matchAll(/<sheet\b[^>]*>/g)) {
    const to = target.get(attr(tag, 'r:id')) ?? '', path = to.startsWith('/') ? to.slice(1) : `xl/${to}`, xml = await zip.text(path); if (!xml) continue;
    const grid = new Map(); let r1 = Infinity, r2 = 0, c1 = Infinity, c2 = 0, r = 0;
    for (const m of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([^]*?)<\/row>)/g)) {
      r = +(attr(m[1], 'r') ?? r + 1); let c = 0;
      for (const x of (m[2] ?? '').matchAll(/<c\b([^>]*?)(?:\/>|>([^]*?)<\/c>)/g)) {
        const ref = attr(x[1], 'r'); c = ref ? col(/^[A-Z]+/.exec(ref)[0]) : c + 1; const t = attr(x[1], 't'), raw = /<v\b[^>]*>([^]*?)<\/v>/.exec(x[2] ?? '')?.[1]; let v = null;
        if (t === 'inlineStr') v = texts(x[2]); else if (raw === undefined) continue; else if (t === 's') v = shared[+raw] ?? ''; else if (t === 'str') v = plain(raw); else if (t === 'b') v = raw === '1'; else if (t === 'e') v = new MError('DataFormat.Error', 'The cell holds an error.', plain(raw)); else { const k = xfs[+(attr(x[1], 's') ?? 0)], n = Number(raw); v = k ? make[k](n + (k === 'time' ? 0 : off)) : n; }
        let row = grid.get(r); if (!row) grid.set(r, row = new Map()); row.set(c, v); r1 = Math.min(r1, r); r2 = Math.max(r2, r); c1 = Math.min(c1, c); c2 = Math.max(c2, c);
      }
    }
    const block = (a, b, d, e) => Array.from({ length: Math.max(0, d - a + 1) }, (_, i) => Array.from({ length: e - b + 1 }, (_, j) => grid.get(a + i)?.get(b + j) ?? null));
    const data = r2 ? new Table(Array.from({ length: c2 - c1 + 1 }, (_, i) => `Column${i + 1}`), block(r1, c1, r2, c2)) : new Table([], []);
    out.push({ name: plain(attr(tag, 'name') ?? ''), data, kind: 'Sheet', hidden: /hidden/i.test(attr(tag, 'state') ?? '') });
    const mine = await zip.text(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    for (const [t] of (mine ?? '').matchAll(/<Relationship\b[^>]*\/table"[^>]*>/g)) { const p = attr(t, 'Target'), x = await zip.text(p.startsWith('/') ? p.slice(1) : 'xl/' + p.replace(/^\.\.\//, '')); if (!x) continue; const ref = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(attr(x, 'ref') ?? ''); if (!ref) continue; const names = [...x.matchAll(/<tableColumn\b[^>]*>/g)].map(([y]) => plain(attr(y, 'name'))), totals = +(attr(x, 'totalsRowCount') ?? 0); tables.push({ name: plain(attr(x, 'displayName') ?? ''), data: new Table(names, block(+ref[2] + 1, col(ref[1]), +ref[4] - totals, col(ref[3]))), kind: 'Table', hidden: false }); }
  }
  return [...out, ...tables];
}

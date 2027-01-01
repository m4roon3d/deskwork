// Queries are worked out here, away from the page, so a long one can be stopped.
import { MError } from './values.js';
import { steps } from './evaluate.js';
import { runQuery, toGrid, toText } from './run.js';
let n = 0; const waiting = new Map();
const ask = (what, ...args) => new Promise((ok, no) => { waiting.set(++n, [ok, no]); postMessage({ ask: what, id: n, args }); });
onmessage = async ({ data }) => {
  if (data.reply) { const w = waiting.get(data.reply); waiting.delete(data.reply); return data.error ? w[1](new MError('DataSource.Error', data.error)) : w[0](data.value); }
  const { members, name, source, step, preview, locale } = data;
  try {
    let list = []; if (preview) { try { list = steps(source); } catch { /* the run below says what's wrong */ } }
    const v = await runQuery({ members, name, source, step, locale, known: {}, ask: { names: () => ask('names'), table: (x) => ask('table', x), file: async (p) => new Uint8Array(await ask('file', p)) } });
    postMessage({ done: preview ? { ...toText(v, 100), steps: list } : toGrid(v) });
  } catch (e) { if (!(e instanceof MError) && e?.name !== 'MSyntax' && e?.line === undefined) console.error(e); postMessage({ failed: { text: e.message, line: e.line, detail: typeof e.detail === 'string' ? e.detail : null } }); }
};

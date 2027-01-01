// Macros run here, away from the page, so a stuck one can always be stopped.
import { listMacros, runMacro } from './run.js';
let n = 0; const waiting = new Map();
const ask = (what, ...args) => new Promise((ok, no) => { waiting.set(++n, [ok, no]); postMessage({ ask: what, id: n, args }); });
const tell = (what, ...args) => postMessage({ tell: what, args });
onmessage = async ({ data }) => {
  if (data.reply) { const w = waiting.get(data.reply); waiting.delete(data.reply); return data.error ? w[1](new Error(data.error)) : w[0](data.value); }
  if (data.list) return postMessage({ listed: listMacros(data.list) });
  const page = { rpc: (m, p) => ask('rpc', m, p), message: (...a) => ask('message', ...a), input: (...a) => ask('input', ...a), status: (t) => tell('status', t), print: (t) => tell('print', t), saveSoon: () => tell('save'), wait: (ms) => new Promise((ok) => setTimeout(ok, ms)), fileName: () => data.fileName };
  postMessage({ finished: await runMacro({ ...data.run, page }) });
};

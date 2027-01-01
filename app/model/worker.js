// The data model's engine, kept off the page so a long calculation can be stopped. model.js is made by scripts/build-model.sh.
import start, { call, open } from './model.js';
const ready = start();
onmessage = async ({ data }) => { await ready; const text = data.open ? open(new Uint8Array(data.open)) : call(JSON.stringify(data.send)); postMessage({ id: data.id, ...JSON.parse(text) }); };

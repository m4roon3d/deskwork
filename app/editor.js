import { paintFlags } from './flags.js';
import { Engine } from './engine.js';
import { TYPES, download, extOf, getFile, noteFile, putFile, writeTo } from './files.js';
import { mountPanel } from './ai/panel.js';
import { macrosPanel } from './macros/panel.js';
import { modelPanel } from './model/panel.js';
import { queriesPanel } from './queries/panel.js';
import { hasMacros } from './macros/project.js';
import { Inside, patchFrom } from './inside/session.js';
import { mountTools } from './tools.js';
import { mountTouch, wanted } from './touch.js';
paintFlags();
const $ = (id) => document.getElementById(id), q = new URLSearchParams(location.search);
const app = q.get('app') === 'grid' ? 'grid' : 'draft';
document.body.dataset.app = app;
let file = null, dirty = false, unsaved = false, pending = null, kept = {};
const engine = new Engine($('frame'), app), inside = app === 'grid' ? new Inside(engine) : null;

const title = () => { $('name').textContent = file?.name ?? (app === 'grid' ? 'New workbook' : 'New document'); document.title = `${$('name').textContent} - ${document.body.dataset[app]}`; };
const state = (text = dirty || unsaved ? 'Unsaved changes' : pending ? 'Not on your computer yet' : file ? 'Saved' : '') => { $('state').textContent = text; };
function toast(text, action, run) {
  $('toast').hidden = false; $('toast-text').textContent = text;
  $('toast-action').hidden = !action; $('toast-action').textContent = action ?? '';
  $('toast-action').onclick = () => { $('toast').hidden = true; run?.(); };
}
$('toast-close').onclick = () => { $('toast').hidden = true; };

engine.addEventListener('ready', async () => {
  const id = q.get('id');
  file = id ? await getFile(id).catch(() => null) : null;
  if (id && !file?.bytes) { file = null; toast('That file is no longer kept in this browser. Open it again from the home screen.'); }
  kept = patchFrom(file?.kept); unsaved = Object.keys(kept).length > 0; if (inside) await inside.open(file); await engine.start(file); inside?.opened();
  title(); state(unsaved ? undefined : ''); $('loading').hidden = true; $('ask').disabled = $('save').disabled = $('tool').disabled = false;
  if (tools && file?.bytes && hasMacros(file.bytes)) toast('This workbook has macros. They only run if you start them.', 'Show macros', () => tools.show('Macros'));
  if (wanted()) mountTouch({ engine, app, frame: $('frame'), root: $('touch'), say: toast });
});
engine.addEventListener('failed', (e) => {
  $('loading').hidden = false; $('loading').textContent = 'The editor needs a browser with WebGPU or WebGL 2. Update this browser, or turn on hardware acceleration in its settings.';
  console.error(e.detail.error);
});
engine.addEventListener('dirty', (e) => { dirty = e.detail.dirty; if (!working) state(); });
addEventListener('beforeunload', (e) => { if (dirty || pending || working || (unsaved && !file?.id)) e.preventDefault(); });

/** Every file the editor saves or exports arrives here, one at a time. */
let working = null;
engine.addEventListener('save', (e) => { const job = (working ?? Promise.resolve()).then(() => saved(e.detail)).catch((err) => { console.error(err); unsaved = true; toast(`Not saved. ${err.message}`); }).finally(() => { if (working === job) { working = null; state(); } }); working = job; });
async function saved({ name, bytes, export: copy }) {
  const isDocument = !copy && ['docx', 'docm', 'dotx', 'odt', 'rtf', 'xlsx', 'xlsm', 'xltx'].includes(extOf(name));
  if (!isDocument) { download(name, bytes); return toast(`${name} was downloaded.`); }
  let shown = name, sameFile = file && extOf(file.name) === extOf(name) && file.name === name, left = {}, note = '';
  const patch = kept;
  if (inside) {
    if (await inside.elsewhere()) { ({ name, bytes } = await inside.other(name, bytes)); await putFile({ name, app, bytes: bytes.slice(0) }).catch(() => {}); download(name, bytes); return toast(`${name} was downloaded, and a copy is in Recent files. ${file ? `${file.name} wasn't changed.` : ''}`); }
    state('Saving'); const r = await inside.save(name, bytes, file, patch); if (!r) { unsaved = true; return; }
    ({ name: shown, bytes, left } = r); sameFile = file?.name === shown;
    const bad = r.skipped[0]; if (bad) note = ` The query ${bad.name} has a mistake${bad.line ? ` on line ${bad.line}` : ''}, so this change to it isn't in the workbook yet.`; if (r.lost.length) note += ` Code behind ${r.lost.join(', ')} couldn't be carried over from the older file.`;
    if (file?.id && !sameFile) await noteFile(file.id, {}).catch(() => {});
  }
  const handle = sameFile ? file.handle : null;
  file = { ...await putFile({ id: sameFile ? file.id : undefined, name: shown, app, bytes: bytes.slice(0), handle, kept: kept === patch ? left : kept }).catch(() => ({ name: shown, app, handle })), bytes };
  if (kept === patch) { kept = left; tools?.saved(); } // Otherwise something changed while this was being saved, and waits for the next save.
  unsaved = Object.keys(kept).length > 0;
  if (file.id) history.replaceState(null, '', `editor.html?app=${app}&id=${file.id}`);
  title();
  if (handle) { await store(handle, bytes); if (note && !pending) toast(`Saved.${note}`); return; }
  if (window.showSaveFilePicker) { pending = bytes; return toast(`Choose where to keep ${shown}.${note}`, 'Choose a place', chooseplace); }
  download(shown, bytes); toast(`${shown} was downloaded, and a copy is in Recent files.${note}`);
}
async function store(handle, bytes) {
  try { await writeTo(handle, bytes); pending = null; state(); }
  catch (err) {
    pending = bytes; state();
    if (err.name === 'NotAllowedError' || err.name === 'SecurityError') toast(`Your browser needs your permission to change ${file.name}.`, 'Allow and save', () => store(handle, bytes));
    else toast(`${file.name} couldn't be changed. It may have moved.`, 'Choose a place', chooseplace);
  }
}
async function chooseplace() {
  const bytes = pending;
  try {
    const handle = await showSaveFilePicker({ suggestedName: file.name, types: [{ description: app === 'grid' ? 'Excel workbook' : 'Word document', accept: { 'application/octet-stream': ['.' + (extOf(file.name) || TYPES[app].save)] } }] });
    file = { ...await putFile({ ...file, name: handle.name, bytes: bytes.slice(0), handle, kept }), bytes }; title(); await store(handle, bytes);
  } catch (err) { if (err.name === 'AbortError') toast('Not saved to your computer yet. A copy is in Recent files.', 'Choose a place', chooseplace); else throw err; }
}
$('save').onclick = () => engine.save().catch((err) => toast(err.message));
mountPanel({ engine, app, root: $('panel'), toggle: $('ask') });
let tools = null;
/** Keeps people out of the sheet while a tool is changing it. */
const cover = (text) => { $('cover').hidden = !text; $('cover').textContent = text ?? ''; $('frame').inert = !!text; $('save').disabled = !!text; };
if (app === 'grid') { $('tool').hidden = false; /** Reads or stores something that belongs with this file but isn't in it. */
  const keep = (what, value) => { if (value === undefined) return kept[what]; kept = { ...kept, [what]: value }; unsaved = true; state(); if (file?.id) noteFile(file.id, kept).catch((e) => console.warn(e)); return value; };
  const shared = { engine, inside, file: () => file, save: () => $('save').click(), cover, keep }; tools = mountTools({ root: $('tools'), toggle: $('tool'), tools: [macrosPanel(shared), queriesPanel(shared), modelPanel(shared)] }); }
title();
window.deskwork = { engine }; // for the automated tests

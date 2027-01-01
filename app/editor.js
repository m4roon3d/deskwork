import { paintFlags } from './flags.js';
import { Engine } from './engine.js';
import { TYPES, download, extOf, getFile, noteFile, putFile, writeTo } from './files.js';
import { mountPanel } from './ai/panel.js';
import { macrosPanel } from './macros/panel.js';
import { modelPanel } from './model/panel.js';
import { queriesPanel } from './queries/panel.js';
import { hasMacros } from './macros/project.js';
import { mountTools } from './tools.js';
import { mountTouch, wanted } from './touch.js';
paintFlags();
const $ = (id) => document.getElementById(id), q = new URLSearchParams(location.search);
const app = q.get('app') === 'grid' ? 'grid' : 'draft';
document.body.dataset.app = app;
let file = null, dirty = false, pending = null, kept = {};
const engine = new Engine($('frame'), app);

const title = () => { $('name').textContent = file?.name ?? (app === 'grid' ? 'New workbook' : 'New document'); document.title = `${$('name').textContent} - ${document.body.dataset[app]}`; };
const state = (text) => { $('state').textContent = text; };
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
  kept = file?.kept ?? {}; await engine.start(file);
  title(); state(''); $('loading').hidden = true; $('ask').disabled = $('save').disabled = $('tool').disabled = false;
  if (tools && file?.bytes && hasMacros(file.bytes)) toast('This workbook has macros. They only run if you start them.', 'Show macros', () => tools.show('Macros'));
  if (wanted()) mountTouch({ engine, app, frame: $('frame'), root: $('touch'), say: toast });
});
engine.addEventListener('failed', (e) => {
  $('loading').hidden = false; $('loading').textContent = 'The editor needs a browser with WebGPU or WebGL 2. Update this browser, or turn on hardware acceleration in its settings.';
  console.error(e.detail.error);
});
engine.addEventListener('dirty', (e) => { dirty = e.detail.dirty; state(dirty ? 'Unsaved changes' : file ? 'Saved' : ''); });
addEventListener('beforeunload', (e) => { if (dirty || pending) e.preventDefault(); });

/** Every file the editor saves or exports arrives here. */
engine.addEventListener('save', async (e) => {
  const { name, bytes } = e.detail;
  const isDocument = !e.detail.export && ['docx', 'docm', 'dotx', 'odt', 'rtf', 'xlsx', 'xlsm', 'xltx'].includes(extOf(name));
  if (!isDocument) { download(name, bytes); return toast(`${name} was downloaded.`); }
  const sameFile = file && extOf(file.name) === extOf(name) && (file.name === name || app === 'grid');
  const handle = sameFile ? file.handle : null, shown = sameFile ? file.name : name;
  file = await putFile({ id: sameFile ? file.id : undefined, name: shown, app, bytes: bytes.slice(0), handle, kept }).catch(() => ({ name: shown, app, handle }));
  if (file.id) history.replaceState(null, '', `editor.html?app=${app}&id=${file.id}`);
  title();
  if (handle) return store(handle, bytes);
  if (window.showSaveFilePicker) { pending = bytes; state('Not on your computer yet'); return toast(`Choose where to keep ${shown}.`, 'Choose a place', chooseplace); }
  download(shown, bytes); state('Saved'); toast(`${shown} was downloaded, and a copy is in Recent files.`);
});
async function store(handle, bytes) {
  try { await writeTo(handle, bytes); pending = null; state('Saved'); }
  catch (err) {
    pending = bytes; state('Not saved to your file yet');
    if (err.name === 'NotAllowedError' || err.name === 'SecurityError') toast(`Your browser needs your permission to change ${file.name}.`, 'Allow and save', () => store(handle, bytes));
    else toast(`${file.name} couldn't be changed. It may have moved.`, 'Choose a place', chooseplace);
  }
}
async function chooseplace() {
  const bytes = pending;
  try {
    const handle = await showSaveFilePicker({ suggestedName: file.name, types: [{ description: app === 'grid' ? 'Excel workbook' : 'Word document', accept: { 'application/octet-stream': ['.' + (extOf(file.name) || TYPES[app].save)] } }] });
    file = await putFile({ ...file, name: handle.name, bytes: bytes.slice(0), handle }); title(); await store(handle, bytes);
  } catch (err) { if (err.name === 'AbortError') toast('Not saved to your computer yet. A copy is in Recent files.', 'Choose a place', chooseplace); else throw err; }
}
$('save').onclick = () => engine.save().catch((err) => toast(err.message));
mountPanel({ engine, app, root: $('panel'), toggle: $('ask') });
let tools = null;
/** Keeps people out of the sheet while a tool is changing it. */
const cover = (text) => { $('cover').hidden = !text; $('cover').textContent = text ?? ''; $('frame').inert = !!text; $('save').disabled = !!text; };
if (app === 'grid') { $('tool').hidden = false; /** Reads or stores something that belongs with this file but isn't in it. */
  const keep = (what, value) => { if (value === undefined) return kept[what]; kept = { ...kept, [what]: value }; if (file?.id) noteFile(file.id, kept).catch((e) => console.warn(e)); return value; };
  const shared = { engine, file: () => file, save: () => $('save').click(), cover, keep }; tools = mountTools({ root: $('tools'), toggle: $('tool'), tools: [macrosPanel(shared), queriesPanel(shared), modelPanel(shared)] }); }
title();
window.deskwork = { engine }; // for the automated tests

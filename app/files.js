// Files this device has opened or saved. Everything stays in this browser's own storage.
// Named before the app was called Deskwork. Changing it would lose everyone's recent files.
const DB = 'mainstay-files', STORE = 'files', KEEP = 20, MAX_KEPT_BYTES = 60 << 20;
export const TYPES = {
  draft: { ext: ['docx', 'docm', 'dotx', 'doc', 'odt', 'rtf', 'md', 'txt', 'html'], save: 'docx' },
  grid: { ext: ['xlsx', 'xlsm', 'xltx', 'xls', 'xlsb', 'ods', 'csv', 'tsv'], save: 'xlsx' },
};
export const extOf = (name) => (/\.([a-z0-9]+)$/i.exec(name)?.[1] ?? '').toLowerCase();
export const appFor = (name) => Object.keys(TYPES).find((a) => TYPES[a].ext.includes(extOf(name))) ?? null;

const open = () => new Promise((ok, no) => {
  const r = indexedDB.open(DB, 1);
  r.onupgradeneeded = () => r.result.createObjectStore(STORE, { keyPath: 'id' });
  r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
});
async function tx(mode, work) {
  const db = await open();
  try {
    return await new Promise((ok, no) => {
      const t = db.transaction(STORE, mode), q = work(t.objectStore(STORE));
      t.oncomplete = () => ok(q?.result); t.onerror = t.onabort = () => no(t.error);
    });
  } finally { db.close(); }
}
export const getFile = (id) => tx('readonly', (s) => s.get(id));
export const removeFile = (id) => tx('readwrite', (s) => s.delete(id));
export async function listFiles() {
  const all = await tx('readonly', (s) => s.getAll());
  return all.sort((a, b) => b.at - a.at);
}
/** `kept` holds macros, queries and a data model that were changed here and aren't saved in the file yet. */
export async function putFile({ id = crypto.randomUUID(), name, app, bytes, handle = null, kept = {} }) {
  if (bytes.byteLength > MAX_KEPT_BYTES) bytes = null;
  const rec = { id, name, app, bytes, handle, kept, at: Date.now() };
  await tx('readwrite', (s) => s.put(rec));
  for (const old of (await listFiles()).slice(KEEP)) await removeFile(old.id);
  return rec;
}
/** In one step, so it can't put back an older copy of a file that is being saved at the same time. */
export const noteFile = (id, kept) => tx('readwrite', (s) => { const q = s.get(id); q.onsuccess = () => { if (q.result) s.put({ ...q.result, kept }); }; });

const ACCEPT = Object.values(TYPES).flatMap((t) => t.ext.map((e) => '.' + e));
/** Asks for a file. Returns { name, bytes, handle } or null when cancelled. */
export async function pickFile() {
  if (window.showOpenFilePicker) {
    try {
      const [handle] = await showOpenFilePicker({ types: [{ description: 'Documents and workbooks', accept: { 'application/octet-stream': ACCEPT } }] });
      const f = await handle.getFile();
      return { name: f.name, bytes: await f.arrayBuffer(), handle };
    } catch (e) { if (e.name === 'AbortError') return null; }
  }
  const input = Object.assign(document.createElement('input'), { type: 'file', accept: ACCEPT.join(',') });
  return new Promise((ok) => {
    input.onchange = async () => { const f = input.files[0]; ok(f ? { name: f.name, bytes: await f.arrayBuffer(), handle: null } : null); };
    input.oncancel = () => ok(null);
    input.click();
  });
}
export async function writeTo(handle, bytes) {
  const mode = { mode: 'readwrite' };
  if (await handle.queryPermission(mode) !== 'granted' && await handle.requestPermission(mode) !== 'granted') throw new DOMException('Not allowed', 'NotAllowedError');
  const w = await handle.createWritable();
  await w.write(bytes); await w.close();
}
export function download(name, bytes) {
  const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(new Blob([bytes])), download: name });
  a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

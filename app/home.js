import { paintFlags, flags } from './flags.js';
import { appFor, extOf, listFiles, pickFile, putFile, removeFile } from './files.js';
paintFlags();
const $ = (id) => document.getElementById(id);
const say = (text) => { $('note').textContent = text; $('note').hidden = !text; };
const go = (app, id) => { location.href = `editor.html?app=${app}${id ? `&id=${id}` : ''}`; };

async function openPicked(file) {
  if (!file) return;
  const app = appFor(file.name);
  if (!app) return say(`.${extOf(file.name) || 'This type of'} files can't be opened here. Choose a Word document or an Excel workbook.`);
  say('');
  const same = file.handle && (await Promise.all((await listFiles()).map(async (r) => (r.handle && await r.handle.isSameEntry(file.handle) ? r : null)))).find(Boolean);
  const rec = await putFile({ ...file, app, id: same?.id });
  if (!rec.bytes) return say(`${file.name} is over 60 MB, which is too large to open here.`);
  go(app, rec.id);
}
$('open').onclick = async () => openPicked(await pickFile());
addEventListener('dragover', (e) => { e.preventDefault(); document.body.classList.add('dropping'); });
addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('dropping'); });
addEventListener('drop', async (e) => {
  e.preventDefault(); document.body.classList.remove('dropping');
  const item = e.dataTransfer.items?.[0], f = e.dataTransfer.files[0];
  if (!f) return;
  const handle = await item?.getAsFileSystemHandle?.().catch(() => null) ?? null;
  openPicked({ name: f.name, bytes: await f.arrayBuffer(), handle: handle?.kind === 'file' ? handle : null });
});

const when = (t) => {
  const d = new Date(t), days = Math.round((new Date().setHours(0, 0, 0, 0) - new Date(t).setHours(0, 0, 0, 0)) / 864e5);
  const time = d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  return days === 0 ? `Today, ${time}` : days === 1 ? `Yesterday, ${time}` : d.toLocaleDateString([], { day: 'numeric', month: 'short', year: 'numeric' });
};
async function showRecent() {
  const files = await listFiles().catch(() => []);
  $('recent').replaceChildren(...files.map((f) => {
    const li = document.createElement('li'), a = document.createElement('a'), x = document.createElement('button');
    a.href = `editor.html?app=${f.app}&id=${f.id}`;
    a.innerHTML = `${flags[f.app]}<span class="name"></span><span class="when"></span>`;
    a.querySelector('.name').textContent = f.name; a.querySelector('.when').textContent = when(f.at);
    x.type = 'button'; x.className = 'quiet'; x.textContent = 'Remove'; x.setAttribute('aria-label', `Remove ${f.name} from this list`);
    x.onclick = async () => { if (confirm(`Remove ${f.name} from this list? The copy kept in this browser is deleted. A file saved elsewhere isn't touched.`)) { await removeFile(f.id); showRecent(); } };
    li.append(a, x); return li;
  }));
  $('none').hidden = files.length > 0;
}
addEventListener('pageshow', showRecent);
if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js');

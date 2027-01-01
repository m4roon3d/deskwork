// Talks to an editor running in a frame on this page: its file messages and its command interface.
const IDS = { draft: 'wordcraft', grid: 'gridcraft' };
export class Engine extends EventTarget {
  constructor(frame, app) {
    super();
    this.frame = frame; this.app = app; this.id = IDS[app];
    addEventListener('message', (e) => {
      if (e.source !== frame.contentWindow || e.origin !== location.origin) return;
      const type = typeof e.data?.type === 'string' && e.data.type.startsWith(this.id + ':') ? e.data.type.slice(this.id.length + 1) : null;
      if (type) this.dispatchEvent(new CustomEvent(type, { detail: e.data }));
    });
    frame.src = `engines/${app}/index.html?host=parent${app === 'grid' ? '&chrome=notitlebar' : ''}`;
  }
  get api() { const a = this.frame.contentWindow?.[this.id]; if (!a) throw new Error('The editor is still loading.'); return a; }
  open(name, bytes) { const copy = bytes.slice(0); this.frame.contentWindow.postMessage({ type: `${this.id}:open`, name, bytes: copy }, location.origin, [copy]); }
  /** Shows the file, or a blank one. WordCraft opens on its own start screen, which this skips. */
  async start(file) {
    if (file) this.open(file.name, file.bytes);
    if (this.app !== 'draft') return;
    if (!file) await this.execute('file.new', {});
    await this.execute('ui.backstage', { value: false }).catch((e) => console.warn(e));
  }
  execute(command, params = {}) { return this.api.execute(command, params); }
  request(method, params = {}) { return this.api.request(method, params); }
  inspect() { return this.request('document.inspect', {}); }
  /** The same as pressing Ctrl+S in the editor, so it goes through the editor's own save. */
  async save() {
    // An open box in the editor swallows the key, so nothing would be saved and nobody would know.
    const now = this.app === 'grid' ? await this.request('ui.inspect') : {};
    if (now.message || now.dialog) throw new Error('Not saved. Close the box that\'s open in the workbook, then save again.');
    let heard; const saved = new Promise((ok) => { heard = () => ok(true); this.addEventListener('save', heard, { once: true }); });
    this.frame.contentWindow.focus();
    await this.request('ui.key', this.app === 'draft' ? { key: 'S', command: true } : { key: 'S', cmd: true });
    const late = new Promise((ok) => { setTimeout(ok, 8000); });
    if (!await Promise.race([saved, late])) { this.removeEventListener('save', heard); throw new Error('Not saved yet. If a box is open in the editor, close it and save again.'); }
  }
}

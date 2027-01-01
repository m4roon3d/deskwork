import { GeminiError, MODELS, ask, checkKey } from './gemini.js';
import * as draft from './draft.js';
import * as grid from './grid.js';
// These keep their first names too, so a saved key carries over.
const KEY = 'mainstay.gemini.key', MODEL = 'mainstay.gemini.model';
const KEYS_PAGE = 'https://aistudio.google.com/apikey';
const store = {
  get: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { v === null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch { /* private window: lasts until the page closes */ } },
};
function el(tag, props = {}, ...kids) {
  const n = Object.assign(document.createElement(tag), props);
  n.append(...kids.filter((k) => k !== null)); return n;
}

export function mountPanel({ engine, app, root, toggle }) {
  const kit = app === 'grid' ? grid : draft;
  let key = store.get(KEY), model = MODELS.some((m) => m.id === store.get(MODEL)) ? store.get(MODEL) : MODELS[0].id;
  let useWhole = false, turns = [], busy = null, view = null;
  const show = (open) => { root.hidden = !open; toggle.setAttribute('aria-expanded', String(open)); document.body.classList.toggle('asking', open); if (open) { view ?? (key ? chat() : setup()); root.querySelector('input:not([type=checkbox]), textarea')?.focus(); refresh(); } };
  toggle.onclick = () => show(root.hidden);
  root.addEventListener('keydown', (e) => { if (e.key === 'Escape') { show(false); toggle.focus(); } });
  const head = (...extra) => el('div', { className: 'panel-head' }, el('h2', { textContent: 'Gemini' }), ...extra, el('button', { type: 'button', className: 'quiet', textContent: 'Close', onclick: () => show(false) }));

  function setup(problem) {
    view = 'setup';
    const input = el('input', { id: 'key', type: 'password', autocomplete: 'off', spellcheck: false, required: true });
    const agree = el('input', { id: 'agree', type: 'checkbox', required: true });
    const note = el('p', { className: 'problem', role: 'alert', hidden: !problem, textContent: problem ?? '' });
    const button = el('button', { className: 'primary', textContent: 'Save key' });
    const form = el('form', { onsubmit: async (e) => {
      e.preventDefault(); button.disabled = true; button.textContent = 'Checking the key'; note.hidden = true;
      try { const k = input.value.trim(); await checkKey(k); key = k; store.set(KEY, k); chat(); refresh(); }
      catch (err) { note.textContent = err.message; note.hidden = false; button.disabled = false; button.textContent = 'Save key'; }
    } },
      el('p', {}, 'Gemini can write, edit and explain here, using a free key of your own.'),
      el('ol', {}, el('li', {}, el('a', { href: KEYS_PAGE, target: '_blank', rel: 'noopener', textContent: 'Create a key in Google AI Studio' }), '. You don\'t need to add a payment card.'), el('li', { textContent: 'Copy it and paste it here.' })),
      el('label', { htmlFor: 'key', textContent: 'Gemini API key' }), input,
      el('div', { className: 'notice' }, el('p', {}, el('strong', { textContent: 'Don\'t use this with confidential files. ' }), 'On the free tier, Google can use what you send to improve its products, and people may read it.'),
        el('label', { className: 'check', htmlFor: 'agree' }, agree, 'I understand')),
      note, button, el('p', { className: 'soft', textContent: 'The key is kept in this browser and sent only to Google.' }));
    root.replaceChildren(head(), form);
  }

  function settings() {
    view = 'settings';
    const pick = el('div', { role: 'radiogroup', className: 'models' }, ...MODELS.map((m) => el('label', { className: 'check' }, el('input', { type: 'radio', name: 'model', value: m.id, checked: m.id === model, onchange: () => { model = m.id; store.set(MODEL, m.id); } }), el('span', {}, m.label, el('small', { textContent: m.note })))));
    root.replaceChildren(head(el('button', { type: 'button', className: 'quiet', textContent: 'Back', onclick: () => { chat(); refresh(); } })),
      el('div', { className: 'pad' }, el('h3', { textContent: 'Model' }), pick, el('h3', { textContent: 'Key' }), el('p', { className: 'soft', textContent: 'Removing the key deletes it from this browser. To stop it working everywhere, delete it in Google AI Studio.' }),
        el('button', { type: 'button', textContent: 'Remove key', onclick: () => { key = null; store.set(KEY, null); turns = []; log.replaceChildren(); setup(); } })));
  }

  const log = el('div', { className: 'log', role: 'log' });
  const scope = el('div', { className: 'scope' });
  const box = el('textarea', { rows: 2, placeholder: app === 'grid' ? 'Ask about the data, or say what to change' : 'Ask about the text, or say what to change', onkeydown: (e) => { if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); send(box.value); } }, onfocus: () => refresh() });
  box.setAttribute('aria-label', 'Message to Gemini');
  const go = el('button', { className: 'primary', textContent: 'Send' });
  const chips = el('div', { className: 'chips' }, ...kit.quick.map(([name, prompt]) => el('button', { type: 'button', textContent: name, onclick: () => { if (prompt.endsWith(': ')) { box.value = prompt; box.focus(); box.setSelectionRange(prompt.length, prompt.length); } else send(prompt, name); } })));
  function chat() {
    view = 'chat';
    root.replaceChildren(head(el('button', { type: 'button', className: 'quiet', textContent: 'Settings', onclick: settings })), log,
      el('form', { className: 'ask', onsubmit: (e) => { e.preventDefault(); busy ? busy.abort() : send(box.value); } }, chips, scope, el('div', { className: 'row' }, box, go)));
  }

  async function refresh() {
    if (view !== 'chat' || root.hidden) return null;
    let seen; try { seen = await kit.look(engine); } catch { return null; }
    const options = [[false, seen.selection], [true, seen.whole]].filter(([, s]) => s);
    if (!seen.selection && !useWhole) scope.replaceChildren(el('p', { textContent: 'Nothing is selected, so only your message is sent.' }), ...(seen.whole ? [swap('Use the whole document', true)] : []));
    else { const now = useWhole && seen.whole ? seen.whole : seen.selection ?? seen.whole; scope.replaceChildren(el('p', {}, 'Sends ', el('strong', { textContent: now.label[0].toLowerCase() + now.label.slice(1) })), ...(options.length > 1 ? [swap(useWhole ? 'Use only the selection' : app === 'grid' ? 'Use the whole sheet' : 'Use the whole document', !useWhole)] : useWhole ? [swap('Send nothing', false)] : [])); }
    return seen;
  }
  const swap = (label, to) => el('button', { type: 'button', className: 'quiet', textContent: label, onclick: () => { useWhole = to; refresh(); } });
  // The editor is in a frame, so a click in it shows here as this window losing focus.
  addEventListener('blur', () => setTimeout(refresh, 400)); root.addEventListener('pointerenter', () => refresh());

  const add = (who, ...kids) => { const n = el('div', { className: who }, ...kids); log.append(n); n.scrollIntoView({ block: 'nearest' }); return n; };
  async function send(text, name) {
    text = text.trim(); if (!text || busy) return;
    const seen = await refresh(); if (!seen) return add('problem', el('p', { textContent: 'The editor is still loading. Try again in a moment.' }));
    let part = useWhole ? seen.whole : seen.selection;
    if (name && !part) {
      if (!seen.whole?.text?.trim() && app === 'draft') return add('problem', el('p', { textContent: 'This document is empty. Write something first, or type what you want Gemini to draft.' }));
      return add('problem', el('p', { textContent: `Select some text first, or use the whole ${app === 'grid' ? 'sheet' : 'document'}.` }), el('button', { type: 'button', textContent: `Use the whole ${app === 'grid' ? 'sheet' : 'document'}`, onclick: () => { useWhole = true; send(text, name); } }));
    }
    if (part?.get) part = { ...part, ...(await part.get()) };
    if (part && seen.tooLong?.(part.text)) return add('problem', el('p', { textContent: 'That is too much text to send at once. Select a smaller part and try again.' }));
    seen.scope = part ?? { text: '' }; seen.usesSelection = part && !useWhole;
    box.value = '';
    add('you', el('p', { textContent: name ?? text }), el('small', { textContent: part ? `Sent with ${part.label[0].toLowerCase()}${part.label.slice(1)}` : 'Sent on its own' }));
    const wait = add('wait', el('p', { textContent: 'Gemini is working' }));
    busy = new AbortController(); go.textContent = 'Stop'; chips.inert = true;
    try {
      const mine = { role: 'user', text: `${text}${part ? `\n\n${kit.describe(part, seen.usesSelection)}` : ''}` };
      const out = await ask({ key, model, system: kit.system, schema: kit.schema, turns: [...turns, mine], signal: busy.signal });
      turns = [...turns, { role: 'user', text }, { role: 'model', text: out.reply || 'Done.' }].slice(-8);
      wait.remove(); answer(out, seen);
    } catch (err) {
      wait.remove();
      if (err.name === 'AbortError') add('problem', el('p', { textContent: 'Stopped.' }));
      else if (err instanceof GeminiError) { box.value ||= name ? '' : text; add('problem', el('p', { textContent: err.message }), err.kind === 'key' ? el('button', { type: 'button', textContent: 'Enter a key', onclick: () => setup() }) : ['limit', 'model'].includes(err.kind) ? el('button', { type: 'button', textContent: 'Choose a model', onclick: settings }) : null); }
      else { console.error(err); add('problem', el('p', { textContent: 'Something went wrong in this panel. Try again.' })); }
    } finally { busy = null; go.textContent = 'Send'; chips.inert = false; }
  }
  async function answer(out, seen) {
    const edits = kit.check(out.edits, seen), dropped = out.edits.length - edits.length;
    await kit.warn?.(engine, edits);
    const card = add('gemini', ...String(out.reply).split(/\n+/).filter(Boolean).map((t) => el('p', { textContent: t })));
    if (dropped && !edits.some((e) => e.kind === 'rewrite')) card.append(el('p', { className: 'soft', textContent: `${dropped} suggested ${dropped === 1 ? "change couldn't be matched to your file and was" : "changes couldn't be matched to your file and were"} left out.` }));
    if (!edits.length) return card.scrollIntoView({ block: 'nearest' });
    const list = el('ol', { className: 'edits' }, ...edits.map((e) => { const li = el('li'), on = el('input', { type: 'checkbox', checked: true }); on.setAttribute('aria-label', 'Include this change'); e.on = on; const body = el('div'); kit.preview(e, body, seen); li.append(on, body); return li; }));
    const make = el('button', { type: 'button', className: 'primary', textContent: edits.length === 1 ? 'Make this change' : 'Make these changes' }), no = el('button', { type: 'button', textContent: 'Discard' });
    const bar = el('div', { className: 'row' }, make, no);
    const finish = (t) => { bar.remove(); list.querySelectorAll('input').forEach((i) => { i.disabled = true; }); card.append(el('p', { className: 'result', role: 'status', textContent: t })); };
    no.onclick = () => finish('Discarded.');
    make.onclick = async () => {
      const chosen = edits.filter((e) => e.on.checked); if (!chosen.length) return finish('Discarded.');
      make.disabled = no.disabled = true;
      const r = await kit.apply(engine, chosen, seen);
      finish(`${r.done ? r.message : ''}${r.failed ? ` ${r.failed} couldn't be made, because that part of the file has changed.` : ''}`.trim());
    };
    card.append(list, bar); card.scrollIntoView({ block: 'nearest' });
  }
}

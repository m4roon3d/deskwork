// The Tools panel in Grid: a tab each for macros, queries and the data model.
import { el, side } from './side.js';
export function mountTools({ root, toggle, tools }) {
  let now = tools[0];
  const body = el('div', { className: 'body', id: 'tools-body', role: 'tabpanel' });
  const tabs = tools.map((t) => { const b = el('button', { type: 'button', role: 'tab', textContent: t.label, onclick: () => pick(t) }); b.setAttribute('aria-controls', 'tools-body'); return b; });
  const pick = (t) => { if (now.busy && t !== now) return; now = t; tabs.forEach((b, i) => { b.setAttribute('aria-selected', String(tools[i] === t)); b.tabIndex = tools[i] === t ? 0 : -1; }); body.replaceChildren(t.root); t.open(); };
  const me = side(root, toggle, () => pick(now));
  const bar = el('div', { role: 'tablist', className: 'tabs', onkeydown: (e) => { const d = { ArrowRight: 1, ArrowLeft: -1 }[e.key]; if (d) { const i = (tools.indexOf(now) + d + tools.length) % tools.length; pick(tools[i]); tabs[i].focus(); } } }, ...tabs); bar.setAttribute('aria-label', 'Tools');
  const show = (label) => { now = tools.find((t) => t.label === label) ?? now; me.show(true); };
  root.append(el('div', { className: 'panel-head' }, bar, el('button', { type: 'button', className: 'quiet', textContent: 'Close', onclick: () => me.show(false) })), body);
  return { show, saved() { for (const t of tools) t.saved?.(); } };
}

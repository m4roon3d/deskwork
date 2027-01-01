// The panels at the side of the editor. One is open at a time.
const all = [];
export function el(tag, props = {}, ...kids) {
  const n = Object.assign(document.createElement(tag), props);
  n.append(...kids.filter((k) => k !== null && k !== undefined)); return n;
}
/** replaceChildren that leaves out anything empty. */
export const fill = (root, ...kids) => root.replaceChildren(...kids.filter((k) => k !== null && k !== undefined && k !== false));
/** @param opened called each time the panel opens */
export function side(root, toggle, opened) {
  const me = { root, show(open) {
    for (const s of all) if (s !== me && open && !s.root.hidden) s.show(false);
    root.hidden = !open; toggle.setAttribute('aria-expanded', String(open)); document.body.classList.toggle('asking', all.some((s) => !s.root.hidden));
    if (open) opened();
  } };
  all.push(me); toggle.onclick = () => me.show(root.hidden);
  root.addEventListener('keydown', (e) => { if (e.key === 'Escape') { me.show(false); toggle.focus(); } });
  return me;
}

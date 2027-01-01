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

/** A message or question in a dialog over the page. Gives the button pressed, or the text when `field` is given (null for Cancel). */
export function ask(title, body, buttons, usual, field) {
  return new Promise((done) => {
    const d = el('dialog', { className: 'ask-box' }), close = (v) => { d.remove(); done(v); };
    const input = field === undefined ? null : el('input', { type: 'text', value: field }); input?.setAttribute('aria-label', body);
    d.append(el('form', { method: 'dialog', onsubmit: (e) => { e.preventDefault(); close(input ? input.value : e.submitter?.value ?? buttons[usual]); } },
      el('h2', { textContent: title }), el('p', { textContent: body }), input, el('div', { className: 'row' }, ...buttons.map((b, i) => el('button', { value: b, textContent: b, type: input && b === 'Cancel' ? 'button' : 'submit', className: i === usual ? 'primary' : '', autofocus: !input && i === usual, onclick: input && b === 'Cancel' ? () => close(null) : null })))));
    d.oncancel = (e) => { e.preventDefault(); if (input) close(null); else if (buttons.length === 1) close(buttons[0]); else if (buttons.includes('Cancel')) close('Cancel'); };
    document.body.append(d); d.showModal(); (input ?? d.querySelector('[autofocus]'))?.focus(); input?.select();
  });
}

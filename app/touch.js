// A toolbar for fingers, shown on phones and tablets under the editor. It runs the same commands as the editor's own small buttons.
import { ask, el } from './side.js';
import { colName, parseArea } from './macros/refs.js';

const GRID = [
  ['Undo', 'edit.undo'], ['Redo', 'edit.redo'], ['B', 'home.bold', {}, 'Bold'], ['I', 'home.italic', {}, 'Italic'], ['U', 'home.underline', {}, 'Underline'], ['Total', 'formulas.autoSum'],
  ['Number', [['General', 'home.numberFormat', { format: 'General' }], ['1,234.50', 'home.numberFormat', { code: '#,##0.00' }], ['1,235', 'home.numberFormat', { code: '#,##0' }], ['Currency', 'home.numberFormat', { format: 'Currency' }], ['Percent', 'home.percent'], ['Date', 'home.numberFormat', { format: 'Short Date' }], ['Text', 'home.numberFormat', { format: 'Text' }], ['More decimals', 'home.increaseDecimal'], ['Fewer decimals', 'home.decreaseDecimal']]],
  ['Align', [['Left', 'home.alignLeft'], ['Centre', 'home.alignCenter'], ['Right', 'home.alignRight'], ['Wrap text', 'home.wrapText'], ['Merge and centre', 'home.mergeCenter'], ['Unmerge', 'home.unmergeCells']]],
  ['Colour', [['No fill', 'home.fillColor', { color: 'none' }], ['Yellow fill', 'home.fillColor', { color: '#FFF2A8' }], ['Green fill', 'home.fillColor', { color: '#CDEBCB' }], ['Blue fill', 'home.fillColor', { color: '#CFE0F7' }], ['Red fill', 'home.fillColor', { color: '#F8CFCB' }], ['Black text', 'home.fontColor', { color: 'auto' }], ['Red text', 'home.fontColor', { color: '#B3161D' }], ['Blue text', 'home.fontColor', { color: '#15479E' }], ['All borders', 'home.borders', { preset: 'all' }], ['No borders', 'home.borders', { preset: 'none' }]]],
  ['Insert', [['Rows above', 'home.insertRows'], ['Columns left', 'home.insertColumns'], ['Sheet', 'home.insertSheet'], ['Table', 'insert.table'], ['Column chart', 'insert.chart', { type: 'column' }], ['Line chart', 'insert.chart', { type: 'line' }], ['Pie chart', 'insert.chart', { type: 'pie' }]]],
  ['Delete', [['What the cells hold', 'edit.clearContents'], ['Formatting', 'edit.clearFormats'], ['Rows', 'home.deleteRows'], ['Columns', 'home.deleteColumns']]],
  ['Data', [['Sort A to Z', 'data.sortAscending'], ['Sort Z to A', 'data.sortDescending'], ['Filter on or off', 'data.filter'], ['Clear filters', 'data.clearFilter'], ['Freeze the top row', 'view.freezeTopRow'], ['Unfreeze', 'view.unfreezePanes']]],
];
const DRAFT = [
  ['Undo', 'edit.undo'], ['Redo', 'edit.redo'], ['B', 'format.bold', {}, 'Bold'], ['I', 'format.italic', {}, 'Italic'], ['U', 'format.underline', {}, 'Underline'],
  ['Style', [['Normal', 'para.style', { style: 'Normal' }], ['Title', 'para.style', { style: 'Title' }], ['Heading 1', 'para.style', { style: 'Heading1' }], ['Heading 2', 'para.style', { style: 'Heading2' }], ['Heading 3', 'para.style', { style: 'Heading3' }], ['Quote', 'para.style', { style: 'Quote' }]]],
  ['Paragraph', [['Bullets', 'para.bullets'], ['Numbers', 'para.numbering'], ['Left', 'para.alignLeft'], ['Centre', 'para.alignCenter'], ['Right', 'para.alignRight'], ['Justify', 'para.justify'], ['Indent', 'para.indent'], ['Outdent', 'para.outdent']]],
  ['Select', [['Word', 'select.word'], ['Paragraph', 'select.paragraph'], ['Everything', 'select.all']]],
  ['Insert', [['Table, 3 by 3', 'insert.table', { rows: 3, cols: 3 }], ['Page break', 'insert.pageBreak'], ['Today\'s date', 'insert.dateTime', {}], ['Line', 'insert.horizontalLine']]],
  ['Review', [['Track changes on or off', 'review.trackChanges'], ['Next change', 'review.nextChange'], ['Accept this change', 'review.accept'], ['Reject this change', 'review.reject'], ['Accept every change', 'review.acceptAll'], ['Word count', 'review.wordCount']]],
];
export const wanted = () => matchMedia('(pointer: coarse)').matches || matchMedia('(max-width: 52rem)').matches;

/** @param say shows a message to the person */
export function mountTouch({ engine, app, frame, root, say }) {
  const narrow = matchMedia('(max-width: 52rem)').matches, run = async (command, params = {}) => { try { const r = await engine.execute(command, params); await look(); return r; } catch (e) { say(String(e.message ?? e).replace(/^.*?: (?=[A-Z])/, '')); return null; } };
  let ribbon = false, here = null;
  // Keeps the editor focused when a button is pressed, so the phone's keyboard stays where it was.
  const button = ([label, command, params = {}, title]) => { const b = el('button', { type: 'button', textContent: label, onmousedown: (e) => e.preventDefault(), onclick: () => run(command, params) }); if (title) { b.setAttribute('aria-label', title); b.className = `letter ${title.toLowerCase()}`; } return b; };
  const menu = ([label, items]) => { const s = el('select', { onchange: async () => { const [, command, params] = items[+s.value]; s.value = ''; await run(command, params ?? {}); frame.contentWindow.focus(); } }, el('option', { value: '', textContent: label, disabled: true, hidden: true, selected: true }), ...items.map(([t], i) => el('option', { value: i, textContent: t }))); s.setAttribute('aria-label', label); return s; };
  const all = el('button', { type: 'button', textContent: 'All tools', onmousedown: (e) => e.preventDefault(), onclick: async () => { ribbon = !ribbon; await showRibbon(ribbon); all.setAttribute('aria-pressed', String(ribbon)); } }); all.setAttribute('aria-pressed', 'false');
  async function showRibbon(on) { if (app === 'grid') return engine.request('ui.set', { ribbonCollapsed: !on }); const r = await engine.execute('ui.collapseRibbon', {}); if (r?.collapsed === on) await engine.execute('ui.collapseRibbon', {}); }
  const strip = el('div', { className: 'strip', role: 'toolbar' }, ...(app === 'grid' ? GRID : DRAFT).map((x) => (Array.isArray(x[1]) ? menu(x) : button(x))), all); strip.setAttribute('aria-label', 'Editing');

  // Grid: a box to type in, because a phone only shows its keyboard for a real text box.
  const cell = el('button', { type: 'button', className: 'cell', textContent: 'A1' }), box = el('input', { type: 'text', autocomplete: 'off', spellcheck: false, enterKeyHint: 'next' }), ok = el('button', { type: 'button', className: 'primary', textContent: 'Enter' }); box.setAttribute('aria-label', 'What the cell holds'); cell.setAttribute('aria-label', 'Go to a cell'); box.autocapitalize = 'off';
  async function look() { if (app !== 'grid' || document.activeElement === box) return; const c = await engine.request('cell.get', {}).catch(() => null); if (!c) return; here = c.cell; cell.textContent = c.cell; box.value = c.input ?? ''; }
  let typing = Promise.resolve();
  /** Puts the text in the cell and moves down. The next cell is ready at once, so fast typing never lands in the wrong one. */
  function enter() {
    const at = here, text = box.value, a = parseArea(at), next = here = `${colName(a.c1)}${a.r1 + 1}`; cell.textContent = next; box.value = '';
    typing = typing.then(async () => {
      await engine.execute('cell.set', { cell: at, input: text }).catch((e) => say(`${at}: ${e.message}`)); await engine.execute('selection.set', { range: next });
      const c = await engine.request('cell.get', {}); if (here === next && box.value === '') { box.value = c.input ?? ''; box.select(); }
    }).catch((e) => console.warn(e));
  }
  if (app === 'grid') {
    ok.onmousedown = (e) => e.preventDefault(); ok.onclick = enter; box.onkeydown = (e) => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); enter(); } else if (e.key === 'Escape') { box.blur(); look(); } };
    cell.onclick = async () => { const to = await ask('Go to', 'Cell or range', ['OK', 'Cancel'], 0, here ?? 'A1'); if (to && parseArea(to)) await run('selection.set', { range: to.toUpperCase() }); };
    root.append(el('div', { className: 'entry' }, cell, box, ok));
    const w = frame.contentWindow; for (const e of ['pointerup', 'keyup']) w.addEventListener(e, () => { if (document.activeElement === box) box.blur(); setTimeout(look, 150); }, true);
  }
  root.append(strip); root.hidden = false; document.body.classList.add('touch');
  (async () => {
    await showRibbon(false);
    // On a phone, text fits the screen instead of a page wider than it, and cells are large enough to tap.
    if (app === 'draft') { if (narrow) { await engine.execute('view.webLayout', {}); await engine.execute('view.ruler', { value: false }); } else await engine.execute('view.pageWidth', {}); }
    else { await engine.request('ui.set', { formulaBar: false }); if (narrow) await engine.execute('view.zoom', { percent: 125 }); }
    await look();
  })().catch((e) => console.warn(e));
}

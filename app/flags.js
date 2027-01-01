// The suite's mark is the Draft flag and the Grid flag on one mast. They are International Code of Signals
// flags, as is the one for Open: D, G and O.
const Y = '#f7c600', B = '#15479e', R = '#d2232a', W = '#fff';
const wrap = (inner, cls = '') => `<svg class="flag ${cls}" viewBox="0 0 90 60" aria-hidden="true" focusable="false">${inner}<rect x=".5" y=".5" width="89" height="59" fill="none" stroke="#0e2240" stroke-opacity=".22"/></svg>`;
const rect = (x, y, w, h, f) => `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}"/>`;
export const flags = {
  suite: `<svg viewBox="0 0 64 64" aria-hidden="true" focusable="false"><rect width="64" height="64" fill="#0e2240"/><path d="M12 6h4v52h-4z" fill="#ffffff"/><path d="M16 9h36v20H16z" fill="#f7c600"/><path d="M16 14h36v10H16z" fill="#15479e"/><path d="M16 33h36v20H16z" fill="#f7c600"/><path d="M22 33h6v20h-6zM34 33h6v20h-6zM46 33h6v20h-6z" fill="#15479e"/></svg>`,
  draft: wrap(rect(0, 0, 90, 60, Y) + rect(0, 15, 90, 30, B)),
  grid: wrap([0, 1, 2, 3, 4, 5].map((i) => rect(i * 15, 0, 15, 60, i % 2 ? B : Y)).join('')),
  open: wrap(rect(0, 0, 90, 60, R) + `<path d="M0 0v60h90z" fill="${Y}"/>`),
};
export function paintFlags(root = document) {
  for (const el of root.querySelectorAll('[data-flag]')) el.innerHTML = flags[el.dataset.flag];
}

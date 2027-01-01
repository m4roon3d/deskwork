// The suite's own mark is a mast held by its stays. The others are International Code of Signals flags: D, G and O, for the two editors and Open.
const Y = '#f7c600', B = '#15479e', R = '#d2232a', W = '#fff';
const wrap = (inner, cls = '') => `<svg class="flag ${cls}" viewBox="0 0 90 60" aria-hidden="true" focusable="false">${inner}<rect x=".5" y=".5" width="89" height="59" fill="none" stroke="#0e2240" stroke-opacity=".22"/></svg>`;
const rect = (x, y, w, h, f) => `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}"/>`;
export const flags = {
  suite: `<svg viewBox="0 0 64 64" aria-hidden="true" focusable="false"><rect width="64" height="64" fill="${B}"/><path d="M29.500 8h5v48h-5z" fill="${W}"/><path d="M32 12 8 56M32 12l24 44" stroke="${W}" stroke-width="3.500" fill="none"/><path d="M34.500 8H54v12H34.500z" fill="${Y}"/></svg>`,
  draft: wrap(rect(0, 0, 90, 60, Y) + rect(0, 15, 90, 30, B)),
  grid: wrap([0, 1, 2, 3, 4, 5].map((i) => rect(i * 15, 0, 15, 60, i % 2 ? B : Y)).join('')),
  open: wrap(rect(0, 0, 90, 60, R) + `<path d="M0 0v60h90z" fill="${Y}"/>`),
};
export function paintFlags(root = document) {
  for (const el of root.querySelectorAll('[data-flag]')) el.innerHTML = flags[el.dataset.flag];
}

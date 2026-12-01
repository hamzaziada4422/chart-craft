// Context menu.
import { $, h } from './dom.js';

export function closeMenu() {
  $('#menu').hidden = true;
}

/** entries: '-' | {label, run} | {swatches, pick} */
export function openMenu(x, y, entries) {
  const menu = $('#menu');
  const clean = entries.filter((e, i) => e !== '-' || (i > 0 && i < entries.length - 1 && entries[i - 1] !== '-'));
  menu.replaceChildren(...clean.map((entry) => {
    if (entry === '-') return h('hr');
    if (entry.swatches) {
      return h('div', { class: 'swatches' },
        entry.swatches.map((color) => h('button', { style: `background:${color}`, title: color, 'aria-label': `Colour ${color}`, onclick: () => { closeMenu(); entry.pick(color); } })),
        h('button', { title: 'Default colour', onclick: () => { closeMenu(); entry.pick(undefined); } }, '×'));
    }
    return h('button', { role: 'menuitem', onclick: () => { closeMenu(); entry.run(); } }, entry.label);
  }));
  menu.hidden = false;
  menu.style.left = `${Math.min(x, window.innerWidth - menu.offsetWidth - 8)}px`;
  menu.style.top = `${Math.max(8, Math.min(y, window.innerHeight - menu.offsetHeight - 8))}px`;
}

document.addEventListener('pointerdown', (e) => { if (!e.target.closest('#menu')) closeMenu(); }, true);
document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeMenu(); });

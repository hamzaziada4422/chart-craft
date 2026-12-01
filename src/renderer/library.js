// Import charts from PowerPoint files and browse a local library folder.
// Nothing is bundled with the app: files are read from where the user keeps them.

import { loadProject, renderSlide } from '../core/project.js';
import { importLibrary, libraryToSlides } from '../core/import/pptx-charts.js';
import { sceneToSvg } from '../core/export/svg.js';
import { typeInfo } from '../core/charts/registry.js';
import { state, mutate, emit, currentChart } from './state.js';
import { addAnnotation } from './actions.js';
import { $, h, status, svgElement } from './dom.js';

const native = window.native;
const PAGE = 60;

const toBytes = (value) => (value instanceof Uint8Array ? value : new Uint8Array(value));
const stem = (name) => name.split(/[\\/]/).pop().replace(/\.[^.]+$/, '');

let dropHandler = null;
/** The PowerPoint pane replaces "add to deck" with "draw on the slide". */
export const setDropHandler = (handler) => { dropHandler = handler; };

/** Insert imported charts as new slides after the current one. */
function addSlides(items) {
  if (dropHandler) {
    dropHandler(items);
    return items.length;
  }
  const { slides } = loadProject({ slides: libraryToSlides(items) });
  const at = state.slide + 1;
  mutate((project) => { project.slides.splice(at, 0, ...slides); });
  state.slide = at;
  state.chartId = slides[0].charts[0].id;
  state.selection = [];
  emit({});
  status(`Added ${slides.length} chart slide(s)`);
  return slides.length;
}

/** Append the charts of one presentation to the deck. */
export async function addChartsFrom(file) {
  const { charts, report } = await importLibrary([{ name: file.name, bytes: toBytes(file.bytes) }]);
  if (report.unreadable.length) throw new Error(report.unreadable[0]);
  if (!charts.length) throw new Error(`${file.name} has no native PowerPoint charts to import.`);
  return addSlides(charts);
}

export async function importPresentation() {
  let file;
  if (native) file = await native.openDialog('presentation');
  else {
    file = await new Promise((resolve) => {
      const input = h('input', { type: 'file', accept: '.pptx,.potx' });
      input.addEventListener('change', async () => resolve(input.files[0] ? { name: input.files[0].name, bytes: new Uint8Array(await input.files[0].arrayBuffer()) } : null));
      input.addEventListener('cancel', () => resolve(null));
      input.click();
    });
  }
  if (file) await addChartsFrom(file);
}

const MIME = { svg: 'image/svg+xml', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg' };

/** Any picture becomes a PNG data URL, so it exports everywhere. */
export async function rasterize(bytes, name) {
  const type = MIME[name.split('.').pop().toLowerCase()];
  const url = URL.createObjectURL(new Blob([toBytes(bytes)], { type }));
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const w = image.naturalWidth || 256;
    const height = image.naturalHeight || 256;
    // vector art is drawn large for sharpness, photos are capped
    const scale = type === 'image/svg+xml' ? 800 / Math.max(w, height) : Math.min(1, 1600 / Math.max(w, height));
    const canvas = h('canvas', { width: Math.max(1, Math.round(w * scale)), height: Math.max(1, Math.round(height * scale)) });
    canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height);
    return { href: canvas.toDataURL('image/png'), ratio: canvas.height / canvas.width };
  } finally {
    URL.revokeObjectURL(url);
  }
}

export async function insertImage(file) {
  if (!currentChart()) throw new Error('Add a chart to this slide first.');
  const { href, ratio } = await rasterize(file.bytes, file.name);
  const w = ratio > 1 ? 80 / ratio : 80;
  addAnnotation({ type: 'image', x: 0.02, y: 0.02, w, h: w * ratio, href, name: stem(file.name) });
  status(`Inserted ${file.name} — drag it into place`);
}

// ---- the library dialog --------------------------------------------------

let scanned = null; // {key, charts, report} kept while the app runs
const chosen = new Set();
let typeFilter = 'all';

/** Files come from the remembered folder on the desktop, or a file picker elsewhere. */
async function openSource(choose) {
  if (native) {
    let library = await native.libraryOpen(choose);
    if (!library && !choose) library = await native.libraryOpen(true);
    return library && { ...library, read: (file) => native.libraryRead(file) };
  }
  if (!choose && scanned?.source) return scanned.source;
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept: '.pptx,.potx,.svg,.png,.jpg,.jpeg', multiple: true });
    input.addEventListener('change', () => {
      const picked = new Map([...input.files].map((f) => [f.name, f]));
      resolve({
        root: `${picked.size} chosen file(s)`,
        files: [...picked.keys()].sort(),
        read: async (name) => ({ name, bytes: new Uint8Array(await picked.get(name).arrayBuffer()) }),
      });
    });
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

export async function scanCharts(source, onProgress) {
  const files = source.files.filter((f) => /\.(pptx|potx)$/i.test(f));
  const key = `${source.root}:${files.length}`;
  if (scanned?.key === key) return scanned;
  async function* read() {
    for (const f of files) {
      const data = await source.read(f);
      yield { name: stem(f), bytes: toBytes(data.bytes) };
    }
  }
  const result = await importLibrary(read(), { onProgress: (n) => onProgress?.(n, files.length) });
  scanned = { key, source, ...result };
  chosen.clear();
  return scanned;
}

function thumbnail(item) {
  const project = loadProject({ slides: [{ charts: [{ ...item.chart, frame: { x: 30, y: 30, w: 900, h: 480 } }] }], style: state.project.style });
  return svgElement(sceneToSvg(renderSlide(project, 0).scene, { width: 192, height: 108 }));
}

export async function showLibrary(choose = false) {
  const source = await openSource(choose);
  if (!source) return;
  const dialog = $('#dialog');
  dialog.oncancel = null;
  let kind = 'charts';
  let shown = PAGE;
  const results = h('div', { class: 'results' });
  const search = h('input', { type: 'search', placeholder: 'Search names…', 'aria-label': 'Search library' });
  const tabs = h('div', { class: 'bar' });
  const footer = h('div', { class: 'bar' });
  let observer = null;

  const guard = (fn) => async () => {
    try { await fn(); } catch (error) { status(error.message, true); dialog.close(); }
  };
  const words = () => search.value.toLowerCase().split(/\s+/).filter(Boolean);
  const matching = (name) => words().every((w) => name.toLowerCase().includes(w));
  const matches = () => {
    const pattern = kind === 'slides' ? /\.(pptx|potx)$/i : /\.(svg|png|jpe?g)$/i;
    return source.files.filter((f) => pattern.test(f) && matching(f));
  };
  const chartMatches = () => (scanned?.charts || []).map((item, i) => ({ item, i }))
    .filter(({ item }) => (typeFilter === 'all' || item.chart.type === typeFilter) && matching(item.name));

  const add = (indices) => {
    if (!indices.length) return;
    addSlides(indices.map((i) => scanned.charts[i]));
    dialog.close();
  };

  const drawFooter = () => {
    if (kind !== 'charts') { footer.replaceChildren(); return; }
    footer.replaceChildren(
      h('button', { class: 'primary', id: 'library-add', disabled: !chosen.size, onclick: () => add([...chosen].sort((a, b) => a - b)) }, `Add selected (${chosen.size})`),
      h('button', { id: 'library-add-all', disabled: !chartMatches().length, onclick: () => add(chartMatches().map((m) => m.i)) }, `Add all shown (${chartMatches().length})`),
      h('span', { class: 'hint' }, 'Double-click a chart to add it.'));
  };

  const drawTabs = (note) => {
    const types = [...new Set((scanned?.charts || []).map((c) => c.chart.type))];
    tabs.replaceChildren(
      ...[['charts', 'Charts'], ['slides', 'Presentations'], ['images', 'Pictures and icons']].map(([id, label]) => h('button', { class: kind === id ? 'active' : '', 'data-kind': id, onclick: () => { kind = id; shown = PAGE; draw(); } }, label)),
      ...(kind === 'charts' && types.length ? [h('select', { 'aria-label': 'Chart type', onchange: (e) => { typeFilter = e.target.value; draw(); } },
        h('option', { value: 'all' }, 'All types'),
        types.map((t) => h('option', { value: t, selected: typeFilter === t }, `${typeInfo(t)?.label || t} (${scanned.charts.filter((c) => c.chart.type === t).length})`)))] : []),
      h('span', { class: 'hint' }, note));
  };

  const draw = () => {
    observer?.disconnect();
    let body;
    if (kind === 'charts') {
      const list = chartMatches();
      observer = new IntersectionObserver((entries) => {
        for (const e of entries) {
          if (!e.isIntersecting) continue;
          observer.unobserve(e.target);
          e.target.prepend(thumbnail(scanned.charts[Number(e.target.dataset.index)]));
        }
      }, { root: results, rootMargin: '300px' });
      body = [h('div', { class: 'charts' }, list.map(({ item, i }) => {
        const card = h('button', {
          class: chosen.has(i) ? 'item active' : 'item', 'data-index': i, title: item.name, 'aria-pressed': String(chosen.has(i)),
          onclick: () => {
            if (chosen.has(i)) chosen.delete(i); else chosen.add(i);
            card.classList.toggle('active', chosen.has(i));
            card.setAttribute('aria-pressed', String(chosen.has(i)));
            drawFooter();
          },
          ondblclick: () => add([i]),
        }, h('span', {}, item.name));
        observer.observe(card);
        return card;
      }))];
      if (!list.length) body = [h('p', { class: 'hint' }, scanned ? 'No charts match.' : 'Reading charts…')];
      const r = scanned?.report;
      drawTabs(r ? `${list.length} of ${scanned.charts.length} charts · ${r.found} found, ${r.duplicates} duplicates${r.skipped ? `, ${r.skipped} unsupported` : ''}${r.unreadable.length ? `, ${r.unreadable.length} unreadable files` : ''}` : '');
    } else {
      const list = matches();
      const page = list.slice(0, shown);
      if (kind === 'slides') {
        body = page.map((file) => h('div', { class: 'file' }, h('span', { title: file }, stem(file)),
          h('button', { onclick: guard(async () => { await addChartsFrom(await source.read(file)); dialog.close(); }) }, 'Import charts'),
          native ? h('button', { onclick: guard(() => native.libraryLaunch(file)) }, 'Open') : null));
      } else {
        body = [h('div', { class: 'tiles' }, page.map((file) => {
          const img = h('img', { alt: '' });
          source.read(file).then((data) => {
            const url = URL.createObjectURL(new Blob([data.bytes], { type: MIME[file.split('.').pop().toLowerCase()] }));
            img.onload = () => URL.revokeObjectURL(url);
            img.src = url;
          }).catch(() => {});
          return h('button', { title: file, onclick: guard(async () => { await insertImage(await source.read(file)); dialog.close(); }) }, img, h('span', {}, stem(file)));
        }))];
      }
      if (list.length > shown) body.push(h('button', { class: 'wide', onclick: () => { shown += PAGE; draw(); } }, `Show more (${list.length - shown} left)`));
      if (!list.length) body = [h('p', { class: 'hint' }, 'Nothing matches.')];
      drawTabs(`${list.length} file(s)`);
    }
    results.replaceChildren(...body);
    drawFooter();
  };
  search.addEventListener('input', () => { shown = PAGE; draw(); });

  dialog.replaceChildren(h('div', { class: 'library' },
    h('h2', {}, 'Library'),
    h('div', { class: 'bar' }, search, h('button', { onclick: () => { dialog.close(); showLibrary(true).catch((e) => status(e.message, true)); } }, native ? 'Change folder…' : 'Choose files…'), h('button', { onclick: () => dialog.close() }, 'Close')),
    tabs, results, footer,
    h('p', { class: 'hint', title: source.root }, `Reading from ${source.root}. Files stay on this computer; their licence applies to what you reuse.`)));
  dialog.classList.add('wide');
  dialog.addEventListener('close', () => dialog.classList.remove('wide'), { once: true });
  draw();
  if (!dialog.open) dialog.showModal();
  await scanCharts(source, (n, total) => { if (kind === 'charts') drawTabs(`Reading presentation ${n} of ${total}…`); });
  draw();
}

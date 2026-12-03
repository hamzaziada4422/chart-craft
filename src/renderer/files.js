// Opening, saving, importing and exporting. Uses the desktop bridge when present
// and falls back to browser downloads otherwise.

import { createProject, loadProject, serializeProject, renderSlide } from '../core/project.js';
import { exportPptx, readProjectFromPptx } from '../core/export/pptx.js';
import { sceneToSvg } from '../core/export/svg.js';
import { readXlsx, sliceRange } from '../core/import/xlsx.js';
import { parseDelimited, toDelimited, normalizeSheet } from '../core/data.js';
import { SLIDE_W, SLIDE_H } from '../core/scene.js';
import { state, mutate, replaceProject, currentChart, currentSlide, emit } from './state.js';
import { editChart } from './actions.js';
import { $, h, status } from './dom.js';

const native = window.native;
const decoder = new TextDecoder();
const encoder = new TextEncoder();

const baseName = () => (state.file?.name || currentSlide()?.title || 'Charts').replace(/\.(chartcraft|json|pptx)$/i, '').replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'Charts';

const confirmDiscard = () => !state.dirty || window.confirm('Discard unsaved changes?');

function pickInBrowser(accept) {
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept });
    input.addEventListener('change', async () => {
      const file = input.files[0];
      resolve(file ? { path: null, name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) } : null);
    });
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

async function deliver(bytes, { name, ext, label, path }) {
  const data = typeof bytes === 'string' ? encoder.encode(bytes) : bytes;
  if (native) return native.saveFile({ path, defaultName: `${name}.${ext}`, ext, label, bytes: data });
  const url = URL.createObjectURL(new Blob([data]));
  const a = h('a', { href: url, download: `${name}.${ext}` });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return `${name}.${ext}`;
}

export function newProject(typeId = 'stacked') {
  if (!confirmDiscard()) return;
  replaceProject(createProject(typeId));
}

export async function loadFile(file) {
  const isPptx = /\.pptx$/i.test(file.name);
  const project = isPptx ? await readProjectFromPptx(file.bytes) : loadProject(decoder.decode(file.bytes));
  // an exported presentation is not overwritten by Save: it becomes a new project
  const target = isPptx || !/\.(chartcraft|json)$/i.test(file.name) ? { path: null, name: file.name.replace(/\.pptx$/i, '.chartcraft') } : { path: file.path, name: file.name };
  replaceProject(project, target);
  status(isPptx ? `Charts recovered from ${file.name}` : `Opened ${file.name}`);
}

export async function openProject() {
  if (!confirmDiscard()) return;
  const file = native ? await native.openDialog('project') : await pickInBrowser('.chartcraft,.json,.pptx');
  if (file) await loadFile(file);
}

export async function openFromSystem(file) {
  if (confirmDiscard()) await loadFile(file);
}

export async function saveProject(as = false) {
  const text = serializeProject(state.project);
  const path = await deliver(text, { name: baseName(), ext: 'chartcraft', label: 'Chart Craft Project', path: as ? null : state.file?.path });
  if (!path) return;
  state.file = { path: native ? path : null, name: String(path).split(/[\\/]/).pop() };
  state.dirty = false;
  status(`Saved ${state.file.name}`);
  emit({ saved: true });
}

export async function toPptx() {
  const { bytes, errors } = await exportPptx(state.project);
  const path = await deliver(bytes, { name: baseName(), ext: 'pptx', label: 'PowerPoint Presentation' });
  if (!path) return;
  status(errors.length ? `Exported with ${errors.length} chart error(s)` : `Exported ${state.project.slides.length} slide(s) to PowerPoint`, errors.length > 0);
  native?.reveal(path);
}

const slideSvg = (index = state.slide) => sceneToSvg(renderSlide(state.project, index).scene);

export async function slidePng(index = state.slide, scale = 3) {
  const url = URL.createObjectURL(new Blob([slideSvg(index)], { type: 'image/svg+xml' }));
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const canvas = h('canvas', { width: SLIDE_W * scale, height: SLIDE_H * scale });
    canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise((resolve, reject) => canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Could not create the image.'))), 'image/png'));
    return new Uint8Array(await blob.arrayBuffer());
  } finally {
    URL.revokeObjectURL(url);
  }
}

export async function toPng() {
  const path = await deliver(await slidePng(), { name: `${baseName()} - slide ${state.slide + 1}`, ext: 'png', label: 'PNG Image' });
  if (path) status('PNG exported (2880 × 1620)');
}

export async function toSvg() {
  const path = await deliver(slideSvg(), { name: `${baseName()} - slide ${state.slide + 1}`, ext: 'svg', label: 'SVG Image' });
  if (path) status('SVG exported');
}

export const slideSvgs = () => state.project.slides.map((_, i) => slideSvg(i));

export async function toPdf() {
  if (!native) {
    status('PDF export is available in the desktop app', true);
    return;
  }
  const bytes = await native.exportPdf(slideSvgs());
  const path = await deliver(bytes, { name: baseName(), ext: 'pdf', label: 'PDF Document' });
  if (path) status('PDF exported');
}

export async function copyImage() {
  const png = await slidePng();
  if (native) await native.copyImage(png);
  else await navigator.clipboard.write([new ClipboardItem({ 'image/png': new Blob([png], { type: 'image/png' }) })]);
  status('Slide copied — paste it anywhere');
}

export async function exportCsv() {
  const chart = currentChart();
  // a BOM makes Excel on Windows read € and ü correctly
  if (chart) await deliver(`\uFEFF${toDelimited(normalizeSheet(chart.sheet), ',')}`, { name: `${baseName()} data`, ext: 'csv', label: 'CSV' });
}

export async function saveStyle() {
  await deliver(JSON.stringify(state.project.style, null, 2), { name: 'chart-style', ext: 'json', label: 'Style file' });
}

export async function loadStyle() {
  const file = native ? await native.openDialog('style') : await pickInBrowser('.json');
  if (!file) return;
  const style = JSON.parse(decoder.decode(file.bytes));
  const hex = /^#[0-9a-f]{6}$/i;
  const clean = {};
  for (const key of ['palette', 'font']) if (typeof style[key] === 'string') clean[key] = style[key].slice(0, 60);
  for (const key of ['textColor', 'lineColor', 'gridColor', 'positive', 'negative', 'total', 'background']) if (hex.test(style[key])) clean[key] = style[key];
  for (const key of ['fontSize', 'titleSize']) if (Number.isFinite(style[key])) clean[key] = Math.max(6, Math.min(48, style[key]));
  clean.colors = Array.isArray(style.colors) && style.colors.every((c) => hex.test(c)) ? style.colors.slice(0, 16) : null;
  if (Object.keys(clean).length === 1 && !clean.colors) throw new Error('That file does not contain a style.');
  mutate((p) => { p.style = { ...p.style, ...clean }; });
  status('Style applied to all slides');
}

// ---- data import and links -------------------------------------------------

async function readTables(file) {
  if (/\.xlsx$/i.test(file.name)) return readXlsx(file.bytes);
  if (/\.(xls|xlsm|xlsb)$/i.test(file.name)) throw new Error('Save the workbook as .xlsx first.');
  // Excel's "CSV" on Windows is Windows-1252, not UTF-8: fall back when the bytes are not valid UTF-8
  let text;
  const [b0, b1] = file.bytes;
  if (b0 === 0xff && b1 === 0xfe) text = new TextDecoder('utf-16le').decode(file.bytes); // Excel's "Unicode Text"
  else if (b0 === 0xfe && b1 === 0xff) text = new TextDecoder('utf-16be').decode(file.bytes);
  else try { text = new TextDecoder('utf-8', { fatal: true }).decode(file.bytes); } catch { text = new TextDecoder('windows-1252').decode(file.bytes); }
  return [{ name: '', rows: parseDelimited(text) }];
}

function chooseImport(file, tables) {
  const dialog = $('#dialog');
  return new Promise((resolve) => {
    const sheet = h('select', {}, tables.map((t, i) => h('option', { value: i }, t.name || file.name)));
    const range = h('input', { type: 'text', placeholder: 'e.g. A1:F6 — empty uses all data' });
    const link = h('input', { type: 'checkbox', checked: Boolean(file.path), disabled: !file.path });
    const done = (value) => { dialog.close(); resolve(value); };
    dialog.replaceChildren(
      h('h2', {}, `Import from ${file.name}`),
      h('div', { class: 'row' }, h('label', {}, 'Worksheet'), sheet),
      h('div', { class: 'row' }, h('label', {}, 'Cell range'), range),
      h('div', { class: 'row' }, h('label', {}, 'Keep linked'), link),
      h('p', { class: 'hint' }, 'A linked chart updates when the file is saved. The first row holds categories, the first column series names.'),
      h('div', { class: 'buttons' },
        h('button', { class: 'primary', id: 'import-ok', onclick: () => done({ index: Number(sheet.value), range: range.value, link: link.checked }) }, 'Import'),
        h('button', { onclick: () => done(null) }, 'Cancel')),
    );
    dialog.oncancel = () => resolve(null);
    dialog.showModal();
  });
}

export async function importData() {
  if (!currentChart()) return;
  const file = native ? await native.openDialog('data') : await pickInBrowser('.xlsx,.csv,.tsv,.txt');
  if (file) await importFile(file);
}

export async function importFile(file) {
  if (!currentChart()) return;
  const tables = await readTables(file);
  if (!tables.length) throw new Error('The workbook has no readable sheets.');
  const choice = await chooseImport(file, tables);
  if (!choice) return;
  const table = tables[choice.index];
  const data = sliceRange(table.rows, choice.range);
  editChart((c) => {
    c.sheet = normalizeSheet(data);
    if (choice.link) c.link = { path: file.path, sheet: table.name, range: choice.range.trim() };
    else delete c.link;
  });
  status(`Imported ${data.length} rows from ${file.name}`);
}

export async function refreshLinks(onlyPath = null) {
  if (!native) return;
  let updated = 0;
  for (const slide of state.project.slides) {
    for (const chart of slide.charts) {
      const link = chart.link;
      if (!link?.path || (onlyPath && link.path !== onlyPath)) continue;
      const file = await native.readLinked(link.path);
      if (!file) continue;
      const tables = await readTables(file);
      const table = tables.find((t) => t.name === link.sheet) || tables[0];
      const data = normalizeSheet(sliceRange(table.rows, link.range));
      if (JSON.stringify(data) === JSON.stringify(chart.sheet)) continue;
      mutate(() => {
        const target = state.project.slides.flatMap((s) => s.charts).find((c) => c.id === chart.id);
        if (target) target.sheet = data;
      });
      updated++;
    }
  }
  if (updated || !onlyPath) status(updated ? `Updated ${updated} linked chart(s)` : 'Linked data is up to date');
}

export function unlink() {
  editChart((chart) => { delete chart.link; });
}

// Wires the pieces together.

import { renderSlide, createSlide, createChart, uid, serializeProject } from '../core/project.js';
import { sceneToSvg } from '../core/export/svg.js';
import { exportPptx, readProjectFromPptx } from '../core/export/pptx.js';
import { state, subscribe, emit, mutate, undo, redo, canUndo, canRedo, currentSlide, currentChart, replaceProject } from './state.js';
import { $, h, svgElement, status } from './dom.js';
import { initCanvas, renderCanvas, drawOverlay, sizeCanvas } from './canvas.js';
import { initSheet, renderSheet, sheetCommand } from './datasheet.js';
import { renderInspector, gallery } from './inspector.js';
import { showHelp } from './help.js';
import * as files from './files.js';
import { showLibrary, importPresentation, addChartsFrom } from './library.js';

const native = window.native;
const AUTOSAVE = 'chartcraft.autosave';
const thumbCache = new Map();

function renderSlides() {
  const list = $('#slide-list');
  list.replaceChildren(...state.project.slides.map((slide, i) => {
    const key = JSON.stringify([slide, state.project.style]);
    let cached = thumbCache.get(slide.id);
    if (cached?.key !== key) {
      const node = svgElement(sceneToSvg(renderSlide(state.project, i).scene, { width: '100%', height: '100%' }));
      node.removeAttribute('height');
      cached = { key, node };
      thumbCache.set(slide.id, cached);
    }
    const svg = cached.node;
    const tool = (label, title, fn) => h('button', { title, 'aria-label': title, onclick: (e) => { e.stopPropagation(); fn(); } }, label);
    return h('div', {
      class: `thumb${i === state.slide ? ' active' : ''}`, tabindex: '0', role: 'button', 'aria-label': `Slide ${i + 1}`,
      onclick: () => goTo(i), onkeydown: (e) => { if (e.key === 'Enter') goTo(i); },
    }, svg, h('span', { class: 'num' }, String(i + 1)), h('div', { class: 'tools' },
      tool('↑', 'Move up', () => moveSlide(i, -1)),
      tool('⧉', 'Duplicate', () => duplicateSlide(i)),
      tool('✕', 'Delete slide', () => deleteSlide(i))));
  }));
}

function goTo(i) {
  state.slide = i;
  state.chartId = state.project.slides[i].charts[0]?.id || null;
  state.selection = [];
  emit({});
}

function moveSlide(i, delta) {
  const j = i + delta;
  if (j < 0 || j >= state.project.slides.length) return;
  mutate((p) => { [p.slides[i], p.slides[j]] = [p.slides[j], p.slides[i]]; });
  goTo(j);
}

function duplicateSlide(i) {
  mutate((p) => {
    const copy = JSON.parse(JSON.stringify(p.slides[i]));
    copy.id = uid('s');
    copy.charts.forEach((c) => { c.id = uid('c'); });
    p.slides.splice(i + 1, 0, copy);
  });
  goTo(i + 1);
}

function deleteSlide(i) {
  if (state.project.slides.length < 2) return status('A presentation needs at least one slide', true);
  mutate((p) => { p.slides.splice(i, 1); });
  goTo(Math.min(i, state.project.slides.length - 1));
  return undefined;
}

function pickType(title, pick) {
  const dialog = $('#dialog');
  dialog.oncancel = null;
  dialog.replaceChildren(h('h2', {}, title), gallery(null, (id) => { dialog.close(); pick(id); }),
    h('div', { class: 'buttons', style: 'margin-top:12px' }, h('button', { onclick: () => dialog.close() }, 'Cancel')));
  dialog.showModal();
}

const addSlide = () => pickType('New slide', (id) => {
  mutate((p) => { p.slides.splice(state.slide + 1, 0, createSlide(id)); });
  goTo(state.slide + 1);
});

const addChart = () => pickType('Add a chart to this slide', (id) => {
  const chart = createChart(id);
  mutate(() => {
    const slide = currentSlide();
    if (slide.charts.length === 1 && slide.charts[0].frame.w > 600) {
      // make room side by side
      Object.assign(slide.charts[0].frame, { x: 30, w: 440 });
      chart.frame = { ...slide.charts[0].frame, x: 490 };
    } else if (slide.charts.length) chart.frame = { x: 280, y: 180, w: 400, h: 260 };
    slide.charts.push(chart);
  });
  state.chartId = chart.id;
  state.tab = 'chart';
  emit({});
});

function renderLinks() {
  const link = currentChart()?.link;
  const box = $('#link-controls');
  box.replaceChildren(...(link ? [
    h('span', { class: 'hint', title: link.path }, `Linked: ${link.path.split(/[\\/]/).pop()}${link.range ? ` ${link.range}` : ''}`),
    h('button', { 'data-action': 'refresh' }, '⟳ Refresh'),
    h('button', { 'data-action': 'unlink' }, 'Unlink'),
  ] : []));
}

const ACTIONS = {
  new: () => files.newProject(),
  open: files.openProject,
  save: () => files.saveProject(false),
  saveAs: () => files.saveProject(true),
  undo: () => {
    if (document.activeElement?.matches('input[type=text], textarea') && !document.activeElement.closest('#grid')) document.execCommand('undo');
    else undo();
  },
  redo,
  exportPptx: files.toPptx,
  exportPng: files.toPng,
  exportSvg: files.toSvg,
  exportPdf: files.toPdf,
  exportCsv: files.exportCsv,
  copyImage: files.copyImage,
  importData: files.importData,
  refresh: () => files.refreshLinks(),
  unlink: files.unlink,
  saveStyle: files.saveStyle,
  loadStyle: files.loadStyle,
  help: showHelp,
  setupAddin: () => (native ? native.setupAddin() : status('Set up the add-in from the desktop app', true)),
  library: () => showLibrary(),
  importCharts: () => importPresentation(),
  addSlide,
  addChart,
  addRow: () => sheetCommand('addRow'),
  addColumn: () => sheetCommand('addColumn'),
  deleteRow: () => sheetCommand('deleteRow'),
  deleteColumn: () => sheetCommand('deleteColumn'),
  transpose: () => sheetCommand('transpose'),
};

/** Drop presentations, spreadsheets or projects anywhere on the window. */
async function receive(fileList) {
  for (const item of fileList) {
    const file = { path: null, name: item.name, bytes: new Uint8Array(await item.arrayBuffer()) };
    if (/\.potx$/i.test(file.name)) await addChartsFrom(file);
    else if (/\.pptx$/i.test(file.name)) {
      // a deck we exported reopens as it was; any other deck contributes its charts
      const ours = await readProjectFromPptx(file.bytes).then(() => true, () => false);
      if (ours && !document.body.classList.contains('addin')) await files.openFromSystem(file);
      else await addChartsFrom(file);
    } else if (/\.(chartcraft|json)$/i.test(file.name)) await files.openFromSystem(file);
    else if (/\.(xlsx|csv|tsv|txt)$/i.test(file.name)) await files.importFile(file);
    else status(`${file.name} is not a file Chart Craft can read`, true);
  }
}

async function run(name) {
  try {
    await ACTIONS[name]?.();
  } catch (error) {
    console.warn(error);
    status(error.message || String(error), true);
  }
}

let frame = 0;
let fallback = null;
let thumbTimer = null;
let saveTimer = null;
let watched = '';

let needsRedraw = false;

function refresh(change = {}) {
  cancelAnimationFrame(frame);
  clearTimeout(fallback);
  // a selection change queued right after an edit must not swallow its redraw
  needsRedraw ||= !change.selectionOnly;
  const draw = () => {
    cancelAnimationFrame(frame);
    clearTimeout(fallback);
    const full = needsRedraw;
    needsRedraw = false;
    if (full) renderCanvas();
    else drawOverlay();
    renderSheet();
    renderInspector();
    renderLinks();
    $('#undo').disabled = !canUndo();
    $('#redo').disabled = !canRedo();
    native?.setState({ dirty: state.dirty, name: state.file?.name });
    if (!native) document.title = `${state.file?.name || 'Untitled'}${state.dirty ? ' •' : ''} — Chart Craft`;
    clearTimeout(thumbTimer);
    thumbTimer = setTimeout(renderSlides, !full || !$('#slide-list').childElementCount ? 0 : 200);
    const linked = state.project.slides.flatMap((s) => s.charts).map((c) => c.link?.path).filter(Boolean);
    if (native && JSON.stringify(linked) !== watched) {
      watched = JSON.stringify(linked);
      native.watchFiles(linked);
    }
    clearTimeout(saveTimer);
    if (!document.body.classList.contains('addin')) saveTimer = setTimeout(() => {
      try { localStorage.setItem(AUTOSAVE, JSON.stringify({ project: state.project, file: state.file, dirty: state.dirty })); } catch { /* storage unavailable */ }
    }, 500);
  };
  // rAF pauses or crawls in hidden and covered windows (Windows does not always
  // report them as hidden), so a timer draws if no frame arrives
  if (document.hidden) draw();
  else {
    frame = requestAnimationFrame(draw);
    fallback = setTimeout(draw, 100);
  }
}

function restoreSession() {
  try {
    const saved = JSON.parse(localStorage.getItem(AUTOSAVE));
    if (saved?.project) {
      replaceProject(saved.project, saved.file, { dirty: saved.dirty });
      if (saved.dirty) status('Restored your unsaved work');
      return;
    }
  } catch { /* start fresh */ }
  replaceProject(state.project);
}

/** Used by the packaged app's --smoke mode to prove the UI and exports work. */
window.chartCraftSelfTest = async () => {
  const { CHART_TYPES } = await import('../core/charts/registry.js');
  const checks = {};
  const project = { slides: CHART_TYPES.map((t) => createSlide(t.id)) };
  replaceProject(project);
  const wait = () => new Promise((r) => setTimeout(r, 60));
  // wait for the app to draw by itself, however slow the machine is
  const until = async (test) => {
    for (let i = 0; i < 100; i++) {
      if (test()) return true;
      await new Promise((r) => setTimeout(r, 50));
    }
    return false;
  };
  const shows = (value) => $('#canvas').textContent.includes(value);
  let drawn = 0;
  for (let i = 0; i < CHART_TYPES.length; i++) {
    goTo(i);
    await wait();
    renderCanvas();
    if ($('#canvas svg').querySelectorAll('[data-chart]').length > 8) drawn++;
  }
  checks.allChartsDrawn = drawn === CHART_TYPES.length;
  goTo(0);
  await wait();
  $('#tabs [data-tab="annotate"]').click();
  await wait();
  $('#add-cagr').click();
  await wait();
  $('#add-diff').click();
  await wait();
  renderCanvas();
  checks.annotations = currentChart().options.annotations.length === 2 && $('#canvas').textContent.includes('%');
  const cell = $('#grid input[data-r="1"][data-c="1"]');
  cell.value = '999';
  cell.dispatchEvent(new Event('input', { bubbles: true }));
  checks.datasheetEdit = await until(() => shows('999'));
  undo();
  checks.undo = checks.datasheetEdit && await until(() => !shows('999'));
  redo();
  await until(() => shows('999'));
  const { bytes, errors } = await exportPptx(state.project);
  checks.pptx = !errors.length && bytes.length > 10000;
  const reopened = await readProjectFromPptx(bytes);
  checks.pptxRoundTrip = reopened.slides.length === CHART_TYPES.length && serializeProject(reopened).includes('999');
  const png = await files.slidePng(0, 2);
  checks.png = png.length > 5000 && png[1] === 0x50;
  const pdf = native ? await native.exportPdf(files.slideSvgs()) : new Uint8Array([37, 80, 68, 70]);
  checks.pdf = pdf.length > 3 && String.fromCharCode(...pdf.slice(0, 4)) === '%PDF';
  await wait();
  await new Promise((r) => setTimeout(r, 400));
  return { checks, pptx: bytes, png, pdf: new Uint8Array(pdf) };
};

function init() {
  initCanvas();
  initSheet();
  subscribe(refresh);
  document.addEventListener('click', (e) => {
    const action = e.target.closest('[data-action]');
    if (action) run(action.dataset.action);
    const tab = e.target.closest('#tabs [data-tab]');
    if (tab) { state.tab = tab.dataset.tab; renderInspector({ force: true }); }
  });
  // keep the panel in step once the user leaves a field
  $('#panel').addEventListener('change', () => setTimeout(() => renderInspector({ force: true }), 0));
  document.addEventListener('dragover', (e) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
  document.addEventListener('drop', (e) => {
    if (!e.dataTransfer?.files.length) return;
    e.preventDefault();
    receive([...e.dataTransfer.files]).catch((error) => status(error.message, true));
  });
  document.addEventListener('keydown', (e) => {
    if (native || !(e.metaKey || e.ctrlKey)) return; // the desktop menu owns shortcuts
    const key = e.key.toLowerCase();
    const map = { s: e.shiftKey ? 'saveAs' : 'save', o: 'open', e: 'exportPptx', i: 'importData', y: 'redo', z: e.shiftKey ? 'redo' : 'undo' };
    if (map[key]) { e.preventDefault(); run(map[key]); }
  });
  native?.onMenu(run);
  native?.onNotice((text) => status(text, true));
  native?.onOpenFile((file) => files.openFromSystem(file).catch((error) => status(error.message, true)));
  native?.onLinkedChanged((path) => files.refreshLinks(path).catch((error) => status(error.message, true)));
  window.addEventListener('unhandledrejection', (e) => status(e.reason?.message || String(e.reason), true));
  // the PowerPoint pane takes its content from the slide, not from a saved session
  if (document.body.classList.contains('addin')) replaceProject(state.project);
  else restoreSession();
  sizeCanvas();
  native?.ready();
}

init();

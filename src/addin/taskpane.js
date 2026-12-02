// The PowerPoint task pane and ribbon commands (one shared runtime).
// Selecting a chart on a slide loads its datasheet here; edits redraw it in place.

import { createHost, fromBase64 } from './ppt.js';
import { allCommands, elementFor, INSERT_PREFIX } from './commands.js';
import { cellFor, parseShapeName } from '../core/export/readback.js';
import { readXlsx, sliceRange } from '../core/import/xlsx.js';
import { normalizeSheet } from '../core/data.js';
import { renderCard, cardModel } from './card.js';
import { guideModel, renderGuide } from './guide.js';
import { resolveStyle } from '../core/theme.js';
import { changeType } from '../renderer/actions.js';
import { state, replaceProject, subscribe, currentChart, select, mutate } from '../renderer/state.js';
import { createProject, createChart, uid, renderSlide } from '../core/project.js';
import { retarget, targetAt } from '../core/targets.js';
import { visibleAnchors, previewAnchor, movedEnd } from './preview.js';
import { anchorButtons, ghostPoints } from './toolbar.js';
import { $, status } from '../renderer/dom.js';
import { setDropHandler, showLibrary } from '../renderer/library.js';
import '../renderer/app.js';

let host = null;
let link = null; // {slideId, shapeId, chartId} of the chart being edited
let applied = ''; // what the slide currently shows
let timer = null;
let busy = 0;
let lastTiming = '';
let onSlide = false; // is a Chart Craft chart (or part of one) selected on the slide right now
let session = null; // {chartId, annoId, end}: an arrow whose ends are being moved
let forceToolbar = false;
let partWatch = null;
let toolbarOn = null; // {slideId, shapeId} of the chart that has the on-slide buttons

function getHost() {
  if (!window.Office || !window.PowerPoint) throw new Error('Open this pane inside PowerPoint to draw on slides.');
  host ||= createHost({ PowerPoint: window.PowerPoint, Office: window.Office });
  return host;
}

const useTheme = () => $('#use-theme').checked;
const autoUpdate = () => $('#auto-update').checked;
const snapshot = () => JSON.stringify([currentChart(), state.project.style, useTheme()]);
const dirty = () => Boolean(link) && snapshot() !== applied;

// what the last selection check found, so "nothing happens" can be diagnosed from the pane
let note = '';
let selections = 0;
const setNote = (text) => { note = text; show(); };

function show() {
  const label = $('#ppt-state');
  label.textContent = link ? `${dirty() ? 'Chart changed here · the slide will update in a moment' : 'The slide is up to date'}${lastTiming ? ` · ${lastTiming}` : ''}` : '';
  label.title = note; // what the last selection check found, for diagnosis only
  $('[data-ppt="ppt-apply"]').disabled = !link || !dirty() || busy > 0;
  const chart = currentChart();
  const item = state.selection[0];
  const selected = link && chart && item?.kind ? cardModel(chart, state.selection, resolveStyle(state.project.style))?.title : null;
  const active = Boolean(link) && onSlide;
  renderGuide($('#guide'), guideModel({ linked: active, chart, selected: active ? selected : null, session: active && session ? { ...session, preview: pending?.annoId === session.annoId ? pending.text : null } : null }), guideAction);
  renderCard($('#sel-card'), { hide: !active });
}

/** Put a chart into the editor. `where` links it to a shape on a slide. */
function edit(chart, style, where) {
  link = where;
  onSlide = Boolean(where); // a chart that was just drawn or redrawn is selected on its slide
  replaceProject({ style, slides: [{ title: '', subtitle: '', source: '', charts: [chart] }] });
  applied = snapshot();
  show();
}

async function working(message, job) {
  busy++;
  status(message);
  try {
    const started = performance.now();
    const result = await job();
    try {
      const detail = host?.timings?.();
      const secs = (performance.now() - started) / 1000;
      if (secs > 1) lastTiming = `${message.replace('…', '')} took ${secs.toFixed(1)} s${detail ? ` (${detail})` : ''}`;
    } catch { /* timing is only a diagnostic */ }
    // a redrawn slide has a new id: keep pointing at the chart we are editing
    if (link && result?.previous && link.slideId === result.previous) link = { ...link, slideId: result.slideId };
    return result;
  } finally {
    busy--;
    show();
  }
}

export async function insert(chart, style = state.project.style) {
  const placed = await working('Drawing on the slide…', () => getHost().insertCharts([{ chart, style }], { useTheme: useTheme() }));
  edit(placed.chart, style, placed);
  status('Chart added. Edit the datasheet to change it.');
}

async function apply() {
  clearTimeout(timer);
  if (!dirty()) return;
  const sent = snapshot();
  const chart = JSON.parse(JSON.stringify(currentChart()));
  const placed = await working('Updating the slide…', () => getHost().updateChart({ ...link, chart, style: state.project.style, useTheme: useTheme() }));
  if (link?.chartId !== placed.chartId) return; // another chart was selected meanwhile
  link = placed;
  applied = sent;
  // adopt the position PowerPoint reported, in case the chart was moved there
  const current = currentChart();
  if (snapshot() === sent) {
    current.frame = placed.chart.frame;
    applied = snapshot();
  }
  status('Slide updated');
  show();
  if (dirty() && autoUpdate()) schedule();
}

function schedule() {
  clearTimeout(timer);
  timer = setTimeout(() => {
    // wait while someone is still typing in a cell
    if (busy) { schedule(); return; }
    apply().catch(report);
  }, 1200);
}

function report(error) {
  status(error.message || String(error), true);
  window.Office?.addin?.showAsTaskpane?.();
}

/** Redraw a chart from what was changed on its slide. Returns true if it was. */
async function applyEdits(target, { keepSelection = true } = {}) {
  const result = await working('Reading the slide…', () => getHost().applySlideEdits(target, { keepSelection }));
  if (!result) return false;
  if (!link || link.chartId === target.chartId) edit(result.chart, result.style, result);
  status(`Applied from the slide: ${[...new Set(result.changes)].join(', ')}`);
  return true;
}

/** Highlight in the datasheet what was clicked inside a chart on the slide. */
function point(part) {
  if (!part?.h) return;
  const chart = currentChart();
  const tab = part.h.kind === 'annotation' ? 'annotate' : 'element';
  select([{ ...part.h, chart: chart.id }], tab);
  setTimeout(() => {
    const cell = cellFor(chart, part.h);
    const input = cell && document.querySelector(`#grid input[data-r="${cell[0]}"][data-c="${cell[1]}"]`);
    input?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    input?.parentElement.classList.add('picked');
  }, 50);
}

let following = false;
let again = false;
let pressed = null; // the on-slide button that was just pressed
let acting = false;

/**
 * PowerPoint reports no mouse events, so a part that is selected is checked several times a second for
 * having been dragged or resized (arrow ends, labels, column segments). While an arrow end is being moved the
 * nearest anchor is highlighted and the new route and figure are previewed; once it stops moving the change
 * is folded into the chart, with nothing to press.
 */
let ticking = false;
function watchPart(found) {
  clearInterval(partWatch);
  partWatch = null;
  if (!found?.part?.b || found.ui) return;
  const part = found.part;
  const chartId = found.payload.chart.id;
  let last = '';
  let still = 0;
  partWatch = setInterval(async () => {
    if (ticking || busy || following || acting || link?.chartId !== chartId) return;
    ticking = true;
    try {
      const now = await getHost().selectionBox();
      const mark = now && parseShapeName(now.name);
      if (!mark || mark.index !== part.i) return;
      if (!now.box.some((v, k) => Math.abs(v - part.b[k]) > 2)) return;
      const key = now.box.map((v) => Math.round(v)).join(',');
      if (key !== last) {
        last = key;
        still = 0;
        await livePreview(part, now.box, chartId).catch(() => {});
        return;
      }
      if (++still < 4) return; // wait until it has stopped moving (about a second), so a pause mid-drag does not redraw the slide
      clearInterval(partWatch);
      partWatch = null;
      await applyEdits(link).catch(report);
    } catch { /* PowerPoint was busy; look again next time */ } finally {
      ticking = false;
    }
  }, 250);
}

/** Show where a dragged arrow end would snap to, and what the arrow would then read. */
async function livePreview(part, box, chartId) {
  const arrow = part.h?.kind === 'annotation' ? annotationById(part.h.id) : null;
  if (!arrow || !['cagr', 'diff'].includes(arrow.type) || !part.p) return;
  const moved = movedEnd(part.p, box, part.ae || null);
  if (!moved) return;
  const chart = currentChart();
  const anchorsObject = renderSlide(state.project, 0).anchors?.[chartId];
  const target = targetAt(anchorsObject, moved.x, moved.y, { level: arrow.type === 'diff' && arrow.kind === 'level', slack: 24 });
  const spots = anchorsNow(arrow);
  const index = target ? spots.findIndex((p) => p.cat === target.cat && (p.series ?? null) === (target.series ?? null)) : -1;
  const preview = index >= 0 ? previewAnchor({ chart, style: state.project.style, arrow, end: moved.end, spot: spots[index] }) : null;
  await getHost().showToolbar({
    slideId: link.slideId, shapeId: link.shapeId, chartId, buttons: [], ring: false, anchors: spots, force: true,
    highlight: preview ? index : -1,
    ...(preview ? { ghost: { points: ghostPoints(preview.line), label: preview.label } } : {}),
  });
  if (preview) status(`Release to anchor here: ${preview.text}`);
}

/** React to the selection on the slide, then to any on-slide button that was pressed. */
async function follow() {
  await followSelection();
  if (!pressed || acting) return;
  const ui = pressed;
  pressed = null;
  acting = true;
  try {
    await runButton(ui);
  } catch (error) {
    report(error);
  } finally {
    acting = false;
  }
}

async function followSelection() {
  if (busy || following) { again = following; return; }
  following = true;
  try {
    const found = await getHost().selectedChart();
    setNote(found ? `selection: ${found.part ? 'part of' : ''} chart ${found.payload.chart.type}` : 'selection: not a Chart Craft chart');
    const same = found && link && found.payload.chart.id === link.chartId && found.slideId === link.slideId;
    // leaving a chart is the moment to pick up what was changed on it (once, not on every later click)
    if (link && !same && !link.settled) {
      const left = link;
      const changed = await applyEdits(left).catch((error) => { report(error); return false; });
      if (link) link.settled = true;
      if (changed) { again = true; return; }
    }
    if (same) link.settled = false;
    if (!found) {
      session = null;
      pending = null;
      onSlide = false;
      watchPart(null);
      show();
      if (toolbarOn) { const gone = toolbarOn; toolbarOn = null; await getHost().hideToolbar(gone.slideId).catch(() => {}); }
      return;
    }
    pressed = found.ui || null;
    if (!onSlide) { onSlide = true; show(); }
    if (!same) {
      if (dirty()) await apply();
      edit(found.payload.chart, found.payload.style, { slideId: found.slideId, shapeId: found.shapeId, chartId: found.payload.chart.id });
      $('#use-theme').checked = Boolean(found.payload.useTheme);
      applied = snapshot();
      show();
      status('Loaded the selected chart');
      // selecting the whole chart also picks up earlier hand edits
      if (!found.part && await applyEdits(link, { keepSelection: false })) return;
    }
    if (found.part) point(found.part);
    watchPart(found);
    // selecting an arrow (or adding one) starts moving its ends; selecting something else ends it
    const hit = found.part?.h;
    const arrow = hit?.kind === 'annotation' ? annotationById(hit.id) : null;
    if (arrow && ['cagr', 'diff'].includes(arrow.type)) startSession(arrow);
    else if (session && (found.payload.chart.id !== session.chartId || (found.part && !found.ui))) session = null;
    if (!found.ui) await refreshToolbar(found);
  } finally {
    following = false;
    if (again) { again = false; setTimeout(() => follow().catch((e) => setNote(`selection error: ${e.message}`)), 0); }
  }
}

const annotationById = (id) => currentChart()?.options?.annotations?.find((a) => a.id === id) || null;

function startSession(arrow) {
  if (!session || session.annoId !== arrow.id) { session = { chartId: currentChart().id, annoId: arrow.id, end: 'head' }; pending = null; }
}

const anchorsNow = (arrow) => visibleAnchors(currentChart(), state.project.style, arrow);

let pending = null; // {index, annoId, end, change, text, line, label}: an anchor that is previewed, not placed yet

/** The button strip, and while an arrow is being moved the anchor dots on the chart. */
async function refreshToolbar(found) {
  toolbarOn = { slideId: found.slideId, shapeId: found.shapeId };
  const arrow = session && annotationById(session.annoId);
  const moving = Boolean(arrow) && session.chartId === found.payload.chart.id;
  const options = {
    ...toolbarOn, chartId: found.payload.chart.id, force: forceToolbar,
    ring: !moving,
    ...(moving ? { buttons: anchorButtons({ end: session.end, diff: arrow.type === 'diff', mode: arrow.mode }) } : {}),
    anchors: moving ? anchorsNow(arrow) : [],
    ...(moving && pending && pending.annoId === arrow.id ? { ghost: { points: ghostPoints(pending.line), label: pending.label }, highlight: pending.index, force: true } : {}),
  };
  forceToolbar = false;
  await getHost().showToolbar(options).catch((e) => setNote(`toolbar: ${e.message}`));
}

/** Change one annotation and redraw, after taking in what was edited by hand. */
async function changeAnnotation(id, change) {
  await applyEdits(link);
  const chart = JSON.parse(JSON.stringify(currentChart()));
  const target = chart.options.annotations.find((a) => a.id === id);
  if (!target) throw new Error('That arrow is no longer on the chart.');
  Object.assign(target, change);
  const placed = await working('Updating the slide…', () => getHost().updateChart({ ...link, chart, style: state.project.style, useTheme: useTheme() }));
  edit(placed.chart, state.project.style, placed);
}

/** A button of the strip under a selected chart, or an anchor dot. */
async function runButton(ui) {
  const action = ui.action;
  const where = toolbarOn || (link && { slideId: link.slideId, shapeId: link.shapeId });
  if (session && (action === 'tail' || action === 'head')) {
    pending = null;
    session.end = action;
    forceToolbar = true;
    status(`Click an red ring to move the ${action === 'tail' ? 'start' : 'end'} of the arrow`);
  } else if (session && (action === 'pct' || action === 'fig')) {
    await changeAnnotation(session.annoId, { mode: action === 'fig' ? 'abs' : 'rel' });
    status(action === 'fig' ? 'Showing the change as a figure' : 'Showing the change as a percent');
  } else if (session && action === 'done') {
    session = null;
    pending = null;
    forceToolbar = true;
  } else if (session && action === 'anchor') {
    const arrow = annotationById(session.annoId);
    const spot = arrow && anchorsNow(arrow)[ui.index];
    if (!spot) return;
    if (pending && pending.index === ui.index && pending.annoId === arrow.id && pending.end === session.end) {
      // second click on the same dot: place it
      const placed = pending;
      pending = null;
      await changeAnnotation(session.annoId, placed.change);
      status(`Placed. ${placed.text}`);
    } else {
      const found = previewAnchor({ chart: currentChart(), style: state.project.style, arrow, end: session.end, spot });
      const preview = found && { ...found, index: ui.index, annoId: arrow.id, end: session.end };
      if (!preview) { pending = null; status('The arrow is already anchored there'); }
      else {
        pending = preview;
        forceToolbar = true;
        status(`Preview: ${preview.text}. Click the same red ring again to place it, or another dot to try that one.`);
      }
    }
  } else if (action === 'delete') {
    const target = { slideId: link.slideId, shapeId: link.shapeId };
    await getHost().deleteShape(target);
    link = null;
    toolbarOn = null;
    status('Chart deleted');
    show();
    return;
  } else if (action === 'data') {
    await window.Office?.addin?.showAsTaskpane?.();
    status('Edit the numbers in the datasheet; the slide follows');
    document.querySelector('#grid input')?.focus();
  } else if (action === 'excel') {
    await openInExcel();
  } else {
    const before = new Set((currentChart()?.options?.annotations || []).map((a) => a.id));
    await runCommand(action);
    // a new CAGR or difference arrow can be moved straight away
    const added = (currentChart()?.options?.annotations || []).find((a) => !before.has(a.id) && ['cagr', 'diff'].includes(a.type));
    if (added) { startSession(added); status('Click an red ring to move the end; pick Start to move the other end'); }
  }
  // the chart was deselected by pressing the button: select it again, which brings the strip back
  if (link?.shapeId && !busy) await getHost().selectShape({ slideId: link.slideId, shapeId: link.shapeId ?? where?.shapeId }).catch(() => {});
}

const apiHeaders = { 'x-chartcraft': '1', 'content-type': 'application/json' };
const watching = new Map(); // chart id -> interval

/** Open the chart's numbers in a spreadsheet app and take them back whenever the file is saved. */
export async function openInExcel() {
  const chart = currentChart();
  if (!chart) throw new Error('Select a chart first.');
  const reply = await fetch('/api/excel/start', { method: 'POST', headers: apiHeaders, body: JSON.stringify({ id: chart.id, name: chart.title || chart.type, rows: normalizeSheet(chart.sheet) }) })
    .catch(() => { throw new Error('Open the Chart Craft app (and keep it running) to edit in Excel.'); });
  const body = await reply.json().catch(() => ({}));
  if (!reply.ok) throw new Error(body.error || 'Could not open Excel.');
  status('Opened in Excel. Save the workbook and the chart on the slide follows.');
  clearInterval(watching.get(chart.id));
  const id = chart.id;
  watching.set(id, setInterval(async () => {
    try {
      const poll = await (await fetch(`/api/excel/poll?id=${encodeURIComponent(id)}`, { headers: apiHeaders })).json();
      if (!poll.open) { clearInterval(watching.get(id)); watching.delete(id); return; }
      if (!poll.changed || currentChart()?.id !== id) return;
      const [first] = await readXlsx(fromBase64(poll.data));
      const data = normalizeSheet(sliceRange(first.rows, ''));
      mutate(() => { currentChart().sheet = data; });
      status('Took the numbers saved in Excel');
    } catch (error) {
      status(`Excel: ${error.message}`, true);
    }
  }, 1500));
}

/** Ribbon buttons. */
export async function runCommand(id) {
  if (id.startsWith(INSERT_PREFIX)) {
    const chart = createChart(id.slice(INSERT_PREFIX.length));
    await insert(chart, state.project.style);
    return;
  }
  if (id === 'open_library') {
    // a file picker needs a click inside the pane, so a ribbon click can only point at its button;
    // waiting for the picker here would leave PowerPoint on "working" for good
    await window.Office?.addin?.showAsTaskpane?.();
    status('Press “Library” in the pane to choose the files');
    $('[data-ppt="ppt-library"]')?.focus();
    return;
  }
  if (id === 'open_data') {
    await window.Office?.addin?.showAsTaskpane?.();
    status('Press “Import Excel / CSV” above the datasheet');
    $('[data-action="importData"]')?.focus();
    return;
  }
  const command = allCommands().find((c) => c.id === id);
  if (command?.element) {
    await working('Adding to the slide…', () => getHost().insertElement(command.element));
    status(`Added ${command.label.toLowerCase()}`);
    return;
  }
  if (command?.arrange) {
    const count = await getHost().arrangeShapes(command.arrange);
    status(`${command.label}: ${count} shapes`);
    return;
  }
  if (command?.format) {
    const count = await getHost().formatShapes(command.format);
    status(`${command.label}: ${count} shape(s)`);
    return;
  }
  if (command?.order) {
    await getHost().orderShapes(command.order);
    status(command.label);
    return;
  }
  if (command?.grouping) {
    await getHost().groupShapes(command.grouping);
    status(command.label);
    return;
  }
  if (command?.page) {
    await getHost().slidePage(command.page);
    status(command.label);
    return;
  }
  if (id === 'switch_decimals') {
    const count = await getHost().switchDecimalSymbols();
    status(`Switched decimals in ${count} text box(es)`);
    return;
  }
  await follow().catch(() => {});
  if (!link) throw new Error('Select a Chart Craft chart on the slide first.');
  if (id === 'apply_slide_edits') {
    if (!await applyEdits(link, { keepSelection: false })) status('Nothing was changed on the slide');
    return;
  }
  // hand edits go in first so the new annotation does not overwrite them
  await applyEdits(link);
  const element = elementFor(id, currentChart());
  const chart = JSON.parse(JSON.stringify(currentChart()));
  (chart.options.annotations ||= []).push({ id: uid('a'), ...element });
  const placed = await working('Updating the slide…', () => getHost().updateChart({ ...link, chart, style: state.project.style, useTheme: useTheme() }));
  edit(placed.chart, state.project.style, placed);
  status('Added to the chart');
}

/** Buttons of the guide: they do what the buttons on the slide do, in words. */
async function guideAction(kind, payload) {
  try {
    if (busy > 0) { status('Still working on the slide: wait a moment, then try again', true); return; }
    if (kind === 'insert') { await insert(createChart(payload), state.project.style); return; }
    if (kind === 'act') {
      if (payload === 'done') { session = null; forceToolbar = true; status('Done moving the arrow'); await refreshAfterSession(); return; }
      await runButton({ action: payload });
      return;
    }
    const arrow = annotationById(payload);
    if (!arrow) throw new Error('That arrow is no longer on the chart.');
    if (kind === 'arrow-move') {
      startSession(arrow);
      forceToolbar = true;
      status('Choose Start or End under the slide, then click an red ring');
      await getHost().selectShape({ slideId: link.slideId, shapeId: link.shapeId });
    } else if (kind === 'arrow-mode') {
      await changeAnnotation(payload, { mode: arrow.mode === 'abs' ? 'rel' : 'abs' });
    } else if (kind === 'arrow-remove') {
      const chart = JSON.parse(JSON.stringify(currentChart()));
      chart.options.annotations = chart.options.annotations.filter((a) => a.id !== payload);
      await applyEdits(link);
      const placed = await working('Updating the slide…', () => getHost().updateChart({ ...link, chart, style: state.project.style, useTheme: useTheme() }));
      if (session?.annoId === payload) session = null;
      edit(placed.chart, state.project.style, placed);
      status('Arrow removed');
    }
  } catch (error) {
    report(error);
  }
}

async function refreshAfterSession() {
  if (link?.shapeId) await getHost().selectShape({ slideId: link.slideId, shapeId: link.shapeId }).catch(() => {});
  show();
}

const paneCommands = {
  'ppt-insert': () => insert({ ...JSON.parse(JSON.stringify(currentChart())), id: uid('c') }),
  'ppt-apply': apply,
  'ppt-new': async () => {
    const project = createProject('stacked');
    edit(project.slides[0].charts[0], state.project.style, null);
  },
  'ppt-library': () => showLibrary(),
  'ppt-sync': () => runCommand('apply_slide_edits'),
  'ppt-excel': openInExcel,
  // switching the type keeps the numbers; the slide follows
  'ppt-type': (button) => changeType(button.dataset.type),
};

document.addEventListener('click', (event) => {
  const button = event.target.closest('[data-ppt]');
  if (button) Promise.resolve(paneCommands[button.dataset.ppt](button)).catch(report);
});

// charts picked in the library go straight onto the current slide
setDropHandler(async (items) => {
  try {
    const style = state.project.style;
    if (items.length <= 6) {
      const placed = await working('Drawing on the slide…', () => getHost().insertCharts(items.map((i) => ({ chart: { ...i.chart, id: uid('c') }, style })), { useTheme: useTheme() }));
      edit(placed.chart, style, placed);
      status(`Added ${items.length} chart(s) to the slide`);
    } else {
      await working('Adding slides…', () => getHost().insertSlides({ style, slides: items.map((i) => ({ id: uid('s'), title: i.name.slice(0, 80), subtitle: '', source: '', charts: [{ ...i.chart, id: uid('c') }] })) }));
      status(`Added ${items.length} slides`);
    }
  } catch (error) {
    report(error);
  }
});

subscribe((change) => {
  queueMicrotask(show);

  if (!change.selectionOnly && autoUpdate() && link) setTimeout(() => { if (dirty()) schedule(); }, 0);
});
for (const id of ['#use-theme', '#auto-update']) $(id).addEventListener('change', () => { show(); if (dirty() && autoUpdate()) schedule(); });

window.Office?.onReady((info) => {
  if (info?.host && info.host !== 'PowerPoint') {
    status('Chart Craft works in PowerPoint', true);
    return;
  }
  for (const { id } of allCommands()) {
    window.Office.actions?.associate(id, async (event) => {
      try {
        await runCommand(id);
      } catch (error) {
        report(error);
      } finally {
        event.completed();
      }
    });
  }
  window.Office.context?.document?.addHandlerAsync(window.Office.EventType.DocumentSelectionChanged, () => {
    selections++;
    setNote(`selection event ${selections}`);
    follow().catch((e) => setNote(`selection error: ${e.message}`));
  }, (result) => {
    if (result.status !== window.Office.AsyncResultStatus.Succeeded) setNote(`could not listen for selection: ${result.error?.message}`);
  });
  // starting a slide show or reading view: take the on-slide buttons away so they cannot show
  window.Office.context?.document?.addHandlerAsync(window.Office.EventType.ActiveViewChanged, () => {
    const gone = toolbarOn;
    toolbarOn = null;
    session = null;
    try { if (gone) getHost().hideToolbar(gone.slideId).catch(() => {}); } catch { /* not inside PowerPoint */ }
  });
  // buttons saved into the file earlier must not stay on its slides
  try { getHost().sweepToolbars().catch(() => {}); } catch { /* not inside PowerPoint */ }
  follow().catch(() => {});
});

window.chartCraftPane = { runCommand, apply, follow, openInExcel, link: () => link };
show();

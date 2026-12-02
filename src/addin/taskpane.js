// The PowerPoint task pane and ribbon commands (one shared runtime).
// Selecting a chart on a slide loads its datasheet here; edits redraw it in place.

import { createHost } from './ppt.js';
import { allCommands, elementFor, INSERT_PREFIX } from './commands.js';
import { cellFor } from '../core/export/readback.js';
import { state, replaceProject, subscribe, currentChart, select } from '../renderer/state.js';
import { createProject, createChart, uid } from '../core/project.js';
import { $, status } from '../renderer/dom.js';
import { setDropHandler, showLibrary } from '../renderer/library.js';
import '../renderer/app.js';

let host = null;
let link = null; // {slideId, shapeId, chartId} of the chart being edited
let applied = ''; // what the slide currently shows
let timer = null;
let busy = 0;

function getHost() {
  if (!window.Office) throw new Error('Chart Craft could not load Office.js, which PowerPoint add-ins fetch from Microsoft’s servers. Check the internet connection, then close and reopen this pane.');
  if (!window.PowerPoint) throw new Error('Open this pane inside PowerPoint to draw on slides.');
  host ||= createHost({ PowerPoint: window.PowerPoint, Office: window.Office });
  return host;
}

const useTheme = () => $('#use-theme').checked;
const autoUpdate = () => $('#auto-update').checked;
const snapshot = () => JSON.stringify([currentChart(), state.project.style, useTheme()]);
const dirty = () => Boolean(link) && snapshot() !== applied;

function show() {
  const label = $('#ppt-state');
  label.textContent = link ? (dirty() ? 'Editing a chart · changes not on the slide yet' : 'Editing the chart on your slide') : 'New chart · not on a slide yet';
  $('[data-ppt="ppt-apply"]').disabled = !link || !dirty() || busy > 0;
}

/** Put a chart into the editor. `where` links it to a shape on a slide. */
function edit(chart, style, where) {
  link = where;
  replaceProject({ style, slides: [{ title: '', subtitle: '', source: '', charts: [chart] }] });
  applied = snapshot();
  show();
}

async function working(message, job) {
  busy++;
  status(message);
  try {
    const result = await job();
    // a redrawn slide has a new id: keep pointing at the chart we are editing
    if (link && result?.previous && link.slideId === result.previous) link = { ...link, slideId: result.slideId };
    return result;
  } finally {
    busy--;
    show();
    if (!busy) idleWaiters.splice(0).forEach((resolve) => resolve());
    // a selection change that arrived while we were busy is handled now
    if (!busy && again && !following) { again = false; setTimeout(() => follow().catch(() => {}), 0); }
  }
}

export async function insert(chart, style = state.project.style) {
  const placed = await working('Drawing on the slide…', () => getHost().insertCharts([{ chart, style }], { useTheme: useTheme() }));
  edit(placed.chart, style, placed);
  status('Chart added. Edit the datasheet to change it.');
}

async function apply({ keepSelection = false } = {}) {
  clearTimeout(timer);
  if (!dirty()) return;
  const sent = snapshot();
  const chart = JSON.parse(JSON.stringify(currentChart()));
  const placed = await working('Updating the slide…', () => getHost().updateChart({ ...link, chart, style: state.project.style, useTheme: useTheme(), keepSelection }));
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
  // unsent pane edits go first: updateChart folds the slide's own edits in without losing them
  if (link && link.chartId === target.chartId && dirty()) {
    await apply({ keepSelection });
    return true;
  }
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
let chartSelected = false; // is a Chart Craft chart (or part of one) selected on the slide right now

/** React to the selection on the slide. */
let pendingFollow = null;
const idleWaiters = [];

/** Resolves once the current selection has been read, even if another read was already running. */
function follow() {
  if (busy) return new Promise((resolve) => idleWaiters.push(resolve)).then(follow);
  if (following) { again = true; return pendingFollow || Promise.resolve(); }
  pendingFollow = followNow().finally(() => { pendingFollow = null; });
  return pendingFollow;
}

async function followNow() {
  following = true;
  try {
    const found = await getHost().selectedChart();
    chartSelected = Boolean(found);
    const same = found && link && found.payload.chart.id === link.chartId && found.slideId === link.slideId;
    // leaving a chart is the moment to pick up what was changed on it (once, not on every later click)
    if (link && !same && !link.settled) {
      const left = link;
      const changed = await applyEdits(left).catch((error) => { report(error); return false; });
      if (link) link.settled = true;
      if (changed) { again = true; return; }
    }
    if (same) link.settled = false;
    if (!found) return;
    if (!same) {
      if (dirty()) {
        // send the pending edits without moving the user's selection, then read the selection again
        await apply({ keepSelection: true });
        again = true;
        return;
      }
      edit(found.payload.chart, found.payload.style, { slideId: found.slideId, shapeId: found.shapeId, chartId: found.payload.chart.id });
      $('#use-theme').checked = Boolean(found.payload.useTheme);
      applied = snapshot();
      show();
      status('Loaded the selected chart');
      // selecting the whole chart also picks up earlier hand edits
      if (!found.part && await applyEdits(link, { keepSelection: false })) return;
    }
    if (found.part) point(found.part);
  } finally {
    following = false;
    if (again) { again = false; setTimeout(() => follow().catch(() => {}), 0); }
  }
}

/** Ribbon buttons. */
export async function runCommand(id) {
  if (id.startsWith(INSERT_PREFIX)) {
    const chart = createChart(id.slice(INSERT_PREFIX.length));
    await insert(chart, state.project.style);
    // show the datasheet straight away, so the numbers can be replaced
    try { await window.Office?.addin?.showAsTaskpane?.(); } catch { /* the pane may already be open */ }
    return;
  }
  if (id === 'open_library') {
    await window.Office?.addin?.showAsTaskpane?.();
    await showLibrary();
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
  // never act on a chart that is no longer selected (it may be on another slide)
  if (!link || !chartSelected) throw new Error('Select a Chart Craft chart on the slide first.');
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

const paneCommands = {
  'ppt-insert': () => insert({ ...JSON.parse(JSON.stringify(currentChart())), id: uid('c') }),
  'ppt-apply': apply,
  'ppt-new': async () => {
    const project = createProject('stacked');
    edit(project.slides[0].charts[0], state.project.style, null);
  },
  'ppt-library': () => showLibrary(),
  'ppt-sync': () => runCommand('apply_slide_edits'),
};

document.addEventListener('click', (event) => {
  const button = event.target.closest('[data-ppt]');
  if (button) Promise.resolve(paneCommands[button.dataset.ppt]()).catch(report);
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
  window.Office.context?.document?.addHandlerAsync(window.Office.EventType.DocumentSelectionChanged, () => { follow().catch(() => {}); });
  follow().catch(() => {});
});

window.chartCraftPane = { runCommand, apply, follow, link: () => link };
show();

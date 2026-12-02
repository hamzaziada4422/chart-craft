// The interactive slide: selection, context menu, dragging labels and charts.

import { renderSlide } from '../core/project.js';
import { sceneToSvg } from '../core/export/svg.js';
import { arrowOf, targetAt, retarget } from '../core/targets.js';
import { SLIDE_W, SLIDE_H } from '../core/scene.js';
import { resolveStyle } from '../core/theme.js';
import { parseNumber } from '../core/format.js';
import { state, mutate, currentSlide, currentChart, select } from './state.js';
import { $, h, svgElement } from './dom.js';
import { openMenu, closeMenu } from './menu.js';
import * as act from './actions.js';

const canvas = () => $('#canvas');
let lastRender = null;
let drag = null;

export const getRender = () => lastRender;

/** The part of the slide on screen: everything, or just the chart in the PowerPoint pane. */
function view() {
  const chart = document.body.classList.contains('addin') ? currentChart() : null;
  if (!chart) return { x: 0, y: 0, w: SLIDE_W, h: SLIDE_H };
  const pad = 14;
  const f = chart.frame;
  return { x: f.x - pad, y: f.y - pad, w: f.w + 2 * pad, h: f.h + 2 * pad };
}

export function sizeCanvas() {
  const stage = $('#stage');
  const pad = 28;
  const v = view();
  const scale = Math.max(0.1, Math.min((stage.clientWidth - pad) / v.w, (stage.clientHeight - pad) / v.h));
  canvas().style.width = `${v.w * scale}px`;
  canvas().style.height = `${v.h * scale}px`;
  drawOverlay();
}

export function renderCanvas() {
  lastRender = renderSlide(state.project, state.slide);
  const svg = svgElement(sceneToSvg(lastRender.scene, { interactive: true, width: '100%', height: '100%' }));
  const v = view();
  svg.setAttribute('viewBox', `${v.x} ${v.y} ${v.w} ${v.h}`);
  canvas().replaceChildren(svg);
  if (document.body.classList.contains('addin')) sizeCanvas();
  else drawOverlay();
}

export function drawOverlay() {
  const root = canvas();
  root.querySelectorAll('.frame, .highlight, .end-handle').forEach((n) => n.remove());
  const slide = currentSlide();
  if (!slide) return;
  const v = view();
  const scale = root.clientWidth / v.w;
  const active = currentChart();
  for (const chart of slide.charts) {
    const f = chart.frame;
    const box = h('div', { class: `frame${chart === active ? ' active' : ''}`, style: `left:${(f.x - v.x) * scale}px;top:${(f.y - v.y) * scale}px;width:${f.w * scale}px;height:${f.h * scale}px` });
    if (chart === active && !document.body.classList.contains('addin')) {
      box.append(
        h('div', { class: 'handle move', title: 'Move chart', 'data-drag': 'move', 'data-id': chart.id }),
        h('div', { class: 'handle size', title: 'Resize chart', 'data-drag': 'size', 'data-id': chart.id }),
      );
    }
    root.append(box);
  }
  // round handles on the ends of a selected CAGR or difference arrow
  for (const item of state.selection) {
    if (item.kind !== 'annotation' || !lastRender) continue;
    const arrow = arrowOf(lastRender.scene, item.chart, item.id);
    if (!arrow) continue;
    for (const [end, x, y] of [['tail', arrow.x1, arrow.y1], ['head', arrow.x2, arrow.y2]]) {
      root.append(h('div', {
        class: 'end-handle', title: 'Drag onto a column', 'data-drag': 'end', 'data-end': end, 'data-id': item.chart, 'data-ann': item.id,
        style: `left:${(x - v.x) * scale}px;top:${(y - v.y) * scale}px`,
      }));
    }
  }
  // a selected waterfall connector gets a handle on the end it starts from
  for (const item of state.selection) {
    if (item.kind !== 'connector' || !lastRender) continue;
    const link = lastRender.scene.items.find((i) => i.t === 'line' && i.chart === item.chart && i.hit?.kind === 'connector' && i.hit.c === item.c);
    if (!link) continue;
    const start = link.x1 + link.y1 <= link.x2 + link.y2 ? [link.x1, link.y1] : [link.x2, link.y2];
    root.append(h('div', {
      class: 'end-handle', title: 'Drag to the column this should start from', 'data-drag': 'link', 'data-id': item.chart, 'data-column': item.c,
      style: `left:${(start[0] - v.x) * scale}px;top:${(start[1] - v.y) * scale}px`,
    }));
  }
  // outline selected elements
  const origin = root.getBoundingClientRect();
  for (const item of state.selection) {
    const hit = JSON.stringify(Object.fromEntries(['kind', 's', 'c', 'id'].filter((k) => item[k] !== undefined).map((k) => [k, item[k]])));
    const nodes = [...root.querySelectorAll('svg [data-hit]')].filter((n) => n.dataset.chart === item.chart && sameHit(JSON.parse(n.dataset.hit), JSON.parse(hit)));
    const shape = nodes.find((n) => ['rect', 'path', 'ellipse', 'polygon'].includes(n.tagName)) || nodes[0];
    if (!shape) continue;
    const r = shape.getBoundingClientRect();
    root.append(h('div', { class: 'highlight', style: `left:${r.left - origin.left - 2}px;top:${r.top - origin.top - 2}px;width:${r.width + 4}px;height:${r.height + 4}px` }));
  }
}

const sameHit = (a, b) => ['kind', 's', 'c', 'id'].every((k) => a[k] === b[k]);

function toSlide(event) {
  const r = canvas().getBoundingClientRect();
  const v = view();
  return { x: v.x + ((event.clientX - r.left) / r.width) * v.w, y: v.y + ((event.clientY - r.top) / r.height) * v.h };
}

function readTarget(target) {
  const node = target.closest?.('[data-hit], [data-label]');
  const chartNode = target.closest?.('[data-chart]');
  return {
    hit: node?.dataset.hit ? JSON.parse(node.dataset.hit) : null,
    label: node?.dataset.label || null,
    chart: node?.dataset.chart || chartNode?.dataset.chart || null,
  };
}

function chartAt(p) {
  return [...currentSlide().charts].reverse().find((c) => p.x >= c.frame.x && p.x <= c.frame.x + c.frame.w && p.y >= c.frame.y && p.y <= c.frame.y + c.frame.h);
}

function onDown(event) {
  closeMenu();
  if (event.button !== 0) return;
  canvas().focus({ preventScroll: true });
  const start = toSlide(event);
  const handle = event.target.dataset?.drag;
  if (handle === 'end') {
    const { id, ann, end } = event.target.dataset;
    event.preventDefault();
    drag = { type: 'end', chart: id, ann, end, start };
  } else if (handle === 'link') {
    const { id, column } = event.target.dataset;
    event.preventDefault();
    drag = { type: 'link', chart: id, column: Number(column), start };
  } else if (handle) {
    const chart = currentSlide().charts.find((c) => c.id === event.target.dataset.id);
    drag = { type: handle, chart: chart.id, start, frame: { ...chart.frame } };
  } else {
    const { hit, label, chart } = readTarget(event.target);
    if (!hit && !label) {
      const under = chartAt(start);
      state.chartId = under?.id || state.chartId;
      select([], 'chart');
      return;
    }
    if (hit) {
      const item = { ...hit, chart };
      if (['title', 'subtitle', 'source'].includes(hit.kind)) {
        select([], 'chart');
        $(`#slide-${hit.kind}`)?.focus();
        return;
      }
      const additive = event.shiftKey || event.metaKey || event.ctrlKey;
      const others = state.selection.filter((s) => !(sameHit(s, item) && s.chart === chart));
      const next = additive ? (others.length === state.selection.length ? [...state.selection, item] : others) : [item];
      select(next, hit.kind === 'annotation' ? 'annotate' : 'element');
    }
    if (label) {
      const owner = currentSlide().charts.find((c) => c.id === chart);
      const ann = label.startsWith('ann:') ? owner?.options.annotations?.find((a) => a.id === label.slice(4)) : null;
      drag = {
        type: 'label', chart, label, start,
        offset: [...(owner?.options.labelOffsets?.[label] || [0, 0])],
        ann: ann ? JSON.parse(JSON.stringify(ann)) : null,
      };
    }
  }
  if (drag) {
    drag.moved = false;
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp, { once: true });
  }
}

const round = (v) => Math.round(v * 10) / 10;

function onMove(event) {
  if (!drag) return;
  const p = toSlide(event);
  const dx = p.x - drag.start.x;
  const dy = p.y - drag.start.y;
  if (!drag.moved && Math.hypot(dx, dy) < 2) return;
  drag.moved = true;
  if (drag.type === 'end') {
    drag.target = previewTarget(drag.chart, p, drag.ann);
    const node = canvas().querySelector(`.end-handle[data-end="${drag.end}"][data-ann="${drag.ann}"]`);
    const v = view();
    const scale = canvas().clientWidth / v.w;
    if (node) Object.assign(node.style, { left: `${(p.x - v.x) * scale}px`, top: `${(p.y - v.y) * scale}px` });
    return;
  }
  if (drag.type === 'link') {
    drag.target = previewTarget(drag.chart, p);
    return;
  }
  const d = drag;
  mutate(() => {
    const chart = currentSlide().charts.find((c) => c.id === d.chart);
    if (!chart) return;
    if (d.type === 'move') {
      chart.frame.x = round(Math.max(0, Math.min(SLIDE_W - 40, d.frame.x + dx)));
      chart.frame.y = round(Math.max(0, Math.min(SLIDE_H - 40, d.frame.y + dy)));
    } else if (d.type === 'size') {
      chart.frame.w = round(Math.max(120, Math.min(SLIDE_W - chart.frame.x, d.frame.w + dx)));
      chart.frame.h = round(Math.max(90, Math.min(SLIDE_H - chart.frame.y, d.frame.h + dy)));
    } else if (d.ann) {
      const a = chart.options.annotations.find((x) => x.id === d.ann.id);
      if (!a) return;
      const fx = dx / chart.frame.w;
      const fy = dy / chart.frame.h;
      if (a.type === 'arrow') {
        Object.assign(a, { x1: d.ann.x1 + fx, y1: d.ann.y1 + fy, x2: d.ann.x2 + fx, y2: d.ann.y2 + fy });
      } else if (['text', 'harvey', 'checkbox', 'image'].includes(a.type)) {
        Object.assign(a, { x: d.ann.x + fx, y: d.ann.y + fy });
      } else if (a.type === 'diff') {
        // dragging a difference arrow slides it along the category axis
        a.offset = round((d.ann.offset || 0) + (chart.orientation === 'h' ? dy : dx));
      } else {
        const o = d.ann.labelOffset || [0, 0];
        a.labelOffset = [round(o[0] + dx), round(o[1] + dy)];
      }
    } else {
      (chart.options.labelOffsets ||= {})[d.label] = [round(d.offset[0] + dx), round(d.offset[1] + dy)];
    }
  }, { key: `drag:${d.chart}:${d.type}:${d.label || ''}:${d.start.x}:${d.start.y}` });
}

function onUp() {
  window.removeEventListener('pointermove', onMove);
  const done = drag;
  drag = null;
  clearTarget();
  if (done?.type === 'link' && done.moved && done.target && done.target.cat < done.column) {
    state.chartId = done.chart;
    act.connectFrom(done.column, done.target.cat);
    return;
  }
  if (done?.type !== 'end' || !done.moved) return;
  const chart = currentSlide().charts.find((c) => c.id === done.chart);
  const annotation = chart?.options.annotations?.find((a) => a.id === done.ann);
  const patch = annotation && retarget(annotation, done.end, done.target);
  state.chartId = done.chart;
  if (patch) act.updateAnnotation(done.ann, { ...patch, offset: undefined });
  else drawOverlay();
}

const clearTarget = () => canvas().querySelectorAll('.drop-target').forEach((n) => n.remove());

/** Find the column under the pointer and light it up. */
function previewTarget(chartId, p, annotationId) {
  clearTarget();
  const anchors = lastRender?.anchors[chartId];
  if (!anchors) return null;
  const chart = currentSlide().charts.find((c) => c.id === chartId);
  const type = annotationId ? chart?.options.annotations?.find((a) => a.id === annotationId)?.type : 'diff';
  const target = targetAt(anchors, p.x, p.y, { level: type === 'diff' && Boolean(annotationId) });
  if (!target) return null;
  const slot = anchors.slots[target.cat];
  const { plot, horizontal } = anchors;
  const v = view();
  const scale = canvas().clientWidth / v.w;
  const box = horizontal ? { x: plot.x, y: slot.u0, w: plot.w, h: slot.u1 - slot.u0 } : { x: slot.u0, y: plot.y, w: slot.u1 - slot.u0, h: plot.h };
  canvas().append(h('div', { class: 'drop-target', style: `left:${(box.x - v.x) * scale}px;top:${(box.y - v.y) * scale}px;width:${box.w * scale}px;height:${box.h * scale}px` }));
  return target;
}

/** Drag "CAGR arrow" or "Difference arrow" from the panel onto a column. */
const DRAGGED = 'application/x-chartcraft-arrow';

function onDragOver(event) {
  if (!event.dataTransfer.types.includes(DRAGGED)) return;
  event.preventDefault();
  const p = toSlide(event);
  const chart = chartAt(p);
  if (chart) previewTarget(chart.id, p);
}

function onDrop(event) {
  const kind = event.dataTransfer.getData(DRAGGED);
  if (!kind) return;
  event.preventDefault();
  clearTarget();
  const p = toSlide(event);
  const chart = chartAt(p);
  const anchors = chart && lastRender?.anchors[chart.id];
  const target = anchors && targetAt(anchors, p.x, p.y);
  if (!target) return;
  state.chartId = chart.id;
  const at = anchors.order.indexOf(target.cat);
  // from the dropped column to the last one, or to its neighbour if dropped on the end
  const other = at === anchors.order.length - 1 ? anchors.order[Math.max(0, at - 1)] : anchors.order.at(-1);
  if (other === target.cat) return;
  const [from, to] = [target.cat, other].sort((a, b) => a - b);
  const series = chart.type === 'line' ? { series: 0 } : {};
  act.addAnnotation(kind === 'cagr' ? { type: 'cagr', from, to } : { type: 'diff', from: { cat: from, ...series }, to: { cat: to, ...series }, mode: 'rel' });
}

function onContext(event) {
  event.preventDefault();
  const point = toSlide(event);
  let { hit, chart: chartId } = readTarget(event.target);
  chartId ||= chartAt(point)?.id;
  const chart = currentSlide().charts.find((c) => c.id === chartId);
  if (!chart) return;
  state.chartId = chart.id;
  const item = hit ? { ...hit, chart: chart.id } : null;
  if (item && !state.selection.some((s) => sameHit(s, item) && s.chart === chart.id)) select([item]);
  else if (!item) select([]);

  const entries = [];
  const category = act.CATEGORY_TYPES.includes(chart.type);
  const frac = () => ({
    x: Math.max(0, Math.min(0.9, (point.x - chart.frame.x) / chart.frame.w)),
    y: Math.max(0, Math.min(0.9, (point.y - chart.frame.y) / chart.frame.h)),
  });
  if (hit?.kind === 'annotation') {
    const a = chart.options.annotations.find((x) => x.id === hit.id);
    if (a?.type === 'diff') {
      for (const [mode, label] of [['rel', 'Relative difference (%)'], ['relrev', 'Relative, reversed'], ['abs', 'Absolute difference']]) {
        entries.push({ label: `${(a.mode || 'rel') === mode ? '✓ ' : ''}${label}`, run: () => act.updateAnnotation(a.id, { mode }) });
      }
    }
    entries.push({ label: 'Delete', run: () => act.removeAnnotation(hit.id) });
  } else if (hit?.kind === 'connector') {
    entries.push({ label: 'Remove connector (start new sum)', run: () => act.toggleBreak(hit.c) });
  } else if (hit && ['segment', 'series', 'total', 'category', 'row'].includes(hit.kind)) {
    if (hit.kind === 'segment') {
      const key = `${hit.s}:${hit.c}`;
      const opt = chart.options.pointOpts?.[key] || {};
      entries.push({ swatches: resolveStyle(state.project.style).colors, pick: (color) => act.setPoint(hit.s, hit.c, { color }) });
      entries.push({ label: opt.hideLabel ? 'Show label' : 'Hide label', run: () => act.setPoint(hit.s, hit.c, { hideLabel: !opt.hideLabel, showLabel: false }) });
      if (!opt.showLabel) entries.push({ label: 'Force label to show', run: () => act.setPoint(hit.s, hit.c, { showLabel: true, hideLabel: false }) });
      if (['pie', 'doughnut'].includes(chart.type)) entries.push({ label: opt.explode ? 'Return slice' : 'Pull slice out', run: () => act.setPoint(hit.s, hit.c, { explode: !opt.explode }) });
    }
    if (category) {
      entries.push('-');
      if (state.selection.length >= 2) {
        entries.push({ label: 'Difference arrow between selection', run: () => act.addDifference(hit.kind === 'segment') });
        entries.push({ label: 'CAGR between selection', run: act.addCagr });
      } else if (hit.c != null) {
        entries.push({ label: 'Add total difference arrow', run: () => act.addDifference(false) });
        if (hit.kind === 'segment') entries.push({ label: 'Add level difference arrow', run: () => act.addDifference(true) });
        entries.push({ label: 'Add CAGR arrow from here', run: act.addCagr });
      }
      if (hit.kind === 'segment' && hit.s != null) {
        const last = (chart.sheet[0]?.length || 2) - 2;
        entries.push({ label: 'Add series CAGR (first to last)', run: () => act.addAnnotation({ type: 'cagr', from: 0, to: last, series: hit.s }) });
      }
    }
    if (hit.s != null && ['stacked', 'clustered', 'combo'].includes(chart.type)) {
      const name = act.seriesName(chart, hit.s);
      const so = chart.options.seriesOpts?.[name] || {};
      entries.push('-');
      entries.push({ label: so.type === 'line' ? `Show "${name}" as columns` : `Show "${name}" as line`, run: () => act.setSeries(hit.s, { type: so.type === 'line' ? 'column' : 'line' }) });
      if (so.type === 'line') entries.push({ label: so.axis === 2 ? 'Move to primary axis' : 'Move to secondary axis', run: () => act.setSeries(hit.s, { axis: so.axis === 2 ? undefined : 2 }) });
    }
    if (chart.type === 'waterfall' && hit.c != null) {
      entries.push('-');
      entries.push({ label: 'Toggle total column ("e")', run: () => act.toggleTotal(hit.c) });
      entries.push({ label: chart.options.waterfall?.breaks?.includes(hit.c) ? 'Restore connector before' : 'Break connector before', run: () => act.toggleBreak(hit.c) });
    }
    if (category && hit.c != null && chart.type !== 'mekko') {
      const extra = chart.options.categoryGaps?.[hit.c];
      entries.push({ label: extra ? 'Remove gap before category' : 'Add gap before category', run: () => act.setOption(`categoryGaps.${hit.c}`, extra ? undefined : 0.5) });
    }
  }
  if (!hit || ['category', 'total'].includes(hit.kind)) {
    if (category) {
      entries.push('-');
      if (!hit) {
        entries.push({ label: 'Add CAGR arrow', run: act.addCagr });
        entries.push({ label: 'Add difference arrow', run: () => act.addDifference(false) });
      }
      entries.push({ label: 'Add average value line', run: () => act.addAnnotation({ type: 'valueline', value: 'mean' }) });
    }
    entries.push('-');
    entries.push({ label: 'Add text box here', run: () => act.addAnnotation({ type: 'text', text: 'Text', ...frac(), box: true }) });
    entries.push({ label: 'Add arrow here', run: () => { const p = frac(); act.addAnnotation({ type: 'arrow', x1: p.x, y1: p.y, x2: Math.min(1, p.x + 0.12), y2: Math.max(0, p.y - 0.1) }); } });
    entries.push({ label: 'Add Harvey ball here', run: () => act.addAnnotation({ type: 'harvey', ...frac(), fraction: 0.5, r: 11 }) });
    entries.push({ label: 'Add checkbox here', run: () => act.addAnnotation({ type: 'checkbox', ...frac(), state: 'check', r: 9 }) });
    entries.push('-');
    entries.push({ label: 'Reset moved labels', run: act.resetLabels });
  }
  openMenu(event.clientX, event.clientY, entries);
}

function onKey(event) {
  const chart = currentChart();
  const item = state.selection[0];
  if (event.key === 'Escape') return select([], 'chart');
  if (!chart || !item) return undefined;
  if (event.key === 'Delete' || event.key === 'Backspace') {
    event.preventDefault();
    if (item.kind === 'annotation') act.removeAnnotation(item.id);
    else if (item.kind === 'connector') { act.toggleBreak(item.c); select([]); }
    else if (item.kind === 'segment') state.selection.forEach((s) => act.setPoint(s.s, s.c, { hideLabel: true }, 'hide'));
    return undefined;
  }
  const arrows = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
  if (arrows[event.key] && item.kind === 'annotation') {
    event.preventDefault();
    const [dx, dy] = arrows[event.key].map((v) => v * (event.shiftKey ? 8 : 1));
    const a = chart.options.annotations.find((x) => x.id === item.id);
    if (!a) return undefined;
    if (a.type === 'valueline' && a.value !== 'mean') {
      const step = event.shiftKey ? 10 : 1;
      act.updateAnnotation(a.id, { value: String((parseNumber(a.value) ?? 0) + (dy ? -dy / Math.abs(dy) : dx / Math.abs(dx)) * step) }, 'nudge');
    } else if (a.type === 'arrow') {
      act.updateAnnotation(a.id, { x1: a.x1 + dx / chart.frame.w, x2: a.x2 + dx / chart.frame.w, y1: a.y1 + dy / chart.frame.h, y2: a.y2 + dy / chart.frame.h }, 'nudge');
    } else if (['text', 'harvey', 'checkbox', 'image'].includes(a.type)) {
      act.updateAnnotation(a.id, { x: a.x + dx / chart.frame.w, y: a.y + dy / chart.frame.h }, 'nudge');
    } else {
      const o = a.labelOffset || [0, 0];
      act.updateAnnotation(a.id, { labelOffset: [o[0] + dx, o[1] + dy] }, 'nudge');
    }
  }
  return undefined;
}

export function initCanvas() {
  const root = canvas();
  root.addEventListener('pointerdown', onDown);
  root.addEventListener('dragover', onDragOver);
  root.addEventListener('drop', onDrop);
  root.addEventListener('dragleave', (e) => { if (!root.contains(e.relatedTarget)) clearTarget(); });
  root.addEventListener('contextmenu', onContext);
  root.addEventListener('keydown', onKey);
  root.addEventListener('dblclick', (event) => {
    const { hit, chart } = readTarget(event.target);
    if (hit?.kind === 'segment' || hit?.kind === 'category') {
      document.dispatchEvent(new CustomEvent('focus-cell', { detail: { chart, ...hit } }));
    }
  });
  new ResizeObserver(sizeCanvas).observe($('#stage'));
}

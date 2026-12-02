// Operations on the current chart that the canvas, menus and inspector share.

import { state, mutate, currentChart, currentSlide, select } from './state.js';
import { uid, createChart } from '../core/project.js';
import { typeInfo, baseType } from '../core/charts/registry.js';
import { categoryData, normalizeSheet } from '../core/data.js';
import { isEquals } from '../core/calc.js';

export function editChart(fn, key) {
  const id = currentChart()?.id;
  if (!id) return;
  mutate(() => {
    const chart = currentSlide().charts.find((c) => c.id === id);
    if (chart) fn(chart, chart.options);
  }, { key: key ? `${id}:${key}` : null });
}

export function setOption(path, value, key = path) {
  editChart((_chart, options) => {
    const parts = path.split('.');
    let target = options;
    for (const p of parts.slice(0, -1)) target = target[p] ||= {};
    const last = parts.at(-1);
    if (value === undefined || value === '') delete target[last];
    else target[last] = value;
  }, key);
}

export const CATEGORY_TYPES = ['stacked', 'clustered', 'percent', 'combo', 'waterfall', 'line', 'area', 'area100', 'mekko', 'mekkoUnit'];

const layoutFamily = (type) => (['scatter', 'bubble'].includes(type) ? 'points'
  : type === 'gantt' || type === 'sunburst' ? type : 'grid');

/** Switch type, keeping data whenever the new type can read it. */
export function changeType(typeId) {
  const info = typeInfo(typeId);
  editChart((chart) => {
    const from = layoutFamily(chart.type);
    const to = baseType(typeId);
    if (from !== layoutFamily(to)) {
      const fresh = createChart(typeId, chart.frame);
      chart.sheet = fresh.sheet;
      chart.options = fresh.options;
      delete chart.link;
    }
    chart.type = to;
    chart.orientation = info.orientation || (['stacked', 'clustered', 'percent'].includes(to) ? 'v' : chart.orientation);
    if (!CATEGORY_TYPES.includes(to) || ['area', 'area100', 'line', 'waterfall', 'combo'].includes(to)) chart.orientation = info.orientation || 'v';
  });
  state.selection = [];
}

export function addAnnotation(annotation, tab = 'annotate') {
  const chart = currentChart();
  if (!chart) return;
  const id = uid('a');
  editChart((c, options) => { (options.annotations ||= []).push({ id, ...annotation }); });
  select([{ kind: 'annotation', id, chart: chart.id }], tab);
}

export function updateAnnotation(id, patch, key) {
  editChart((_c, options) => {
    const a = options.annotations?.find((x) => x.id === id);
    if (!a) return;
    Object.assign(a, patch);
    for (const k of Object.keys(patch)) if (patch[k] === undefined) delete a[k];
  }, key && `ann:${id}:${key}`);
}

export function removeAnnotation(id) {
  editChart((_c, options) => { options.annotations = (options.annotations || []).filter((a) => a.id !== id); });
  state.selection = [];
}

export function setPoint(s, c, patch, key) {
  editChart((_chart, options) => {
    const k = `${s}:${c}`;
    const next = { ...(options.pointOpts?.[k] || {}), ...patch };
    for (const [name, value] of Object.entries(next)) if (value === undefined || value === false || value === '') delete next[name];
    options.pointOpts ||= {};
    if (Object.keys(next).length) options.pointOpts[k] = next;
    else delete options.pointOpts[k];
  }, key && `pt:${s}:${c}:${key}`);
}

export function seriesName(chart, s) {
  return categoryData(chart.sheet, { widthRow: chart.type === 'mekkoUnit' }).series[s]?.name ?? '';
}

export function setSeries(s, patch, key) {
  editChart((chart, options) => {
    const name = seriesName(chart, s);
    const next = { ...(options.seriesOpts?.[name] || {}), ...patch };
    for (const [k, v] of Object.entries(next)) if (v === undefined || v === '') delete next[k];
    options.seriesOpts ||= {};
    options.seriesOpts[name] = next;
  }, key && `se:${s}:${key}`);
}

export function toggleBreak(c) {
  editChart((_chart, options) => {
    const set = new Set(options.waterfall?.breaks || []);
    if (set.has(c)) set.delete(c); else set.add(c);
    options.waterfall = { ...(options.waterfall || {}), breaks: [...set].sort((a, b) => a - b) };
  });
}

/** Start column c's connector at `source`; the column just before it is the default. */
export function connectFrom(c, source) {
  editChart((_chart, options) => {
    const from = { ...(options.waterfall?.from || {}) };
    if (source == null || source === c - 1 || source < 0 || source >= c) delete from[c];
    else from[c] = source;
    const breaks = (options.waterfall?.breaks || []).filter((b) => b !== c);
    options.waterfall = { ...(options.waterfall || {}), from, breaks };
  });
}

/** Turn a waterfall column into a calculated total ("e") or back into values. */
export function toggleTotal(c) {
  editChart((chart) => {
    const data = categoryData(chart.sheet);
    const has = data.series.some((s) => isEquals(s.raw[c]));
    const sheet = normalizeSheet(chart.sheet);
    for (const s of data.series) if (isEquals(s.raw[c])) sheet[s.row][c + 1] = '';
    if (!has) {
      const free = data.series.find((s) => !s.raw[c]?.trim()) || data.series[0];
      if (free) sheet[free.row][c + 1] = 'e';
    }
    chart.sheet = sheet;
  });
}

const categoryCount = (chart) => categoryData(chart.sheet, { widthRow: chart.type === 'mekkoUnit' }).categories.length;

/** Build the arrow the user most likely wants from what is selected. */
export function addCagr() {
  const chart = currentChart();
  const picked = state.selection.filter((i) => i.c != null && i.chart === chart.id);
  const last = categoryCount(chart) - 1;
  let from = 0;
  let to = last;
  const columns = [...new Set(picked.map((p) => p.c))].sort((a, b) => a - b);
  if (columns.length > 2) {
    columns.slice(1).forEach((end, i) => addAnnotation({ type: 'cagr', from: columns[i], to: end }));
    return;
  }
  if (columns.length === 2) [from, to] = columns;
  else if (columns.length === 1 && columns[0] < last) from = columns[0];
  if (from === to) return;
  addAnnotation({ type: 'cagr', from, to });
}

export function addDifference(level = false) {
  const chart = currentChart();
  const picked = state.selection.filter((i) => i.c != null && i.chart === chart.id);
  const last = categoryCount(chart) - 1;
  if (last < 0) return;
  const end = (i, fallback) => (i ? { cat: i.c, ...(level || chart.type === 'line' ? { series: i.s ?? 0 } : {}) } : fallback);
  const dflt = (cat) => ({ cat, ...(level || chart.type === 'line' ? { series: 0 } : {}) });
  let from;
  let to;
  if (picked.length >= 2) { from = end(picked[0]); to = end(picked.at(-1)); }
  else if (picked.length === 1) { from = end(picked[0]); to = dflt(picked[0].c === last ? 0 : last); }
  else { from = dflt(Math.max(0, last - 1)); to = dflt(last); }
  addAnnotation({ type: 'diff', from, to, mode: 'rel' });
}

export function resetLabels() {
  editChart((_c, options) => {
    delete options.labelOffsets;
    for (const a of options.annotations || []) { delete a.labelOffset; delete a.offset; }
  });
}

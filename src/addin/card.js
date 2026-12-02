// The selection card at the top of the pane: what think-cell shows in its floating panel when a
// label or segment is clicked. It edits the same chart options as the desktop inspector.

import { h } from '../renderer/dom.js';
import { state, mutate, currentChart } from '../renderer/state.js';
import * as act from '../renderer/actions.js';
import { categoryData, normalizeSheet } from '../core/data.js';
import { cellFor } from '../core/export/readback.js';
import { resolveStyle } from '../core/theme.js';
import { typeInfo } from '../core/charts/registry.js';

const STACKED = ['stacked', 'percent', 'combo', 'mekko', 'mekkoUnit', 'waterfall', 'area', 'area100'];

const row = (label, control) => h('div', { class: 'row' }, h('label', {}, label), control);
const choose = (value, options, onChange) => h('select', { onchange: (e) => onChange(e.target.value) },
  options.map(([v, label]) => h('option', { value: v, selected: String(v) === String(value) }, label)));

/** Same card, same choices, as plain data: used to build it and to test it without a browser. */
export function cardModel(chart, selection, style) {
  if (!chart) return null;
  const o = chart.options || {};
  const nf = o.numberFormat || {};
  const hit = selection?.[0];
  const sheet = normalizeSheet(chart.sheet);
  const category = act.CATEGORY_TYPES.includes(chart.type);
  const data = category ? categoryData(sheet, { widthRow: chart.type === 'mekkoUnit' }) : null;
  const seriesIndex = hit?.s ?? null;
  const series = seriesIndex != null && data?.series[seriesIndex] ? data.series[seriesIndex] : null;
  const cell = hit ? cellFor(chart, hit) : null;
  const percentChart = ['percent', 'area100', 'mekko', 'mekkoUnit'].includes(chart.type);
  const title = [series?.name, hit?.c != null && data?.categories?.[hit.c]].filter(Boolean).join(' · ') || typeInfo(chart.type)?.label || chart.type;
  return {
    title,
    value: cell ? { row: cell[0], col: cell[1], text: sheet[cell[0]]?.[cell[1]] ?? '' } : null,
    labelContent: category ? { value: o.labelContent || (percentChart ? 'percent' : 'value'), choices: [['value', 'Absolute'], ['percent', 'Percentage'], ['both', 'Value (percent)']] } : null,
    scale: { value: nf.scale || 1, choices: [[1, '×10⁰ (units)'], [1000, '×10³ (thousands)'], [1000000, '×10⁶ (millions)'], [1000000000, '×10⁹ (billions)']] },
    decimals: { value: nf.decimals ?? 'auto', choices: [['auto', 'Auto'], [0, '0'], [1, '1'], [2, '2'], [3, '3']] },
    segmentOrder: STACKED.includes(chart.type) ? { value: o.segmentOrder || 'sheet', choices: [['sheet', 'Segments in Sheet Order'], ['reverse', 'Segments Reversed'], ['desc', 'Largest at Base'], ['asc', 'Smallest at Base']] } : null,
    categoryOrder: category && chart.type !== 'line' ? { value: o.sortCategories || 'none', choices: [['none', 'Categories in Sheet Order'], ['desc', 'Largest First'], ['asc', 'Smallest First']] } : null,
    series: series ? { index: seriesIndex, name: series.name, color: o.seriesOpts?.[series.name]?.color || style?.colors?.[seriesIndex % (style.colors.length || 1)], hideLabels: Boolean(o.seriesOpts?.[series.name]?.hideLabels) } : null,
    fontSize: style?.fontSize ?? 12,
    textColor: String(style?.textColor || '#000000').toLowerCase(),
  };
}

let signature = '';

/** Rebuild the card when the chart or selection changed (not on every keystroke elsewhere). */
export function renderCard(container, { force = false, hide = false } = {}) {
  if (hide) { container.hidden = true; signature = ''; return; }
  const chart = currentChart();
  const key = `${chart?.id}|${chart?.type}|${JSON.stringify(state.selection[0] || null)}`;
  if (!force && key === signature) return;
  signature = key;
  const style = resolveStyle(state.project.style);
  const m = cardModel(chart, state.selection, style);
  container.replaceChildren();
  container.hidden = !m;
  if (!m) return;
  const set = (path, value) => act.setOption(path, value);
  const parts = [h('div', { class: 'card-title' }, m.title)];
  if (m.value) {
    parts.push(row('Value', h('input', {
      type: 'text', value: m.value.text, class: 'card-value',
      onchange: (e) => mutate(() => { const c = currentChart(); c.sheet[m.value.row][m.value.col] = e.target.value; }, { key: `cell:${m.value.row}:${m.value.col}` }),
    })));
  }
  if (m.labelContent) parts.push(row('Labels', choose(m.labelContent.value, m.labelContent.choices, (v) => set('labelContent', v))));
  parts.push(row('Show in', choose(m.scale.value, m.scale.choices, (v) => set('numberFormat.scale', Number(v) === 1 ? undefined : Number(v)))));
  parts.push(row('Decimals', choose(m.decimals.value, m.decimals.choices, (v) => set('numberFormat.decimals', v === 'auto' ? undefined : Number(v)))));
  if (m.segmentOrder) parts.push(row('Segments', choose(m.segmentOrder.value, m.segmentOrder.choices, (v) => set('segmentOrder', v === 'sheet' ? undefined : v))));
  if (m.categoryOrder) parts.push(row('Categories', choose(m.categoryOrder.value, m.categoryOrder.choices, (v) => set('sortCategories', v === 'none' ? undefined : v))));
  parts.push(row('Font size', h('input', { type: 'number', min: 6, max: 28, value: m.fontSize, onchange: (e) => mutate((p) => { p.style = { ...p.style, fontSize: Number(e.target.value) }; }, { key: 'style:size' }) })));
  parts.push(row('Text colour', h('input', { type: 'color', value: m.textColor, oninput: (e) => mutate((p) => { p.style = { ...p.style, textColor: e.target.value.toUpperCase() }; }, { key: 'style:textColor' }) })));
  if (m.series) {
    parts.push(row(`Fill (${m.series.name})`, h('input', { type: 'color', value: String(m.series.color || '#4a86c5').toLowerCase(), oninput: (e) => act.setSeries(m.series.index, { color: e.target.value }, 'color') })));
    parts.push(row('Hide labels', h('input', { type: 'checkbox', checked: m.series.hideLabels, onchange: (e) => act.setSeries(m.series.index, { hideLabels: e.target.checked || undefined }) })));
  }
  container.append(...parts);
}

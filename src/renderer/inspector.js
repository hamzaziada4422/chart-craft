// Right-hand property panel.

import { CHART_TYPES, baseType } from '../core/charts/registry.js';
import { createProject, renderSlide } from '../core/project.js';
import { sceneToSvg } from '../core/export/svg.js';
import { PALETTES, resolveStyle } from '../core/theme.js';
import { categoryData } from '../core/data.js';
import { state, mutate, currentSlide, currentChart, select } from './state.js';
import { $, h, svgElement } from './dom.js';
import * as act from './actions.js';

const thumbs = new Map();

export function typeThumbnail(id) {
  if (!thumbs.has(id)) {
    const project = createProject(id);
    const slide = project.slides[0];
    slide.title = '';
    const chart = slide.charts[0];
    chart.frame = { x: 20, y: 20, w: 920, h: 500 };
    Object.assign(chart.options, { showLabels: false, showTotals: false, legend: 'none', showCategoryLabels: false, hundredIndicator: false });
    if (id === 'scatter' || id === 'bubble') chart.options.legend = 'none';
    const { scene } = renderSlide(project, 0);
    scene.items = scene.items.filter((i) => i.t !== 'text' || id === 'gantt');
    thumbs.set(id, sceneToSvg(scene, { width: 96, height: 54 }));
  }
  return svgElement(thumbs.get(id));
}

export function gallery(activeId, pick) {
  return h('div', { class: 'gallery' }, CHART_TYPES.map((t) => h('button', {
    class: t.id === activeId ? 'active' : '', 'data-type': t.id, title: `${t.group}: ${t.label}`, onclick: () => pick(t.id),
  }, typeThumbnail(t.id), t.label)));
}

const row = (label, control) => h('div', { class: 'row' }, h('label', {}, label), control);

function text(value, onInput, props = {}) {
  return h('input', { type: 'text', value: value ?? '', oninput: (e) => onInput(e.target.value), ...props });
}

function check(value, onChange) {
  return h('input', { type: 'checkbox', checked: Boolean(value), onchange: (e) => onChange(e.target.checked) });
}

function choose(value, options, onChange) {
  return h('select', { onchange: (e) => onChange(e.target.value) },
    options.map(([v, label]) => h('option', { value: v, selected: String(v) === String(value) }, label)));
}

const number = (value, onInput, props = {}) => h('input', { type: 'number', value: value ?? '', step: 'any', oninput: (e) => onInput(e.target.value === '' ? undefined : Number(e.target.value)), ...props });

function opt(label, path, control) {
  return row(label, control((value) => act.setOption(path, value)));
}

function activeTypeId(chart) {
  if (chart.type === 'waterfall') {
    return chart.sheet.slice(1).some((r) => r.slice(1).some((v) => /^-/.test(v.trim()))) && /down|P&L/i.test(chart.sheet[1]?.[0] || '') ? 'waterfallDown' : 'waterfall';
  }
  return CHART_TYPES.find((t) => baseType(t.id) === chart.type && (t.orientation || 'v') === chart.orientation)?.id || chart.type;
}

function chartPanel() {
  const slide = currentSlide();
  const chart = currentChart();
  const slideField = (name, label) => row(label, text(slide[name], (v) => mutate(() => { currentSlide()[name] = v; }, { key: `slide:${name}` }), { id: `slide-${name}` }));
  // in the PowerPoint pane, slide titles belong to PowerPoint
  const out = document.body.classList.contains('addin') ? []
    : [h('h3', {}, 'Slide'), slideField('title', 'Title'), slideField('subtitle', 'Subtitle'), slideField('source', 'Source')];
  if (!chart) return out;
  const o = chart.options;
  const type = chart.type;
  const category = act.CATEGORY_TYPES.includes(type);
  const round = type === 'pie' || type === 'doughnut';
  const radar = type === 'radar';
  const sunburst = type === 'sunburst';
  const xy = type === 'scatter' || type === 'bubble';
  const nf = o.numberFormat || {};
  out.push(h('h3', {}, 'Chart type'), gallery(activeTypeId(chart), act.changeType));

  if (type !== 'gantt') {
    out.push(h('h3', {}, 'Labels'));
    out.push(opt('Show labels', 'showLabels', (set) => check(o.showLabels ?? type !== 'line', set)));
    if (['stacked', 'combo', 'mekko', 'mekkoUnit', 'area', 'waterfall', 'doughnut'].includes(type)) {
      out.push(opt('Show totals', 'showTotals', (set) => check(o.showTotals ?? (['mekko', 'mekkoUnit', 'doughnut'].includes(type) || (['stacked', 'combo'].includes(type) && categoryData(chart.sheet).series.length > 1)), set)));
    }
    if (category && type !== 'line') {
      const percent = ['percent', 'area100', 'mekko', 'mekkoUnit'].includes(type);
      out.push(opt('Label content', 'labelContent', (set) => choose(o.labelContent || (percent ? 'percent' : 'value'), [['value', 'Value'], ['percent', 'Percent'], ['both', 'Value (percent)'], ['series', 'Series name'], ['category', 'Category name']], set)));
    }
    if (sunburst) out.push(opt('Label content', 'labelContent', (set) => choose(o.labelContent || 'name', [['name', 'Name'], ['value', 'Value'], ['percent', 'Percent']], set)));
    if (round) out.push(opt('Label content', 'labelContent', (set) => choose(o.labelContent || 'percent', [['percent', 'Percent'], ['value', 'Value'], ['both', 'Value (percent)']], set)));
    if (xy) out.push(opt('Label content', 'labelContent', (set) => choose(o.labelContent || 'label', [['label', 'Point name'], ['xy', 'Name (x; y)'], ['size', 'Name and size']], set)));
    out.push(opt('Legend', 'legend', (set) => choose(o.legend || 'auto', [['auto', 'Automatic'], ['right', 'Right'], ['top', 'Top'], ['bottom', 'Bottom'], ...(category ? [['series', 'Series labels']] : []), ['none', 'None']], (v) => set(v === 'auto' ? undefined : v))));

    out.push(h('h3', {}, 'Number format'));
    out.push(opt('Percent decimals', 'pctDecimals', (set) => choose(o.pctDecimals ?? 0, [[0, '0'], [1, '1'], [2, '2']], (v) => set(Number(v) || undefined))));
    out.push(opt('Decimals', 'numberFormat.decimals', (set) => choose(nf.decimals ?? 'auto', [['auto', 'Automatic'], [0, '0'], [1, '1'], [2, '2'], [3, '3']], (v) => set(v === 'auto' ? undefined : Number(v)))));
    out.push(opt('Prefix', 'numberFormat.prefix', (set) => text(nf.prefix, set)));
    out.push(opt('Suffix', 'numberFormat.suffix', (set) => text(nf.suffix, set)));
    out.push(opt('Show in', 'numberFormat.scale', (set) => choose(nf.scale || 1, [[1, 'Units'], [1000, 'Thousands'], [1000000, 'Millions'], [1000000000, 'Billions']], (v) => set(Number(v) === 1 ? undefined : Number(v)))));
    out.push(opt('1,000 separator', 'numberFormat.thousands', (set) => check(nf.thousands ?? true, set)));
    out.push(opt('Plus sign', 'numberFormat.plusSign', (set) => check(nf.plusSign, set)));
    out.push(opt('(Negative)', 'numberFormat.negativeParens', (set) => check(nf.negativeParens, set)));
  }

  if (category) {
    out.push(h('h3', {}, 'Layout and axis'));
    if (!['area', 'area100'].includes(type)) {
      out.push(row('Direction', choose(chart.orientation, [['v', 'Vertical'], ['h', 'Horizontal']], (v) => act.editChart((c) => { c.orientation = v; }))));
    }
    if (!['line', 'area', 'area100', 'mekko', 'mekkoUnit'].includes(type)) {
      out.push(opt('Gap width %', 'gap', (set) => number(o.gap ?? (type === 'clustered' ? 60 : 50), set, { min: 0, max: 500, step: 10 })));
    }
    if (['stacked', 'percent', 'combo', 'mekko', 'mekkoUnit', 'waterfall', 'area', 'area100'].includes(type)) {
      const sheetOnly = ['waterfall', 'area', 'area100'].includes(type);
      out.push(opt('Segment order', 'segmentOrder', (set) => choose(o.segmentOrder || 'sheet', [['sheet', 'As in datasheet'], ['reverse', 'Reversed'], ...(sheetOnly ? [] : [['desc', 'Largest at base'], ['asc', 'Smallest at base']])], set)));
    }
    if (!['line', 'waterfall'].includes(type)) {
      out.push(opt('Sort categories', 'sortCategories', (set) => choose(o.sortCategories || 'none', [['none', 'No'], ['desc', 'Largest first'], ['asc', 'Smallest first']], set)));
    }
    out.push(opt('Value axis', 'axis.show', (set) => check(o.axis?.show ?? type === 'line', set)));
    out.push(opt('Gridlines', 'gridlines', (set) => check(o.gridlines, set)));
    out.push(opt('Axis minimum', 'axis.min', (set) => text(o.axis?.min, set, { placeholder: 'auto' })));
    out.push(opt('Axis maximum', 'axis.max', (set) => text(o.axis?.max, set, { placeholder: 'auto' })));
    out.push(opt('Axis title', 'axis.title', (set) => text(o.axis?.title, set)));
    if (!['percent', 'area100', 'mekko'].includes(type)) {
      const brk = o.axis?.break || {};
      const setBreak = (key, value) => act.editChart((_c, options) => {
        const next = { ...(options.axis?.break || {}), [key]: value };
        options.axis = { ...(options.axis || {}), break: next };
        if (next.from == null && next.to == null) delete options.axis.break;
      }, `break:${key}`);
      out.push(row('Axis break from', number(brk.from, (v) => setBreak('from', v), { placeholder: 'none' })));
      out.push(row('Axis break to', number(brk.to, (v) => setBreak('to', v), { placeholder: 'none' })));
    }
    if (type === 'waterfall') {
      out.push(opt('Connectors', 'waterfall.connectors', (set) => check(o.waterfall?.connectors ?? true, set)));
      out.push(opt('Up / down colours', 'waterfall.signColors', (set) => check(o.waterfall?.signColors ?? categoryData(chart.sheet).series.length === 1, set)));
      out.push(h('p', { class: 'hint' }, 'Right-click a column to toggle a total or break a connector.'));
    }
    if (['stacked', 'percent', 'mekko', 'mekkoUnit'].includes(type)) out.push(opt('Series connectors', 'connectors', (set) => check(o.connectors, set)));
    if (['percent', 'area100', 'mekko', 'mekkoUnit'].includes(type)) out.push(opt('100% indicator', 'hundredIndicator', (set) => check(o.hundredIndicator ?? true, set)));
    if (['line', 'combo', 'stacked', 'clustered', 'area', 'area100'].includes(type)) {
      out.push(opt('Interpolate gaps', 'interpolate', (set) => check(o.interpolate ?? true, set)));
    }
    if (type === 'combo') out.push(opt('Secondary axis', 'axis2.show', (set) => check(o.axis2?.show, set)));
    if (['area', 'area100'].includes(type)) out.push(opt('Overlap areas', 'overlap', (set) => check(o.overlap, set)));
    if (type === 'line') {
      out.push(opt('Category spacing', 'categoryAxis', (set) => choose(o.categoryAxis || 'auto', [['auto', 'Automatic (dates by time)'], ['value', 'By number or date'], ['even', 'Even']], (v) => set(v === 'auto' ? undefined : v))));
    }
    if (['line', 'combo'].includes(type)) {
      out.push(opt('Smooth lines', 'smooth', (set) => check(o.smooth, set)));
      out.push(opt('Markers', 'markers', (set) => check(o.markers ?? true, set)));
    }
    if (type === 'line') {
      out.push(row('Error bars', check(o.errorBars, (v) => act.setOption('errorBars', v ? { low: 0, high: categoryData(chart.sheet).series.length - 1 } : undefined))));
    }
  }
  if (round) {
    out.push(h('h3', {}, 'Pie'));
    out.push(opt('Start angle °', 'startAngle', (set) => number(o.startAngle ?? 0, set, { step: 15 })));
    if (type === 'doughnut') out.push(opt('Hole size', 'hole', (set) => number(o.hole ?? 0.58, set, { min: 0.2, max: 0.85, step: 0.05 })));
  }
  if (radar) {
    out.push(h('h3', {}, 'Radar'));
    out.push(opt('Filled', 'filled', (set) => check(o.filled, set)));
    out.push(opt('Markers', 'markers', (set) => check(o.markers ?? !o.filled, set)));
    out.push(opt('Gridlines', 'gridlines', (set) => check(o.gridlines ?? true, set)));
    out.push(opt('Axis maximum', 'axis.max', (set) => text(o.axis?.max, set, { placeholder: 'auto' })));
  }
  if (sunburst) {
    out.push(h('h3', {}, 'Sunburst'));
    out.push(opt('Hole size', 'hole', (set) => number(o.hole ?? 0.24, set, { min: 0, max: 0.7, step: 0.05 })));
    out.push(opt('Show total', 'showTotals', (set) => check(o.showTotals ?? true, set)));
  }
  if (xy) {
    out.push(h('h3', {}, 'Axes and analysis'));
    if (type === 'scatter') out.push(opt('Connect points', 'connect', (set) => check(o.connect, set)));
    out.push(opt('Trend line', 'trendline', (set) => check(o.trendline, set)));
    out.push(opt('Average lines', 'meanLines', (set) => check(o.meanLines, set)));
    out.push(opt('Partition at X', 'partition.x', (set) => text(o.partition?.x, set)));
    out.push(opt('Partition at Y', 'partition.y', (set) => text(o.partition?.y, set)));
    out.push(opt('Gridlines', 'gridlines', (set) => check(o.gridlines, set)));
    for (const [label, path, value] of [['X minimum', 'xAxis.min', o.xAxis?.min], ['X maximum', 'xAxis.max', o.xAxis?.max], ['Y minimum', 'axis.min', o.axis?.min], ['Y maximum', 'axis.max', o.axis?.max], ['X title', 'xAxis.title', o.xAxis?.title], ['Y title', 'axis.title', o.axis?.title]]) {
      out.push(opt(label, path, (set) => text(value, set, { placeholder: 'auto' })));
    }
    if (type === 'bubble') out.push(opt('Bubble size', 'bubbleScale', (set) => number(o.bubbleScale ?? 0.11, set, { min: 0.03, max: 0.3, step: 0.01 })));
    if (type === 'scatter') out.push(opt('Shape by group', 'shapesByGroup', (set) => check(o.shapesByGroup, set)));
  }
  if (type === 'football') {
    out.push(h('h3', {}, 'Range chart'));
    out.push(opt('Marker values', 'showMarkerLabels', (set) => check(o.showMarkerLabels, set)));
    out.push(opt('Gridlines', 'gridlines', (set) => check(o.gridlines ?? true, set)));
    out.push(opt('Axis minimum', 'axis.min', (set) => text(o.axis?.min, set, { placeholder: 'auto' })));
    out.push(opt('Axis maximum', 'axis.max', (set) => text(o.axis?.max, set, { placeholder: 'auto' })));
    out.push(row('Reference', h('button', { onclick: () => act.addAnnotation({ type: 'valueline', value: '50', label: 'Target {value}' }) }, 'Add value line')));
  }
  if (type === 'gantt') {
    const g = o.gantt || {};
    out.push(h('h3', {}, 'Timeline'));
    out.push(opt('Scale', 'gantt.unit', (set) => choose(g.unit || 'auto', [['auto', 'Automatic'], ['day', 'Days'], ['week', 'Weeks'], ['month', 'Months'], ['quarter', 'Quarters'], ['year', 'Years']], set)));
    out.push(opt('Start date', 'gantt.from', (set) => text(g.from, set, { placeholder: 'auto' })));
    out.push(opt('End date', 'gantt.to', (set) => text(g.to, set, { placeholder: 'auto' })));
    out.push(opt('Today line', 'gantt.today', (set) => text(g.today, set, { placeholder: 'off, auto or date' })));
    out.push(opt('Date labels', 'gantt.dateLabels', (set) => check(g.dateLabels, set)));
    out.push(opt('Row shading', 'gantt.banding', (set) => check(g.banding ?? true, set)));
    out.push(opt('Weekends', 'gantt.weekends', (set) => check(g.weekends ?? true, set)));
    out.push(opt('Colour by group', 'gantt.colorByGroup', (set) => check(g.colorByGroup, set)));
    out.push(opt('Row height', 'gantt.rowHeight', (set) => number(g.rowHeight ?? 28, set, { min: 12, max: 60 })));
  }

  out.push(h('h3', {}, 'Position on the slide (points)'));
  for (const [label, key] of [['Left', 'x'], ['Top', 'y'], ['Width', 'w'], ['Height', 'h']]) {
    out.push(row(label, number(chart.frame[key], (v) => v != null && act.editChart((c) => { c.frame[key] = Math.max(key === 'w' || key === 'h' ? 60 : 0, v); }, `frame:${key}`))));
  }
  if (slide.charts.length > 1) {
    out.push(h('div', { class: 'buttons' }, h('button', { class: 'danger', onclick: () => mutate(() => { const s = currentSlide(); s.charts = s.charts.filter((c) => c.id !== chart.id); }) }, 'Delete this chart')));
  }
  return out;
}

function annotationCard(chart, a) {
  const data = categoryData(chart.sheet, { widthRow: chart.type === 'mekkoUnit' });
  const cats = data.categories.map((c, i) => [i, c || `Column ${i + 1}`]);
  const series = [['', 'Column total'], ...data.series.map((s, i) => [i, s.name || `Series ${i + 1}`])];
  const set = (patch, key) => act.updateAnnotation(a.id, patch, key);
  const names = { cagr: 'CAGR arrow', diff: 'Difference arrow', valueline: 'Value line', text: 'Text box', arrow: 'Arrow', harvey: 'Harvey ball', checkbox: 'Checkbox', image: 'Picture' };
  const body = [];
  if (a.type === 'cagr') {
    body.push(row('From', choose(a.from, cats, (v) => set({ from: Number(v) }))));
    body.push(row('To', choose(a.to, cats, (v) => set({ to: Number(v) }))));
    body.push(row('Based on', choose(a.series ?? '', series, (v) => set({ series: v === '' ? undefined : Number(v) }))));
    body.push(row('Decimals', number(a.decimals ?? 1, (v) => set({ decimals: v }, 'dec'), { min: 0, max: 4, step: 1 })));
    body.push(row('Label', text(a.label, (v) => set({ label: v || undefined }, 'label'), { placeholder: '{value}' })));
  }
  if (a.type === 'diff') {
    for (const [key, label] of [['from', 'From'], ['to', 'To']]) {
      const end = a[key] || {};
      body.push(row(label, choose(end.value != null ? 'value' : end.cat, [...cats, ['value', 'Fixed value…']], (v) => set({ [key]: v === 'value' ? { value: '0' } : { cat: Number(v), ...(end.series != null ? { series: end.series } : {}) } }))));
      if (end.value != null) body.push(row('Value', text(end.value, (v) => set({ [key]: { value: v } }, key))));
      else body.push(row('Level', choose(end.series ?? '', series, (v) => set({ [key]: { cat: end.cat, ...(v === '' ? {} : { series: Number(v) }) } }))));
    }
    body.push(row('Shows', choose(a.mode || 'rel', [['rel', 'Relative %'], ['relrev', 'Relative, reversed'], ['abs', 'Absolute'], ['pct100', '% of start column’s 100%']], (v) => set({ mode: v }))));
    body.push(row('Placement', choose(a.position || 'auto', [['auto', 'Automatic'], ['right', 'Right of chart'], ['between', 'Between columns']], (v) => set({ position: v === 'auto' ? undefined : v, offset: undefined }))));
    body.push(row('Decimals', number(a.decimals ?? '', (v) => set({ decimals: v }, 'dec'), { min: 0, max: 4, step: 1, placeholder: 'auto' })));
    body.push(row('Label', text(a.label, (v) => set({ label: v || undefined }, 'label'), { placeholder: '{value}' })));
  }
  if (a.type === 'valueline') {
    const mean = a.value === 'mean';
    body.push(row('Average', check(mean, (v) => set({ value: v ? 'mean' : '0' }))));
    if (!mean) body.push(row('Value', text(a.value, (v) => set({ value: v }, 'value'))));
    body.push(row('Label', text(a.label, (v) => set({ label: v || undefined }, 'label'), { placeholder: '{value}' })));
  }
  if (a.type === 'text') {
    body.push(row('Text', h('textarea', { rows: 2, oninput: (e) => set({ text: e.target.value }, 'text') }, a.text || '')));
    body.push(row('Size', number(a.size ?? '', (v) => set({ size: v }, 'size'), { min: 6, max: 60, placeholder: 'auto' })));
    body.push(row('Max width', number(a.width ?? 180, (v) => set({ width: v }, 'width'), { min: 30, max: 900, step: 10 })));
    body.push(row('Bold', check(a.bold, (v) => set({ bold: v || undefined }))));
    body.push(row('Box', check(a.box, (v) => set({ box: v || undefined }))));
  }
  if (a.type === 'arrow') body.push(row('Dashed', check(a.dashed, (v) => set({ dashed: v || undefined }))));
  if (a.type === 'harvey') body.push(row('Fill', choose(a.fraction ?? 0.5, [[0, 'Empty'], [0.25, '25%'], [0.5, '50%'], [0.75, '75%'], [1, 'Full']], (v) => set({ fraction: Number(v) }))));
  if (a.type === 'checkbox') body.push(row('State', choose(a.state || 'check', [['check', 'Tick'], ['cross', 'Cross'], ['empty', 'Empty']], (v) => set({ state: v }))));
  if (['harvey', 'checkbox'].includes(a.type)) body.push(row('Size', number(a.r ?? 10, (v) => v && set({ r: v }, 'r'), { min: 4, max: 60 })));
  if (a.type === 'image') {
    body.push(row('Width', number(a.w, (v) => v >= 8 && set({ w: v, h: (v * a.h) / a.w }, 'w'), { min: 8, max: 960 })));
    return card(a, names, body);
  }
  body.push(row('Colour', h('input', { type: 'color', value: a.color || '#4b5058', oninput: (e) => set({ color: e.target.value }, 'color') })));
  return card(a, names, body);
}

function card(a, names, body) {
  const active = state.selection.some((s) => s.id === a.id);
  return h('div', { class: `card${active ? ' active' : ''}` },
    h('header', {}, h('span', {}, names[a.type] || a.type), h('button', { class: 'danger', title: 'Delete', 'aria-label': 'Delete annotation', onclick: () => act.removeAnnotation(a.id) }, '✕')),
    body);
}

function draggable(kind, button) {
  button.draggable = true;
  button.title = 'Click, or drag onto a column';
  button.addEventListener('dragstart', (e) => e.dataTransfer.setData('application/x-chartcraft-arrow', kind));
  return button;
}

function annotatePanel() {
  const chart = currentChart();
  if (!chart) return [h('p', { class: 'hint' }, 'Add a chart first.')];
  const category = act.CATEGORY_TYPES.includes(chart.type);
  const free = (a) => () => act.addAnnotation(a);
  const out = [];
  if (category) {
    out.push(h('h3', {}, 'From the data'), h('div', { class: 'buttons' },
      draggable('cagr', h('button', { id: 'add-cagr', onclick: act.addCagr }, 'CAGR arrow')),
      draggable('diff', h('button', { id: 'add-diff', onclick: () => act.addDifference(false) }, 'Difference arrow')),
      h('button', { onclick: () => act.addDifference(true) }, 'Level difference'),
      h('button', { onclick: free({ type: 'valueline', value: 'mean' }) }, 'Average line'),
      h('button', { onclick: free({ type: 'valueline', value: '0' }) }, 'Value line')));
    out.push(h('p', { class: 'hint' }, 'Drag an arrow button onto a column. Click an arrow, then drag its round ends to other columns.'));
  } else if (chart.type === 'football') {
    out.push(h('div', { class: 'buttons' }, h('button', { onclick: free({ type: 'valueline', value: '50', label: 'Target {value}' }) }, 'Value line')));
  }
  out.push(h('h3', {}, 'Anywhere'), h('div', { class: 'buttons' },
    h('button', { onclick: free({ type: 'text', text: 'Text', x: 0.4, y: 0.05, box: true }) }, 'Text box'),
    h('button', { onclick: free({ type: 'arrow', x1: 0.4, y1: 0.25, x2: 0.55, y2: 0.15 }) }, 'Arrow'),
    h('button', { onclick: free({ type: 'harvey', x: 0.05, y: 0.08, fraction: 0.5, r: 11 }) }, 'Harvey ball'),
    h('button', { onclick: free({ type: 'checkbox', x: 0.1, y: 0.08, state: 'check', r: 9 }) }, 'Checkbox')));
  const list = chart.options.annotations || [];
  if (list.length) out.push(h('h3', {}, 'On this chart'), ...list.map((a) => annotationCard(chart, a)));
  return out;
}

function elementPanel() {
  const chart = currentChart();
  const item = state.selection[0];
  if (!chart || !item || item.kind === 'annotation') {
    return [h('p', { class: 'hint' }, 'Click a segment, point, label or legend entry on the chart. Shift-click to select several. Right-click for more actions. Drag labels to move them.')];
  }
  const out = [];
  const points = state.selection.filter((s) => s.kind === 'segment' && s.chart === chart.id);
  const xy = ['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type);
  const data = categoryData(chart.sheet, { widthRow: chart.type === 'mekkoUnit' });
  const pointName = (p) => (xy ? chart.sheet[p.c + 1]?.[0] : [['pie', 'doughnut'].includes(chart.type) ? '' : data.series[p.s]?.name, data.categories[p.c]].filter(Boolean).join(' · '));
  const palette = resolveStyle(state.project.style).colors;
  const swatches = (pick) => h('div', { class: 'swatches' }, palette.map((c) => h('button', { style: `background:${c}`, title: c, 'aria-label': `Colour ${c}`, onclick: () => pick(c) })), h('button', { title: 'Default', onclick: () => pick(undefined) }, '×'));
  if (points.length) {
    const first = chart.options.pointOpts?.[`${points[0].s}:${points[0].c}`] || {};
    const all = (patch, key) => points.forEach((p) => act.setPoint(p.s, p.c, patch, key));
    out.push(h('h3', {}, points.length > 1 ? `${points.length} elements` : pointName(points[0]) || 'Element'));
    out.push(swatches((color) => all({ color })));
    out.push(row('Custom colour', h('input', { type: 'color', value: first.color || palette[0], oninput: (e) => all({ color: e.target.value }, 'color') })));
    if (chart.type !== 'gantt') {
      out.push(row('Hide label', check(first.hideLabel, (v) => all({ hideLabel: v }))));
      out.push(row('Force label', check(first.showLabel, (v) => all({ showLabel: v }))));
      out.push(row('Label text', text(first.text, (v) => act.setPoint(points[0].s, points[0].c, { text: v }, 'text'), { placeholder: 'automatic' })));
    }
    if (['pie', 'doughnut'].includes(chart.type)) out.push(row('Pull out', check(first.explode, (v) => all({ explode: v }))));
  }
  const s = item.s;
  if (s != null && act.CATEGORY_TYPES.includes(chart.type) && data.series[s]) {
    const so = chart.options.seriesOpts?.[data.series[s].name] || {};
    out.push(h('h3', {}, `Series: ${data.series[s].name}`));
    out.push(swatches((color) => act.setSeries(s, { color })));
    out.push(row('Series colour', h('input', { type: 'color', value: so.color || palette[s % palette.length], oninput: (e) => act.setSeries(s, { color: e.target.value }, 'color') })));
    if (['stacked', 'clustered', 'combo'].includes(chart.type)) {
      out.push(row('Draw as', choose(so.type || 'column', [['column', 'Column'], ['line', 'Line']], (v) => act.setSeries(s, { type: v }))));
    }
    if (so.type === 'line' || chart.type === 'line') {
      if (chart.type !== 'line') out.push(row('Axis', choose(so.axis || 1, [[1, 'Primary'], [2, 'Secondary']], (v) => act.setSeries(s, { axis: Number(v) === 2 ? 2 : undefined }))));
      out.push(row('Marker', choose(so.marker || 'circle', [['circle', 'Circle'], ['square', 'Square'], ['diamond', 'Diamond'], ['triangle', 'Triangle'], ['none', 'None']], (v) => act.setSeries(s, { marker: v }))));
      out.push(row('Line width', number(so.width ?? 2, (v) => act.setSeries(s, { width: v }, 'width'), { min: 0.5, max: 8, step: 0.5 })));
      out.push(row('Dashed', check(so.dashed, (v) => act.setSeries(s, { dashed: v || undefined }))));
      out.push(row('Smooth', check(so.smooth, (v) => act.setSeries(s, { smooth: v }))));
      out.push(row('Hide line', check(so.noLine, (v) => act.setSeries(s, { noLine: v || undefined }))));
    }
    out.push(row('Hide labels', check(so.hideLabels, (v) => act.setSeries(s, { hideLabels: v || undefined }))));
    out.push(row('CAGR in label', check(so.cagr, (v) => act.setSeries(s, { cagr: v || undefined }))));
  }
  if (item.kind === 'connector') {
    out.push(h('h3', {}, 'Waterfall connector'));
    out.push(row('Starts from', choose(chart.options.waterfall?.from?.[item.c] ?? item.c - 1,
      data.categories.slice(0, item.c).map((name, i) => [i, name || `Column ${i + 1}`]), (v) => act.connectFrom(item.c, Number(v)))));
    out.push(h('p', { class: 'hint' }, 'Or drag the round handle onto an earlier column.'));
    out.push(h('div', { class: 'buttons' }, h('button', { onclick: () => { act.toggleBreak(item.c); select([]); } }, 'Remove connector')));
  }
  if (item.c != null && chart.type === 'waterfall') {
    out.push(h('h3', {}, 'Waterfall column'), h('div', { class: 'buttons' },
      h('button', { onclick: () => act.toggleTotal(item.c) }, 'Toggle total'),
      h('button', { onclick: () => act.toggleBreak(item.c) }, 'Toggle connector before')));
  }
  if (!out.length) out.push(h('p', { class: 'hint' }, 'Nothing to format for this element. Click a segment or a legend entry.'));
  return out;
}

function stylePanel() {
  const style = resolveStyle(state.project.style);
  const set = (patch, key) => mutate((p) => { p.style = { ...p.style, ...patch }; }, { key: key && `style:${key}` });
  return [
    h('h3', {}, 'Colour scheme'),
    row('Palette', choose(state.project.style.colors ? 'custom' : state.project.style.palette, [...Object.keys(PALETTES).map((p) => [p, p]), ['custom', 'Custom']], (v) => set(v === 'custom' ? { colors: [...style.colors] } : { palette: v, colors: null }))),
    h('div', { class: 'swatches' }, style.colors.map((c, i) => h('input', {
      type: 'color', value: c.toLowerCase(), 'aria-label': `Series colour ${i + 1}`,
      oninput: (e) => { const colors = [...resolveStyle(state.project.style).colors]; colors[i] = e.target.value.toUpperCase(); set({ colors }, `c${i}`); },
    }))),
    h('h3', {}, 'Type'),
    row('Font', choose(style.font, ['Arial', 'Calibri', 'Helvetica', 'Georgia', 'Segoe UI', 'Verdana', 'Times New Roman'].map((f) => [f, f]), (v) => set({ font: v }))),
    row('Label size', number(style.fontSize, (v) => v >= 6 && v <= 28 && set({ fontSize: v }, 'size'), { min: 6, max: 28, step: 1 })),
    row('Title size', number(style.titleSize ?? 22, (v) => v >= 10 && v <= 48 && set({ titleSize: v }, 'title'), { min: 10, max: 48 })),
    h('h3', {}, 'Colours'),
    ...[['Text', 'textColor'], ['Lines', 'lineColor'], ['Gridlines', 'gridColor'], ['Increase', 'positive'], ['Decrease', 'negative'], ['Totals', 'total'], ['Background', 'background']]
      .map(([label, key]) => row(label, h('input', { type: 'color', value: String(style[key]).toLowerCase(), oninput: (e) => set({ [key]: e.target.value.toUpperCase() }, key) }))),
    h('h3', {}, 'Style file'),
    h('div', { class: 'buttons' },
      h('button', { 'data-action': 'saveStyle' }, 'Save style…'),
      h('button', { 'data-action': 'loadStyle' }, 'Load style…')),
  ];
}

const PANELS = { chart: chartPanel, annotate: annotatePanel, element: elementPanel, style: stylePanel };
let shown = '';

export function renderInspector({ force = false } = {}) {
  const panel = $('#panel');
  // rebuilding while the user types would steal focus, so wait until they leave the field
  const typing = panel.contains(document.activeElement) && document.activeElement.matches('input[type=text], input[type=number], input[type=color], textarea');
  const view = `${state.tab}:${state.slide}:${currentChart()?.id}:${JSON.stringify(state.selection)}`;
  if (typing && !force && view === shown) return;
  const scroll = view.split(':')[0] === shown.split(':')[0] ? panel.scrollTop : 0;
  shown = view;
  panel.replaceChildren(...PANELS[state.tab]());
  panel.scrollTop = scroll;
  document.querySelectorAll('#tabs button').forEach((b) => b.classList.toggle('active', b.dataset.tab === state.tab));
}

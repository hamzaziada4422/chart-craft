// Spreadsheet-style editor for the selected chart's data.

import { normalizeSheet, parseDelimited, toDelimited, transposeSheet, categoryData } from '../core/data.js';
import { state, currentChart } from './state.js';
import { editChart } from './actions.js';
import { $, h, status } from './dom.js';

const HINTS = {
  waterfall: 'Type "e" in a cell to calculate a total. Negative values step down.',
  percent: 'Optional "100%=" row sets the value that equals 100%.',
  area100: 'Optional "100%=" row sets the value that equals 100%.',
  mekko: 'Columns are categories, rows are segments. Widths follow column totals.',
  mekkoUnit: 'The "Width" row sets each column width.',
  scatter: 'One point per row: Label, X, Y, Size, Group.',
  bubble: 'One bubble per row: Label, X, Y, Size, Group.',
  gantt: 'Type: task, milestone or group. Dates as YYYY-MM-DD.',
  radar: 'Columns are spokes, rows are series (at least three columns).',
  sunburst: 'One row per leaf: level names from the centre outwards, then the value.',
  football: 'First row = low, second = high, further rows = markers.',
  butterfly: 'First row grows left, second row grows right.',
  pie: 'One row of values; each column is a slice.',
  doughnut: 'One row of values; each column is a slice.',
  line: 'Dates as column names are spaced by time. Blank cells are interpolated.',
  combo: 'Right-click a series on the chart to switch between column and line.',
};

let signature = '';
let anchor = null; // range selection start
let focus = null;

const columnName = (i) => (i >= 26 ? columnName(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + (i % 26));

/** The visible grid always has one spare row and column for new entries. */
function view(chart) {
  const sheet = normalizeSheet(chart.sheet);
  return { sheet, rows: sheet.length + 1, cols: sheet[0].length + 1 };
}

function setCells(updates, key) {
  editChart((chart) => {
    const sheet = normalizeSheet(chart.sheet);
    for (const [r, c, value] of updates) {
      while (sheet.length <= r) sheet.push(Array(sheet[0].length).fill(''));
      while (sheet[0].length <= c) sheet.forEach((row) => row.push(''));
      sheet[r][c] = value;
    }
    chart.sheet = sheet;
  }, key);
}

const inputAt = (r, c) => $(`#grid input[data-r="${r}"][data-c="${c}"]`);

function markRange() {
  document.querySelectorAll('#grid td.range').forEach((td) => td.classList.remove('range'));
  if (!anchor || !focus || (anchor.r === focus.r && anchor.c === focus.c)) return;
  for (let r = Math.min(anchor.r, focus.r); r <= Math.max(anchor.r, focus.r); r++) {
    for (let c = Math.min(anchor.c, focus.c); c <= Math.max(anchor.c, focus.c); c++) inputAt(r, c)?.parentElement.classList.add('range');
  }
}

const rangeBounds = () => {
  if (!anchor || !focus) return null;
  return {
    r0: Math.min(anchor.r, focus.r), r1: Math.max(anchor.r, focus.r),
    c0: Math.min(anchor.c, focus.c), c1: Math.max(anchor.c, focus.c),
  };
};

const isRange = () => { const b = rangeBounds(); return b && (b.r0 !== b.r1 || b.c0 !== b.c1); };

function build(chart) {
  const { sheet, rows, cols } = view(chart);
  const head = h('tr', {}, h('th', { class: 'rowh' }), Array.from({ length: cols }, (_, c) => h('th', {}, columnName(c))));
  const body = Array.from({ length: rows }, (_, r) => h('tr', {},
    h('th', { class: 'rowh' }, String(r + 1)),
    Array.from({ length: cols }, (_, c) => h('td', {}, h('input', {
      'data-r': r, 'data-c': c, value: sheet[r]?.[c] ?? '', spellcheck: 'false', autocomplete: 'off', 'aria-label': `${columnName(c)}${r + 1}`,
    })))));
  $('#grid').replaceChildren(h('table', {}, h('thead', {}, head), h('tbody', {}, body)));
}

export function renderSheet() {
  const chart = currentChart();
  $('#sheet-hint').textContent = chart ? HINTS[chart.type] || 'Paste straight from Excel into any cell.' : '';
  if (!chart) {
    $('#grid').replaceChildren(h('p', { class: 'hint' }, 'This slide has no chart. Use “＋ Chart on slide”.'));
    signature = '';
    return;
  }
  const { sheet, rows, cols } = view(chart);
  const next = `${chart.id}:${rows}x${cols}`;
  if (next !== signature) {
    const active = document.activeElement?.closest?.('#grid') ? { ...document.activeElement.dataset } : null;
    build(chart);
    signature = next;
    anchor = focus = null;
    if (active) inputAt(active.r, active.c)?.focus();
  } else {
    for (const input of $('#grid').querySelectorAll('input')) {
      const value = sheet[input.dataset.r]?.[input.dataset.c] ?? '';
      if (input.value !== value) input.value = value;
    }
  }
  markPicked();
}

/** Highlight the cells behind the selected chart elements. */
function markPicked() {
  document.querySelectorAll('#grid td.picked').forEach((td) => td.classList.remove('picked'));
  const chart = currentChart();
  for (const item of state.selection) {
    if (item.chart !== chart?.id) continue;
    for (const [r, c] of cellsFor(chart, item)) inputAt(r, c)?.parentElement.classList.add('picked');
  }
}

function cellsFor(chart, item) {
  if (['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type)) return item.c != null ? [[item.c + 1, 0]] : [];
  const sheet = normalizeSheet(chart.sheet);
  const seriesRows = sheet.map((row, r) => ({ r, name: row[0].trim() })).slice(1)
    .filter(({ r, name }) => !/^100\s*%\s*=?$/.test(name) && !(chart.type === 'mekkoUnit' && /^width$/i.test(name)) && sheet[r].some((v) => v.trim()));
  if (item.kind === 'segment') return seriesRows[item.s] ? [[seriesRows[item.s].r, item.c + 1]] : [];
  if (item.kind === 'category') return [[0, item.c + 1]];
  if (item.kind === 'series') return seriesRows[item.s] ? [[seriesRows[item.s].r, 0]] : [];
  return [];
}

function move(r, c) {
  const el = inputAt(r, c);
  if (el) { el.focus(); el.select(); el.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }
}

function paste(text, r, c) {
  const clean = text.replace(/\r?\n$/, '');
  // one line without a tab is one value ("1,234", "Smith, John"): let it be typed into the cell
  if (!clean.includes('\t') && !/[\r\n]/.test(clean)) return false;
  // Excel copies tabs. A comma or semicolon only counts as a delimiter for a real CSV table:
  // at least three columns, quotes respected, and not a column of numbers like 1,234
  const sniff = (d) => {
    const rows = parseDelimited(clean, d);
    const width = rows[0]?.length || 0;
    if (rows.length < 2 || width < 3 || rows.some((r) => r.length !== width)) return false;
    return !rows.every((r) => r.slice(1).every((v) => /^\d{3}$/.test(v)));
  };
  const delimiter = clean.includes('\t') ? '\t' : [',', ';'].find(sniff) || '\t';
  const grid = parseDelimited(clean, delimiter);
  if (grid.length === 1 && grid[0].length === 1) return false;
  setCells(grid.flatMap((row, i) => row.map((v, j) => [r + i, c + j, v])));
  status(`Pasted ${grid.length} × ${Math.max(...grid.map((g) => g.length))} cells`);
  return true;
}

export function sheetCommand(command) {
  const chart = currentChart();
  if (!chart) return;
  const at = focus || null;
  const sheetNow = normalizeSheet(chart.sheet);
  if (command === 'transpose' && ['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type)) return status('This chart type needs its columns as they are, so rows and columns cannot be swapped.');
  if (command === 'deleteRow' && (!at || at.r < 1 || at.r >= sheetNow.length)) return status('Click a cell in the row you want to delete first.');
  if (command === 'deleteColumn' && (!at || at.c < 1 || at.c >= sheetNow[0].length)) return status('Click a cell in the column you want to delete first.');
  if ((command === 'deleteRow' && sheetNow.length <= 2) || (command === 'deleteColumn' && sheetNow[0].length <= 2)) return status('A chart needs at least one row and one column of data.');
  editChart((c) => {
    let sheet = normalizeSheet(c.sheet);
    const r = at ? Math.min(at.r + 1, sheet.length) : sheet.length;
    const col = at ? Math.min(at.c + 1, sheet[0].length) : sheet[0].length;
    if (command === 'addRow') {
      const index = Math.max(1, r);
      sheet.splice(index, 0, Array(sheet[0].length).fill(''));
      remapReferences(c, 'series', seriesIndexAt(c, index), +1);
    }
    if (command === 'addColumn') {
      const index = Math.max(1, col);
      sheet.forEach((row) => row.splice(index, 0, ''));
      remapReferences(c, 'category', index - 1, +1);
    }
    if (command === 'deleteRow') {
      const seriesIndex = seriesIndexAt(c, at.r);
      sheet.splice(at.r, 1);
      remapReferences(c, 'series', seriesIndex, -1);
    }
    if (command === 'deleteColumn') {
      sheet.forEach((row) => row.splice(at.c, 1));
      remapReferences(c, 'category', at.c - 1, -1);
    }
    if (command === 'transpose') {
      sheet = transposeSheet(sheet);
      c.options = { ...c.options, pointOpts: undefined, labelOffsets: undefined, categoryGaps: undefined, annotations: c.options.annotations?.filter((a) => ['text', 'arrow', 'harvey', 'checkbox', 'image', 'valueline'].includes(a.type)) };
    }
    c.sheet = sheet;
  });
}

/** Which series a sheet row is (Width, 100% and blank rows are not series); for a new row, the series after it. */
function seriesIndexAt(chart, row) {
  if (['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type)) return row - 1;
  const data = categoryData(chart.sheet, { widthRow: chart.type === 'mekkoUnit' });
  const exact = data.series.find((s) => s.row === row);
  if (exact) return exact.index;
  // the Width and 100%= rows are not series: nothing moves when they change
  const label = String(chart.sheet?.[row]?.[0] ?? '');
  if (label && (/^width$/i.test(label) || /^100%\s*=/.test(label))) return null;
  return data.series.find((s) => s.row > row)?.index ?? data.series.length;
}

/**
 * Keep annotations and per-point overrides attached to the right data after a row or
 * column is inserted (delta +1) or removed (delta -1) at `index`.
 */
export function remapReferences(chart, axis, index, delta) {
  if (index == null) return;
  const o = chart.options;
  if (['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type)) {
    // only removing a row invalidates point overrides; adding one leaves the others in place
    if (axis === 'series' && delta < 0) { delete o.pointOpts; delete o.labelOffsets; }
    return;
  }
  // new position of an index, or null when its row/column was removed
  const next = (i) => {
    if (i == null) return i;
    if (delta < 0) return i === index ? null : i > index ? i - 1 : i;
    return i >= index ? i + 1 : i;
  };
  const field = axis === 'category' ? 'cat' : 'series';
  o.annotations = (o.annotations || []).filter((a) => {
    if (a.type === 'cagr') {
      if (axis === 'category') {
        const from = next(a.from);
        const to = next(a.to);
        if (from == null || to == null) return false;
        a.from = from;
        a.to = to;
      } else if (a.series != null) {
        const series = next(a.series);
        if (series == null) return false;
        a.series = series;
      }
    }
    if (a.type === 'diff') {
      for (const end of [a.from, a.to]) {
        if (end?.[field] == null) continue;
        const moved = next(end[field]);
        if (moved == null) return false;
        end[field] = moved;
      }
    }
    return true;
  });
  // overrides keyed "series:category" (pointOpts), "seg:series:category", "total:category",
  // "series:series" (label offsets) or by category alone (categoryGaps)
  const rekey = (map) => {
    if (!map) return map;
    const out = {};
    for (const [key, value] of Object.entries(map)) {
      const parts = key.split(':');
      const num = (i) => (/^\d+$/.test(parts[i] ?? '') ? Number(parts[i]) : null);
      let dropped = false;
      const apply = (i) => {
        const moved = next(num(i));
        if (moved == null) dropped = true;
        else parts[i] = String(moved);
      };
      if (parts[0] === 'seg' || (parts.length === 2 && parts[0] !== 'total' && parts[0] !== 'series' && num(0) != null)) {
        const offset = parts[0] === 'seg' ? 1 : 0;
        apply(axis === 'series' ? offset : offset + 1);
      } else if (parts[0] === 'total' && axis === 'category') apply(1);
      else if (parts[0] === 'series' && axis === 'series') apply(1);
      else if (parts.length === 1 && axis === 'category' && num(0) != null) apply(0);
      if (!dropped) out[parts.join(':')] = value;
    }
    return out;
  };
  if (o.pointOpts) o.pointOpts = rekey(o.pointOpts);
  if (o.labelOffsets) o.labelOffsets = rekey(o.labelOffsets);
  if (o.categoryGaps && axis === 'category') o.categoryGaps = rekey(o.categoryGaps);
  if (o.waterfall?.breaks && axis === 'category') o.waterfall.breaks = o.waterfall.breaks.map(next).filter((b) => b != null);
  if (o.waterfall?.from && axis === 'category') {
    o.waterfall.from = Object.fromEntries(Object.entries(o.waterfall.from)
      .map(([to, source]) => [next(Number(to)), next(source)])
      .filter(([to, source]) => to != null && source != null));
  }
}

export function initSheet() {
  const grid = $('#grid');
  grid.addEventListener('input', (e) => {
    const { r, c } = e.target.dataset;
    setCells([[Number(r), Number(c), e.target.value]], `cell:${r}:${c}`);
  });
  grid.addEventListener('focusin', (e) => {
    if (!e.target.dataset?.r) return;
    focus = { r: Number(e.target.dataset.r), c: Number(e.target.dataset.c) };
    if (!grid.dataset.extending) anchor = focus;
    markRange();
  });
  grid.addEventListener('pointerdown', (e) => {
    if (e.shiftKey && e.target.dataset?.r) {
      grid.dataset.extending = '1';
      setTimeout(() => { delete grid.dataset.extending; markRange(); }, 0);
    }
  });
  grid.addEventListener('keydown', (e) => {
    const el = e.target;
    if (!el.dataset?.r) return;
    const r = Number(el.dataset.r);
    const c = Number(el.dataset.c);
    const whole = el.selectionStart === 0 && el.selectionEnd === el.value.length;
    if (e.key === 'Enter') { e.preventDefault(); move(r + (e.shiftKey ? -1 : 1), c); }
    else if (e.key === 'ArrowDown') { e.preventDefault(); move(r + 1, c); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); move(r - 1, c); }
    else if (e.key === 'ArrowLeft' && (whole || el.selectionEnd === 0)) { e.preventDefault(); move(r, c - 1); }
    else if (e.key === 'ArrowRight' && (whole || el.selectionStart === el.value.length)) { e.preventDefault(); move(r, c + 1); }
    else if ((e.key === 'Delete' || e.key === 'Backspace') && isRange()) {
      e.preventDefault();
      const b = rangeBounds();
      const updates = [];
      for (let i = b.r0; i <= b.r1; i++) for (let j = b.c0; j <= b.c1; j++) updates.push([i, j, '']);
      setCells(updates);
    }
  });
  grid.addEventListener('paste', (e) => {
    const el = e.target;
    if (!el.dataset?.r) return;
    if (paste(e.clipboardData.getData('text/plain'), Number(el.dataset.r), Number(el.dataset.c))) e.preventDefault();
  });
  grid.addEventListener('copy', (e) => {
    if (!isRange()) return;
    const sheet = normalizeSheet(currentChart().sheet);
    const b = rangeBounds();
    const part = [];
    for (let i = b.r0; i <= b.r1; i++) part.push(Array.from({ length: b.c1 - b.c0 + 1 }, (_, k) => sheet[i]?.[b.c0 + k] ?? ''));
    e.clipboardData.setData('text/plain', toDelimited(part));
    e.preventDefault();
  });
  document.addEventListener('focus-cell', (e) => {
    const chart = currentChart();
    const cell = chart && cellsFor(chart, e.detail)[0];
    if (cell) move(...cell);
  });

  const splitter = $('#splitter');
  splitter.addEventListener('pointerdown', (e) => {
    const sheet = $('#datasheet');
    const startY = e.clientY;
    const startH = sheet.offsetHeight;
    const moveSplit = (ev) => { sheet.style.height = `${Math.max(80, Math.min(window.innerHeight - 260, startH + startY - ev.clientY))}px`; };
    window.addEventListener('pointermove', moveSplit);
    window.addEventListener('pointerup', () => window.removeEventListener('pointermove', moveSplit), { once: true });
  });
}

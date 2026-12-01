// Convert the native charts inside .pptx / .potx files into editable Chart Craft
// charts, using the values and colours cached in each chart part.

import { readZip } from '../zip.js';
import { parseXml, child, children, descendants, find, val } from './xml.js';
import { uid } from '../project.js';

const KINDS = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart', 'scatterChart', 'bubbleChart', 'radarChart'];

const resolve = (from, target) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.') parts.push(p);
  }
  return parts.join('/');
};

function makeReader(zip) {
  const cache = new Map();
  const decoder = new TextDecoder();
  const xml = async (name) => {
    if (!cache.has(name)) cache.set(name, zip.has(name) ? parseXml(decoder.decode(await zip.get(name)())) : null);
    return cache.get(name);
  };
  const rels = async (part) => {
    const at = part.lastIndexOf('/');
    const doc = await xml(`${part.slice(0, at)}/_rels/${part.slice(at + 1)}.rels`);
    return new Map(children(child(doc, 'Relationships'), 'Relationship')
      .filter((r) => r.attrs.TargetMode !== 'External')
      .map((r) => [r.attrs.Id, { type: r.attrs.Type.split('/').pop(), target: resolve(part, r.attrs.Target) }]));
  };
  const related = async (part, type) => [...(await rels(part)).values()].find((r) => r.type === type)?.target;
  return { xml, rels, related };
}

// ---- colours ----------------------------------------------------------------

const hexToRgb = (h) => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
const rgbToHex = (rgb) => `#${rgb.map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('').toUpperCase()}`;

function rgbToHsl([r, g, b]) {
  const [x, y, z] = [r / 255, g / 255, b / 255];
  const max = Math.max(x, y, z);
  const min = Math.min(x, y, z);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === x ? (y - z) / d + (y < z ? 6 : 0) : max === y ? (z - x) / d + 2 : (x - y) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb([h, s, l]) {
  if (!s) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (t) => {
    const u = (t + 1) % 1;
    if (u < 1 / 6) return p + (q - p) * 6 * u;
    if (u < 1 / 2) return q;
    if (u < 2 / 3) return p + (q - p) * (2 / 3 - u) * 6;
    return p;
  };
  return [channel(h + 1 / 3) * 255, channel(h) * 255, channel(h - 1 / 3) * 255];
}

const DEFAULT_THEME = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47' };

function readTheme(doc) {
  const scheme = find(doc, 'clrScheme');
  const colors = { ...DEFAULT_THEME };
  for (const entry of scheme?.children || []) {
    const c = entry.children[0];
    const v = c?.name === 'sysClr' ? c.attrs.lastClr : c?.attrs.val;
    if (v) colors[entry.name] = v;
  }
  return colors;
}

/** Colour of a fill element: "#RRGGBB", "none", or null when unspecified. */
function fillColor(node, theme) {
  if (!node) return null;
  if (child(node, 'noFill')) return 'none';
  const solid = child(node, 'solidFill') || find(child(node, 'gradFill'), 'gs');
  const c = solid?.children[0];
  if (!c) return null;
  let hex = null;
  if (c.name === 'srgbClr') hex = c.attrs.val;
  else if (c.name === 'sysClr') hex = c.attrs.lastClr;
  else if (c.name === 'schemeClr') {
    const alias = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }[c.attrs.val] || c.attrs.val;
    hex = theme[alias];
  } else if (c.name === 'prstClr') hex = { black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', green: '008000', gray: '808080' }[c.attrs.val];
  if (!/^[0-9a-f]{6}$/i.test(hex || '')) return null;
  const amount = (name) => (child(c, name) ? Number(child(c, name).attrs.val) / 100000 : null);
  if (amount('alpha') === 0) return 'none';
  let rgb = hexToRgb(hex);
  const mod = amount('lumMod');
  const off = amount('lumOff');
  if (mod != null || off != null) {
    const hsl = rgbToHsl(rgb);
    hsl[2] = Math.max(0, Math.min(1, hsl[2] * (mod ?? 1) + (off ?? 0)));
    rgb = hslToRgb(hsl);
  }
  const tint = amount('tint');
  if (tint != null) rgb = rgb.map((v) => v * tint + 255 * (1 - tint));
  const shade = amount('shade');
  if (shade != null) rgb = rgb.map((v) => v * shade);
  return rgbToHex(rgb);
}

// ---- chart parsing ------------------------------------------------------------

/** Values of a c:cat / c:val / c:tx reference, indexed by point. */
function points(ref) {
  if (!ref) return [];
  const cache = find(ref, 'strCache') || find(ref, 'numCache') || find(ref, 'strLit') || find(ref, 'numLit') || find(ref, 'multiLvlStrCache');
  if (!cache) {
    const v = child(ref, 'v');
    return v ? [v.text] : [];
  }
  const level = child(cache, 'lvl') || cache;
  const count = Math.min(2000, Number(val(cache, 'ptCount') || 0));
  const out = Array(count).fill('');
  for (const pt of children(level, 'pt')) {
    const i = Number(pt.attrs.idx);
    if (i >= 0 && i < 2000) out[i] = child(pt, 'v')?.text ?? '';
  }
  for (let i = 0; i < out.length; i++) out[i] ??= '';
  return out;
}

const formatCode = (ref) => find(ref, 'formatCode')?.text || '';

const clean = (v) => {
  const n = Number(v);
  return v !== '' && Number.isFinite(n) ? String(Number(n.toPrecision(10))) : '';
};

const excelDate = (v) => new Date(Date.UTC(1899, 11, 30) + Math.floor(Number(v)) * 86400000).toISOString().slice(0, 10);

function categoryLabels(ref) {
  const raw = points(ref);
  const code = formatCode(ref);
  if (find(ref, 'numCache') && /[yd]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]|General/g, ''))) return raw.map((v) => (v === '' ? '' : excelDate(v)));
  return raw.map((v) => String(v).replace(/\s+/g, ' ').trim());
}

function uniqueNames(names) {
  const seen = new Map();
  return names.map((name, i) => {
    const base = name || `Series ${i + 1}`;
    const n = (seen.get(base) || 0) + 1;
    seen.set(base, n);
    return n > 1 ? `${base} (${n})` : base;
  });
}

function readSeries(group, theme) {
  return children(group.node, 'ser').map((ser) => {
    const spPr = child(ser, 'spPr');
    const lineColor = fillColor(child(spPr, 'ln'), theme);
    const markerColor = fillColor(child(ser, 'marker', 'spPr'), theme);
    const own = fillColor(spPr, theme);
    const dPts = new Map(children(ser, 'dPt').map((d) => [Number(val(d, 'idx')), fillColor(child(d, 'spPr'), theme)]));
    const labels = child(ser, 'dLbls') || child(group.node, 'dLbls');
    return {
      index: Number(val(ser, 'idx') || 0),
      order: Number(val(ser, 'order') || 0),
      name: points(child(ser, 'tx')).join(' ').trim(),
      cat: child(ser, 'cat') || child(ser, 'xVal'),
      val: child(ser, 'val') || child(ser, 'yVal'),
      size: child(ser, 'bubbleSize'),
      fill: own, lineColor, markerColor, dPts,
      smooth: val(ser, 'smooth') === '1',
      noMarker: val(ser, 'marker', 'symbol') === 'none',
      hasLabels: Boolean(labels) && ['showVal', 'showPercent', 'showCatName'].some((k) => val(labels, k) === '1' || descendants(labels, k).some((n) => n.attrs.val === '1')),
      noLine: Boolean(child(spPr, 'ln', 'noFill')),
      group,
    };
  }).sort((a, b) => a.order - b.order);
}

const accent = (theme, i) => {
  const base = theme[`accent${(i % 6) + 1}`];
  if (i < 6) return `#${base}`;
  const hsl = rgbToHsl(hexToRgb(base));
  hsl[2] = Math.max(0.15, Math.min(0.85, hsl[2] + (Math.floor(i / 6) % 2 ? -0.2 : 0.2)));
  return rgbToHex(hslToRgb(hsl));
};

function numberOptions(series) {
  const code = formatCode(series[0]?.val);
  const decimals = /[0#]\.(0+)/.exec(code)?.[1].length;
  const percent = code.includes('%');
  const format = {};
  if (percent) Object.assign(format, { suffix: '%' });
  if (decimals != null) format.decimals = Math.min(3, decimals);
  else if (code && code !== 'General' && /[0#]/.test(code)) format.decimals = 0;
  const currency = /[$€£]/.exec(code.replace(/\[\$-[^\]]*\]/g, ''))?.[0];
  if (currency) format.prefix = currency;
  return { format, factor: percent ? 100 : 1 };
}

export function convertChart(doc, theme) {
  const chart = find(doc, 'chart');
  const plot = child(chart, 'plotArea');
  const groups = (plot?.children || []).filter((c) => KINDS.includes(c.name)).map((node) => ({
    node, kind: node.name.replace('3D', ''), axes: children(node, 'axId').map((a) => a.attrs.val),
  }));
  if (!groups.length) return null;
  const bars = groups.find((g) => g.kind === 'barChart');
  const main = bars || groups[0];
  const all = groups.flatMap((g) => readSeries(g, theme));
  if (!all.length) return null;
  const mainSeries = all.filter((s) => s.group === main);
  const options = { annotations: [] };
  const legendPos = val(chart, 'legend', 'legendPos');
  options.legend = legendPos ? { r: 'right', t: 'top', b: 'bottom', l: 'right', tr: 'right' }[legendPos] || 'right' : 'none';
  const axes = new Map((plot.children || []).filter((c) => /Ax$/.test(c.name)).map((a) => [val(a, 'axId'), a]));
  const valueAxis = main.axes.map((id) => axes.get(id)).find((a) => a?.name === 'valAx');
  const categoryAxis = main.axes.map((id) => axes.get(id)).find((a) => a && a.name !== 'valAx');
  const { format, factor } = numberOptions(mainSeries);
  if (Object.keys(format).length) options.numberFormat = format;
  options.showLabels = all.some((s) => s.hasLabels);
  if (valueAxis) {
    options.axis = { show: val(valueAxis, 'delete') !== '1' };
    const min = val(valueAxis, 'scaling', 'min');
    const max = val(valueAxis, 'scaling', 'max');
    if (min != null) options.axis.min = clean(Number(min) * factor);
    if (max != null) options.axis.max = clean(Number(max) * factor);
    options.gridlines = Boolean(child(valueAxis, 'majorGridlines'));
  }
  const titleNode = child(chart, 'title');
  const title = descendants(titleNode, 't').map((t) => t.text).join('').trim();
  const scaled = (ref, f = factor) => points(ref).map((v) => (v === '' ? '' : clean(Number(v) * f)));
  const kind = main.kind;

  if (kind === 'scatterChart' || kind === 'bubbleChart') {
    const type = kind === 'bubbleChart' ? 'bubble' : 'scatter';
    const names = uniqueNames(all.map((s) => s.name));
    const sheet = [['Label', 'X', 'Y', 'Size', 'Group']];
    options.pointOpts = {};
    all.forEach((s, si) => {
      const xs = points(s.cat);
      const ys = points(s.val);
      const sizes = points(s.size);
      const numericX = xs.length && xs.every((x) => x === '' || Number.isFinite(Number(x)));
      ys.forEach((y, i) => {
        if (y === '') return;
        const color = s.dPts.get(i) || s.markerColor || s.fill || s.lineColor || accent(theme, s.index);
        if (color !== 'none') options.pointOpts[`0:${sheet.length - 1}`] = { color };
        sheet.push(['', numericX ? clean(xs[i]) : String(i + 1), clean(y), clean(sizes[i] ?? ''), all.length > 1 ? names[si] : '']);
      });
    });
    if (sheet.length < 2) return null;
    options.showLabels = false;
    const style = val(main.node, 'scatterStyle');
    if (type === 'scatter' && style && style !== 'marker' && all.some((s) => !s.noLine)) options.connect = true;
    if (options.connect && all.every((s) => s.noMarker)) options.markers = false;
    delete options.axis?.min;
    delete options.axis?.max;
    return { type, orientation: 'v', sheet, options, title };
  }

  const longest = all.reduce((a, s) => Math.max(a, points(s.val).length), 0);
  if (!longest) return null;
  const labelled = all.map((s) => categoryLabels(s.cat)).sort((a, b) => b.length - a.length)[0] || [];
  let categories = Array.from({ length: longest }, (_, i) => labelled[i] || String(i + 1));
  const names = uniqueNames(all.map((s) => s.name));
  let rows = all.map((s, si) => {
    const values = scaled(s.val);
    return { s, name: names[si], values: categories.map((_, i) => values[i] ?? '') };
  });
  options.seriesOpts = {};
  options.pointOpts = {};

  let type;
  let orientation = 'v';
  const grouping = val(main.node, 'grouping');
  if (kind === 'barChart') {
    type = grouping === 'stacked' ? 'stacked' : grouping === 'percentStacked' ? 'percent' : rows.filter((r) => r.s.group === main).length > 1 ? 'clustered' : 'stacked';
    if (val(main.node, 'barDir') === 'bar') orientation = 'h';
    const gap = val(main.node, 'gapWidth');
    if (gap != null) options.gap = Number(gap);
    if (groups.some((g) => g.kind === 'lineChart') && type === 'stacked') type = 'combo';
  } else if (kind === 'lineChart') type = 'line';
  else if (kind === 'areaChart') {
    type = grouping === 'percentStacked' ? 'area100' : 'area';
    if (grouping !== 'stacked' && grouping !== 'percentStacked' && rows.length > 1) options.overlap = true;
  } else if (kind === 'radarChart') {
    type = 'radar';
    options.filled = val(main.node, 'radarStyle') === 'filled';
    options.markers = val(main.node, 'radarStyle') === 'marker';
  } else if (kind === 'doughnutChart') {
    type = 'doughnut';
    const hole = Number(val(main.node, 'holeSize') || 50);
    options.hole = Math.max(0.1, Math.min(0.9, hole / 100));
  } else type = 'pie';

  if (type === 'pie' || type === 'doughnut') {
    if (type === 'pie') rows = rows.slice(0, 1);
    const angle = Number(val(main.node, 'firstSliceAng') || 0);
    if (angle) options.startAngle = angle;
    rows.forEach((r, ri) => {
      categories.forEach((_, i) => {
        const color = r.s.dPts.get(i) ?? r.s.fill ?? (val(main.node, 'varyColors') === '0' ? accent(theme, r.s.index) : accent(theme, i));
        if (color) options.pointOpts[`${ri}:${i}`] = { color };
      });
    });
    options.showTotals = false;
    delete options.seriesOpts;
    delete options.axis;
  } else {
    if (orientation === 'h' && val(categoryAxis, 'scaling', 'orientation') !== 'maxMin') {
      // PowerPoint lists the first category of a bar chart at the bottom
      categories = [...categories].reverse();
      rows = rows.map((r) => ({ ...r, values: [...r.values].reverse(), flipped: true }));
    }
    const count = categories.length;
    rows.forEach((r, ri) => {
      const isLine = r.s.group.kind === 'lineChart' && type !== 'line';
      const color = isLine || type === 'line' || (type === 'radar' && !options.filled)
        ? (r.s.lineColor && r.s.lineColor !== 'none' ? r.s.lineColor : r.s.markerColor || r.s.fill || accent(theme, r.s.index))
        : r.s.fill || accent(theme, r.s.index);
      const so = { color };
      if (isLine) {
        so.type = 'line';
        const secondary = bars && r.s.group.axes.join() !== bars.axes.join();
        if (secondary) {
          so.axis = 2;
          const axis = r.s.group.axes.map((id) => axes.get(id)).find((a) => a?.name === 'valAx');
          if (axis && val(axis, 'delete') !== '1') options.axis2 = { show: true };
        }
      }
      if (r.s.smooth && (isLine || type === 'line')) so.smooth = true;
      if (r.s.noLine && (isLine || type === 'line')) so.noLine = true;
      if (r.s.noMarker) so.marker = 'none';
      if (!r.s.hasLabels && options.showLabels) so.hideLabels = true;
      options.seriesOpts[r.name] = so;
      for (const [i, c] of r.s.dPts) {
        const at = r.flipped ? count - 1 - i : i;
        if (c && at >= 0 && at < count) options.pointOpts[`${ri}:${at}`] = { color: c };
      }
    });
    if (type === 'combo' && !rows.some((r) => options.seriesOpts[r.name].type === 'line')) type = 'stacked';
    options.showTotals = false;
    if (type === 'line') options.showLineLabels = options.showLabels;
    // charts drawn purely with high-low lines or up/down bars: keep the data visible
    if (type === 'line' && rows.every((r) => r.s.noLine && r.s.noMarker)) {
      for (const r of rows) delete options.seriesOpts[r.name].marker;
      if (rows.length > 1 && (child(main.node, 'hiLowLines') || child(main.node, 'upDownBars'))) {
        options.errorBars = { low: 0, high: rows.length - 1 };
      }
    }
    if (rows.every((r) => options.seriesOpts[r.name].color === 'none')) return null;
  }
  const sheet = [['', ...categories], ...rows.map((r) => [r.name, ...r.values])];
  if (options.pointOpts && !Object.keys(options.pointOpts).length) delete options.pointOpts;
  return { type, orientation, sheet, options, title };
}

/** Office "chartEx" parts: only the sunburst layout is converted. */
function convertSunburst(doc) {
  const series = find(find(doc, 'plotAreaRegion'), 'series');
  if (series?.attrs.layoutId !== 'sunburst') return null;
  const data = find(doc, 'data');
  const cat = children(data, 'strDim')[0];
  const size = children(data, 'numDim')[0];
  if (!cat || !size) return null;
  const read = (lvl) => new Map(children(lvl, 'pt').map((p) => [Number(p.attrs.idx), p.text]));
  const levels = children(cat, 'lvl').reverse().map(read); // stored leaf level first
  const values = read(children(size, 'lvl')[0]);
  const count = Math.min(500, Number(children(cat, 'lvl')[0]?.attrs.ptCount || 0));
  const sheet = [[...levels.map((_, i) => `Level ${i + 1}`), 'Value']];
  for (let i = 0; i < count; i++) {
    if (!values.has(i)) continue;
    sheet.push([...levels.map((l) => (l.get(i) || '').trim()), clean(values.get(i))]);
  }
  return sheet.length > 1 ? { type: 'sunburst', orientation: 'v', sheet, options: { annotations: [] }, title: '' } : null;
}

/** Place the original frame (in EMU) on our 960 x 540 slide, keeping proportions. */
function fitFrame(box) {
  const area = { x: 40, y: 80, w: 880, h: 430 };
  if (!box || !(box.w > 0) || !(box.h > 0)) return { x: 40, y: 96, w: 880, h: 396 };
  const ratio = Math.max(0.5, Math.min(2.6, box.w / box.h));
  const w = Math.min(area.w, area.h * ratio);
  const h = w / ratio;
  return { x: Math.round(area.x + (area.w - w) / 2), y: Math.round(area.y + (area.h - h) / 2), w: Math.round(w), h: Math.round(h) };
}

function frames(slideDoc) {
  const out = new Map();
  for (const gf of descendants(slideDoc, 'graphicFrame')) {
    const ext = find(child(gf, 'xfrm'), 'ext');
    for (const ref of descendants(gf, 'chart')) {
      const id = ref.attrs['r:id'];
      if (id && ext) out.set(id, { w: Number(ext.attrs.cx), h: Number(ext.attrs.cy) });
    }
  }
  return out;
}

/**
 * @returns {Promise<{charts: Array<{name, chart}>, skipped: number}>}
 */
export async function importPptxCharts(bytes, fileName = 'presentation.pptx') {
  const zip = readZip(bytes);
  const reader = makeReader(zip);
  const label = fileName.replace(/\.(pptx|potx)$/i, '');
  const charts = [];
  let skipped = 0;
  const used = new Set();
  const slides = [...zip.keys()].filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    .sort((a, b) => Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0]));
  for (const [si, slide] of slides.entries()) {
    const rels = await reader.rels(slide);
    const chartRels = [...rels].filter(([, r]) => r.type === 'chart' || r.type === 'chartEx');
    if (!chartRels.length) continue;
    const doc = await reader.xml(slide);
    const sizes = frames(doc);
    const layout = await reader.related(slide, 'slideLayout');
    const master = layout && await reader.related(layout, 'slideMaster');
    const themePart = master && await reader.related(master, 'theme');
    const theme = readTheme(themePart ? await reader.xml(themePart) : null);
    for (const [rId, rel] of chartRels) {
      used.add(rel.target);
      try {
        const part = await reader.xml(rel.target);
        const own = await reader.related(rel.target, 'themeOverride');
        const colors = own ? { ...theme, ...readTheme(await reader.xml(own)) } : theme;
        const result = rel.type === 'chartEx' ? convertSunburst(part) : convertChart(part, colors);
        if (!result) { skipped++; continue; }
        const { title, ...chart } = result;
        charts.push({
          name: title || `${label}${slides.length > 1 ? ` · slide ${si + 1}` : ''}`,
          chart: { id: uid('c'), ...chart, frame: fitFrame(sizes.get(rId)) },
        });
      } catch {
        skipped++;
      }
    }
  }
  // chart parts that no slide shows (for example left over in a template)
  const spare = [...zip.keys()].filter((n) => /^ppt\/charts\/chart(Ex)?\d+\.xml$/i.test(n) && !used.has(n));
  if (spare.length) {
    const themePart = [...zip.keys()].filter((n) => /^ppt\/theme\/theme\d+\.xml$/.test(n)).sort()[0];
    const theme = readTheme(themePart ? await reader.xml(themePart) : null);
    for (const target of spare) {
      try {
        const part = await reader.xml(target);
        const result = /chartEx/i.test(target) ? convertSunburst(part) : convertChart(part, theme);
        if (!result) continue;
        const { title, ...chart } = result;
        charts.push({ name: title || `${label} · unplaced chart`, chart: { id: uid('c'), ...chart, frame: fitFrame(null) }, unplaced: true });
      } catch {
        skipped++;
      }
    }
  }
  return { charts, skipped };
}

const signature = (c) => JSON.stringify([c.type, c.orientation, c.sheet, c.options.pointOpts, c.options.seriesOpts]);

/** Import many files, dropping exact duplicates. files: async iterable or array of {name, bytes}. */
export async function importLibrary(files, { onProgress } = {}) {
  const charts = [];
  const seen = new Set();
  const report = { files: 0, found: 0, duplicates: 0, skipped: 0, unreadable: [] };
  const leftovers = [];
  const add = (item) => {
    const key = signature(item.chart);
    if (seen.has(key)) { report.duplicates++; return; }
    seen.add(key);
    charts.push(item);
  };
  for await (const file of files) {
    report.files++;
    onProgress?.(report.files);
    try {
      const result = await importPptxCharts(file.bytes, file.name);
      report.skipped += result.skipped;
      report.found += result.charts.length;
      for (const item of result.charts) (item.unplaced ? leftovers.push(item) : add(item));
    } catch (error) {
      report.unreadable.push(`${file.name}: ${error.message}`);
    }
  }
  // placed charts win over unplaced copies of themselves
  leftovers.forEach(add);
  return { charts, report };
}

/** One slide per imported chart. */
export function libraryToSlides(items) {
  return items.map(({ name, chart }) => ({
    id: uid('s'),
    title: name.length > 80 ? `${name.slice(0, 79)}…` : name,
    subtitle: '',
    source: '',
    charts: [{ ...JSON.parse(JSON.stringify(chart)), id: uid('c') }],
  }));
}

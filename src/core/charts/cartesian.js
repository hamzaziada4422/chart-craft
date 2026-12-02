// Column, bar, line, area, combination, waterfall and Mekko charts.
// Geometry is computed along a category axis (u) and a value axis (v), then
// projected to the slide, so every chart works vertically and horizontally.

import { parseNumber, niceTicks, formatPercent, formatNumber, autoDecimals } from '../format.js';
import { categoryData } from '../data.js';
import { resolveWaterfall, cagr, periodsBetween, parseDate } from '../calc.js';
import { textWidth, lineHeight, wrapText, smoothCommands } from '../scene.js';
import { contrastText } from '../theme.js';
import { numberFormatter, tickFormatter, colorFor, seriesOptions, movable, boxLabel, spread, planLegend } from './common.js';

const sum = (a) => a.reduce((x, y) => x + (y || 0), 0);

export const FAMILY = {
  stacked: 'stack', percent: 'stack', clustered: 'cluster', combo: 'stack',
  line: 'line', area: 'area', area100: 'area', waterfall: 'waterfall',
  mekko: 'mekko', mekkoUnit: 'mekko',
};

const isPercentType = (type) => type === 'percent' || type === 'area100' || type === 'mekko';

/** Turn the datasheet into per-category segments in value space. */
export function buildModel(chart) {
  const { type, options } = chart;
  const data = categoryData(chart.sheet, { widthRow: type === 'mekkoUnit' });
  const lineSeries = data.series.filter((s) => {
    if (type === 'line') return true;
    const t = seriesOptions(chart, s).type;
    return t === 'line' && (type === 'combo' || type === 'stacked' || type === 'clustered');
  });
  const isLine = new Set(lineSeries.map((s) => s.index));
  // In a combination chart with no explicit choice the last series is the line.
  if (type === 'combo' && !data.series.some((s) => seriesOptions(chart, s).type) && data.series.length > 1) {
    const last = data.series.at(-1);
    lineSeries.push(last);
    isLine.add(last.index);
  }
  const barSeries = data.series.filter((s) => !isLine.has(s.index));
  const n = data.categories.length;
  const family = FAMILY[type];
  const reversed = options.segmentOrder === 'reverse';
  const stackSeries = reversed ? [...barSeries].reverse() : barSeries;
  const wf = family === 'waterfall'
    ? resolveWaterfall(
      data.categories.map((_, ci) => stackSeries.map((s) => s.raw[ci])),
      { breaks: options.waterfall?.breaks, from: options.waterfall?.from },
    )
    : null;

  const cats = data.categories.map((name, ci) => {
    const entries = barSeries
      .map((s) => ({ s, value: s.values[ci] }))
      .filter((e) => e.value != null);
    const total = sum(entries.map((e) => e.value));
    const base = data.hundred?.[ci] ?? total;
    const cat = { ci, name, total, base, segments: [] };
    if (wf) {
      const col = wf[ci];
      cat.segments = col.segments.map((g) => ({
        s: stackSeries[g.series], value: g.value, from: g.from, to: g.to, isTotal: g.isTotal,
      }));
      cat.total = col.end;
      cat.base = data.hundred?.[ci] ?? sum(cat.segments.map((g) => g.value));
      cat.start = col.start;
      cat.end = col.end;
      cat.isTotal = col.isTotal;
      return cat;
    }
    let ordered = entries;
    const order = options.segmentOrder;
    if (order === 'reverse') ordered = [...entries].reverse();
    if (order === 'desc') ordered = [...entries].sort((a, b) => Math.abs(b.value) - Math.abs(a.value));
    if (order === 'asc') ordered = [...entries].sort((a, b) => Math.abs(a.value) - Math.abs(b.value));
    let up = 0;
    let down = 0;
    for (const e of ordered) {
      let v = e.value;
      if (isPercentType(type)) v = base ? e.value / Math.abs(base) : 0;
      if (family === 'cluster') {
        cat.segments.push({ s: e.s, value: e.value, from: 0, to: v });
      } else if (v >= 0) {
        cat.segments.push({ s: e.s, value: e.value, from: up, to: up + v });
        up += v;
      } else {
        cat.segments.push({ s: e.s, value: e.value, from: down, to: down + v });
        down += v;
      }
    }
    return cat;
  });

  // Display order (annotations keep referring to datasheet columns).
  const order = cats.map((_, i) => i);
  if (options.sortCategories && options.sortCategories !== 'none' && family !== 'waterfall' && type !== 'line') {
    const dir = options.sortCategories === 'asc' ? 1 : -1;
    order.sort((a, b) => dir * (cats[a].total - cats[b].total));
  }

  let widths = null;
  if (family === 'mekko') {
    widths = cats.map((c) => (type === 'mekkoUnit'
      ? Math.max(0, data.widths?.[c.ci] ?? 1)
      : Math.max(0, c.base || 0)));
  }

  return { data, cats, order, barSeries, lineSeries, n, family, widths, percent: isPercentType(type) };
}

function lineValue(chart, model, s, ci) {
  const v = s.values[ci];
  if (v == null) return null;
  if (chart.type === 'area100') {
    const base = model.cats[ci].base;
    return base ? v / Math.abs(base) : 0;
  }
  return v;
}

/** Fill gaps by linear interpolation between known neighbours. */
function interpolate(values) {
  const out = [...values];
  let prev = -1;
  for (let i = 0; i < out.length; i++) {
    if (values[i] == null) continue;
    if (prev >= 0 && i - prev > 1) {
      for (let j = prev + 1; j < i; j++) out[j] = values[prev] + ((values[i] - values[prev]) * (j - prev)) / (i - prev);
    }
    prev = i;
  }
  return out;
}

function makeScale(min, max, p0, p1, brk) {
  const dir = Math.sign(p1 - p0) || 1;
  if (brk && brk.from > min && brk.to < max && brk.to > brk.from) {
    const gap = 12;
    const lowSpan = brk.from - min;
    const highSpan = max - brk.to;
    const usable = Math.abs(p1 - p0) - gap;
    const unit = usable / (lowSpan + highSpan || 1);
    const a = p0 + dir * lowSpan * unit;
    const b = a + dir * gap;
    const f = (v) => {
      if (v <= brk.from) return p0 + dir * (v - min) * unit;
      if (v >= brk.to) return b + dir * (v - brk.to) * unit;
      return a + dir * gap * ((v - brk.from) / (brk.to - brk.from));
    };
    f.brk = { ...brk, a, b };
    return f;
  }
  const span = max - min || 1;
  return (v) => p0 + ((v - min) / span) * (p1 - p0);
}

/**
 * X positions for a line chart whose categories are dates (automatic) or numbers
 * (when asked for): numbers must rise from left to right, otherwise null.
 */
export function valuePositions(categories, mode = 'auto') {
  if (mode === 'even' || categories.length < 2) return null;
  const read = (label) => parseDate(label) ?? (mode === 'value' ? parseNumber(label) : null);
  const values = categories.map(read);
  if (values.some((v) => v == null) || values.some((v, i) => i && v <= values[i - 1])) return null;
  return values;
}

export function layoutCartesian(ctx) {
  const { scene, chart, style } = ctx;
  const { options, type } = chart;
  const size = style.fontSize;
  const horizontal = chart.orientation === 'h';
  const model = buildModel(chart);
  const { cats, order, barSeries, lineSeries, family, percent } = model;
  if (!model.n || !model.data.series.length) return emptyState(ctx);

  const allValues = model.data.series.flatMap((s) => s.values);
  const waterfallValues = family === 'waterfall' ? cats.flatMap((c) => c.segments.map((g) => g.value)) : [];
  const fmt = numberFormatter(options, [...allValues, ...waterfallValues]);
  const pctDecimals = options.pctDecimals ?? 0;
  // series typed as 12%, 30% keep showing as percentages, with the chart's decimals and plus sign
  const explicitDecimals = Number.isInteger(options.numberFormat?.decimals) ? options.numberFormat.decimals : null;
  const seriesPercent = (v) => formatNumber(v, { scale: 0.01, suffix: '%', decimals: explicitDecimals ?? 'auto', thousands: false, plusSign: Boolean(options.numberFormat?.plusSign) });
  // automatic decimals are the same for every label of a series (100, 12.5 -> 100.0, 12.5), but one
  // small series does not add decimals to the others
  const decimalsOf = new Map(model.data.series.map((s) => [s.index, autoDecimals(s.values, options.numberFormat?.scale || 1)]));
  const fmtSeries = (s, v) => (s?.percent ? seriesPercent(v) : explicitDecimals != null || !s ? fmt(v) : fmt(v, { decimals: decimalsOf.get(s.index) }));
  const totalsDecimals = autoDecimals(cats.map((c) => c.total), options.numberFormat?.scale || 1);
  const showLabels = options.showLabels ?? family !== 'line';
  const showTotals = options.showTotals ?? (((type === 'stacked' || type === 'combo') && barSeries.length > 1) || family === 'mekko');
  const defaultContent = percent ? 'percent' : 'value';
  const content = options.labelContent || defaultContent;
  const signColors = family === 'waterfall' && (options.waterfall?.signColors ?? barSeries.length === 1);

  const segmentColor = (seg, ci) => {
    const point = options.pointOpts?.[`${seg.s.index}:${ci}`]?.color;
    if (point) return point;
    if (signColors) return seg.isTotal ? style.total : seg.value < 0 ? style.negative : style.positive;
    return colorFor(chart, style, seg.s, seg.s.index, ci);
  };

  const segmentText = (seg, cat) => {
    const share = cat.base ? seg.value / Math.abs(cat.base) : 0;
    const value = fmtSeries(seg.s, seg.value);
    if (content === 'percent') return formatPercent(share, pctDecimals);
    if (content === 'both') return `${value} (${formatPercent(share, pctDecimals)})`;
    if (content === 'series') return seg.s.name;
    if (content === 'category') return cat.name;
    return value;
  };

  // ---- value domain ----
  // line charts zoom to their data when the lines sit well above zero; every other chart starts at zero
  const primary = family === 'line' ? [] : [0];
  const secondary = [];
  for (const cat of cats) for (const g of cat.segments) primary.push(g.from, g.to);
  const lines = lineSeries.map((s) => {
    const values = cats.map((c) => lineValue(chart, model, s, c.ci));
    return { s, values, axis: seriesOptions(chart, s).axis === 2 ? 2 : 1 };
  });
  let areas = [];
  if (family === 'area') {
    const acc = Array(model.n).fill(0);
    areas = (options.segmentOrder === 'reverse' ? [...barSeries].reverse() : barSeries).map((s) => {
      const raw = cats.map((c) => lineValue(chart, model, s, c.ci));
      const filled = interpolate(raw);
      if (options.overlap) acc.fill(0);
      const lower = [...acc];
      filled.forEach((v, i) => { acc[i] += v || 0; });
      primary.push(...acc, ...lower);
      return { s, lower, upper: [...acc], raw };
    });
    // area charts do not draw column segments
    cats.forEach((c) => {
      c.segments = areas.map((a) => ({ s: a.s, value: a.s.values[c.ci] ?? 0, from: a.lower[c.ci], to: a.upper[c.ci] }));
    });
  }
  for (const l of lines) (l.axis === 2 ? secondary : primary).push(...l.values.filter((v) => v != null));
  const valueLines = (options.annotations || []).filter((a) => a.type === 'valueline' && a.value !== 'mean');
  for (const v of valueLines) if (parseNumber(v.value) != null) primary.push(parseNumber(v.value));
  if (family === 'line') {
    const lo = Math.min(...primary);
    const hi = Math.max(...primary);
    if (!primary.length || lo <= 0 || lo <= hi * 0.5) primary.push(0);
  }

  const axis = options.axis || {};
  const showAxis = axis.show ?? (family === 'line');
  let min = Math.min(...primary);
  let max = Math.max(...primary);
  if (percent) max = Math.max(max, 1);
  if (showAxis || options.gridlines) {
    const ticks = niceTicks(min, max, 5);
    min = ticks[0];
    max = ticks.at(-1);
  }
  const userMin = parseNumber(axis.min);
  const userMax = parseNumber(axis.max);
  if (userMin != null) min = userMin;
  if (userMax != null) max = userMax;
  if (max <= min) max = min + 1;

  // ---- legend & margins ----
  const legendSeries = [...barSeries, ...lineSeries];
  const legendPosition = options.legend ?? (legendSeries.length > 1 ? 'right' : 'none');
  const seriesText = (s) => {
    if (!seriesOptions(chart, s).cagr) return s.name;
    const known = s.values.map((v, i) => (v == null ? null : i)).filter((i) => i != null);
    if (known.length < 2) return s.name;
    const [a, b] = [known[0], known.at(-1)];
    const names = model.data.categories;
    return `${s.name} (${formatPercent(cagr(s.values[a], s.values[b], periodsBetween(names[a], names[b], b - a)), 1, true)})`;
  };
  const entries = (family === 'stack' || family === 'area' || family === 'mekko') && !horizontal && legendPosition === 'right'
    ? [...lineSeries, ...[...barSeries].reverse()]
    : legendSeries;
  const legend = planLegend(
    scene,
    signColors ? 'none' : legendPosition,
    entries.filter((s) => colorFor(chart, style, s, s.index) !== 'none').map((s) => ({
      name: seriesText(s),
      series: s.index,
      color: colorFor(chart, style, s, s.index),
      kind: lineSeries.includes(s) ? 'line' : 'box',
    })),
    ctx.frame,
  );
  let { x, y, w, h } = legend.frame;

  const annotations = options.annotations || [];
  const spanArrows = annotations.filter((a) => a.type === 'cagr').length;
  const diffs = annotations.filter((a) => a.type === 'diff');
  const rightLanes = diffs.filter((a) => placement(a, order) === 'right').length;
  const hasValueLines = annotations.some((a) => a.type === 'valueline');

  const percentAxis = percent;
  const ticks = niceTicks(min, max, horizontal ? 6 : 5).filter((t) => t >= min - 1e-9 && t <= max + 1e-9);
  const tickFmt = tickFormatter(options, ticks);
  const dataIsPercent = model.data.series.length > 0 && model.data.series.every((s) => s.percent);
  const axisFormat = (v) => (percentAxis ? formatPercent(v, 0) : dataIsPercent ? formatPercent(v, ticks.some((t) => Math.abs(t * 100 - Math.round(t * 100)) > 1e-6) ? 1 : 0) : tickFmt(v));
  const axisW = showAxis ? Math.max(...ticks.map((t) => textWidth(axisFormat(t), size))) + 10 : 0;

  const secondaryLines = lines.filter((l) => l.axis === 2);
  const showAxis2 = secondaryLines.length > 0 && Boolean(options.axis2?.show);
  let sMin = 0;
  let sMax = 1;
  let secTicks = [];
  if (secondaryLines.length) {
    secTicks = niceTicks(Math.min(0, ...secondary), Math.max(...secondary, 0), 5);
    sMin = parseNumber(options.axis2?.min) ?? secTicks[0];
    sMax = parseNumber(options.axis2?.max) ?? secTicks.at(-1);
    secTicks = niceTicks(sMin, sMax, 5).filter((t) => t >= sMin && t <= sMax);
  }

  const secFmt = tickFormatter(options, secTicks);
  // 3. leave room above the data for whatever label sits there, so arrows stay clear
  const labelHead = (showTotals || family !== 'stack' || lines.length || barSeries.length === 1 ? lineHeight(size) + (lines.length ? 6 : 0) : 4) + 3;
  const seriesLabelW = legendPosition === 'series'
    ? Math.min(w * 0.22, Math.max(0, ...legendSeries.map((s) => textWidth(seriesText(s), size))) + 14)
    : 0;
  const extraRight = (horizontal ? 0 : rightLanes * 62) + (hasValueLines ? 56 : 0) + seriesLabelW + (percent ? 38 : 0)
    + (showAxis2 ? Math.max(...secTicks.map((t) => textWidth(fmt(t), size))) + 12 : 0);

  const catLines = (cat, width) => wrapText(cat.name, size, Math.max(20, width), 3);
  let plot;
  if (horizontal) {
    // negative bars and their labels grow toward the category names: keep a gutter for them
    const negPad = min < 0 ? textWidth(fmt(min), size) + 8 : 0;
    const labelW = Math.min(w * 0.3, Math.max(24, ...cats.map((c) => textWidth(c.name, size))) + 10) + negPad;
    plot = {
      x: x + labelW,
      y: y + (family === 'mekko' ? lineHeight(size) : 0) + 4,
      w: w - labelW - extraRight - spanArrows * 58 - labelHead * 2.2,
      h: h - (showAxis ? lineHeight(size) + 8 : 4) - (family === 'mekko' ? lineHeight(size) : 0) - 4 - rightLanes * 24,
    };
  } else {
    const approxBand = (w - axisW - extraRight) / Math.max(1, model.n);
    const labelH = family === 'mekko'
      ? 3 * lineHeight(size)
      : Math.max(1, ...cats.map((c) => catLines(c, approxBand - 4).length)) * lineHeight(size);
    const head = labelHead + spanArrows * 30 + (family === 'mekko' ? lineHeight(size) : 0);
    plot = {
      x: x + axisW,
      y: y + head,
      w: w - axisW - extraRight,
      h: h - head - labelH - 8 - (min < 0 ? lineHeight(size) : 0),
    };
  }
  plot.w = Math.max(40, plot.w);
  plot.h = Math.max(40, plot.h);

  const floating = secondaryLines.length > 0 && !showAxis2 && !horizontal && barSeries.length > 0;
  const val = horizontal
    ? makeScale(min, max, plot.x, plot.x + plot.w, axis.break)
    : makeScale(min, max, plot.y + plot.h, plot.y + (floating ? plot.h * 0.34 : 0), axis.break);
  const val2 = horizontal
    ? makeScale(sMin, sMax, plot.x, plot.x + plot.w)
    : floating
      ? makeScale(Math.min(...secondary), Math.max(...secondary), plot.y + plot.h * 0.22, plot.y + lineHeight(size) + 4)
      : makeScale(sMin, sMax, plot.y + plot.h, plot.y);
  const dir = horizontal ? 1 : -1; // screen direction of increasing value
  const point = (u, v) => (horizontal ? [v, u] : [u, v]);
  const rectUV = (u0, u1, v0, v1, props) => (horizontal
    ? scene.rect(Math.min(v0, v1), u0, Math.abs(v1 - v0), u1 - u0, props)
    : scene.rect(u0, Math.min(v0, v1), u1 - u0, Math.abs(v1 - v0), props));
  const lineUV = (u0, v0, u1, v1, props) => {
    const a = point(u0, v0);
    const b = point(u1, v1);
    return scene.line(a[0], a[1], b[0], b[1], props);
  };

  // ---- category positions ----
  const uStart = horizontal ? plot.y : plot.x;
  const uSpan = horizontal ? plot.h : plot.w;
  const gap = Math.max(0, (options.gap ?? (family === 'cluster' ? 60 : 50)) / 100);
  const slots = {};
  if (family === 'mekko') {
    const ridge = options.mekkoGap ?? 1.5;
    const total = sum(model.widths) || 1;
    const usable = uSpan - ridge * (model.n - 1);
    let u = uStart;
    for (const ci of order) {
      const width = (model.widths[ci] / total) * usable;
      slots[ci] = { u0: u, u1: u + width, band0: u, band1: u + width };
      u += width + ridge;
    }
  } else {
    const extra = options.categoryGaps || {};
    const units = model.n + order.reduce((a, ci) => a + (extra[ci] || 0), 0);
    const band = uSpan / units;
    let u = uStart;
    for (const ci of order) {
      u += (extra[ci] || 0) * band;
      const isLineOnly = family === 'line' || family === 'area';
      const width = isLineOnly ? band : band / (1 + gap);
      const u0 = u + (band - width) / 2;
      slots[ci] = { u0, u1: u0 + width, band0: u, band1: u + band };
      u += band;
    }
  }
  if (family === 'area' && model.n > 1) {
    // area charts run edge to edge between first and last category centres
    const inset = Math.min(30, uSpan / model.n / 2);
    order.forEach((ci, i) => {
      const c = uStart + inset + ((uSpan - 2 * inset) * i) / (model.n - 1);
      slots[ci] = { u0: c - 1, u1: c + 1, band0: c - 1, band1: c + 1 };
    });
  }
  const spaced = family === 'line' ? valuePositions(model.data.categories, options.categoryAxis) : null;
  if (spaced) {
    const inset = Math.min(34, uSpan / model.n / 2);
    const [first, last] = [spaced[0], spaced.at(-1)];
    const at = spaced.map((v) => uStart + inset + ((v - first) / (last - first)) * (uSpan - 2 * inset));
    at.forEach((u, i) => {
      const left = i ? (at[i - 1] + u) / 2 : uStart;
      const right = i < at.length - 1 ? (at[i + 1] + u) / 2 : uStart + uSpan;
      slots[i] = { u0: u - 1, u1: u + 1, band0: left, band1: right };
    });
  }
  const center = (ci) => (slots[ci].u0 + slots[ci].u1) / 2;

  // ---- grid and value axes ----
  const zero = val(Math.min(Math.max(0, min), max));
  if (options.gridlines) {
    for (const t of ticks) {
      lineUV(uStart, val(t), uStart + uSpan, val(t), { stroke: style.gridColor, sw: 0.5 });
    }
  }
  if (showAxis) {
    const at = horizontal ? plot.y + plot.h : uStart;
    lineUV(at, val(min), at, val(max), { sw: 0.75 });
    for (const t of ticks) {
      if (val.brk && t > val.brk.from && t < val.brk.to) continue;
      lineUV(horizontal ? at : at - 3, val(t), horizontal ? at + 3 : at, val(t), {});
      if (horizontal) scene.text(val(t), at + 5, axisFormat(t), { valign: 'top' });
      else scene.text(at - 5, val(t), axisFormat(t), { align: 'right' });
    }
    if (axis.title) {
      scene.text(horizontal ? plot.x + plot.w / 2 : x, horizontal ? plot.y - 2 : y, axis.title, {
        align: horizontal ? 'center' : 'left', valign: horizontal ? 'bottom' : 'top', bold: true,
      });
    }
  } else if (axis.title) {
    scene.text(x, y, axis.title, { align: 'left', valign: 'top', bold: true });
  }
  if (showAxis2) {
    const at = horizontal ? plot.y : uStart + uSpan;
    lineUV(at, val2(sMin), at, val2(sMax), {});
    for (const t of secTicks) {
      lineUV(at, val2(t), horizontal ? at - 3 : at + 3, val2(t), {});
      if (horizontal) scene.text(val2(t), at - 5, secFmt(t), { valign: 'bottom' });
      else scene.text(at + 6, val2(t), secFmt(t), { align: 'left' });
    }
  }

  // ---- anchors used by annotations ----
  const anchors = {
    horizontal, dir, plot, val, point, lineUV, slots, center, order, model, fmt, pctDecimals, placement,
    uStart, uEnd: uStart + uSpan, rightEdge: uStart + uSpan, percent, family, min, max,
    cats: cats.map((c) => {
      const values = c.segments.flatMap((g) => [g.from, g.to]);
      for (const l of lines) if (l.axis === 1 && l.values[c.ci] != null) values.push(l.values[c.ci]);
      let top = values.length ? Math.max(...values) : 0;
      let topPx = val(top);
      for (const l of lines) {
        if (l.axis !== 2 || l.values[c.ci] == null) continue;
        const px = val2(l.values[c.ci]);
        if ((px - topPx) * dir > 0) topPx = px;
      }
      return { ...c, top, topPx };
    }),
    isPercentSeries: (si) => si != null && Boolean(model.data.series[si]?.percent),
    labelClearance: horizontal ? 36 : labelHead + (family === 'mekko' ? lineHeight(size) : 0),
    total(ci, si) {
      const c = cats[ci];
      if (!c) return null;
      if (si != null) {
        const s = model.data.series[si];
        return family === 'waterfall' ? c.segments.find((g) => g.s.index === si)?.value ?? null : s?.values[ci] ?? null;
      }
      if (family === 'line') return lines[0]?.values[ci] ?? null;
      // a cluster has no single total: an arrow with no series chosen follows the first series
      if (family === 'cluster') return model.data.series[barSeries[0]?.index]?.values[ci] ?? null;
      return c.total;
    },
    level(ci, si) {
      // value-axis position of a total or of one segment/point
      const c = cats[ci];
      if (!c) return null;
      if (si == null) {
        if (family === 'waterfall') return c.end;
        if (family === 'line') return lines[0]?.values[ci] ?? null;
        if (family === 'cluster') return Math.max(...c.segments.map((g) => g.to), 0);
        const ups = c.segments.map((g) => g.to);
        const t = sum(c.segments.map((g) => g.to - g.from));
        return ups.length ? (t >= 0 ? Math.max(...ups, 0) : Math.min(...ups, 0)) : 0;
      }
      const line = lines.find((l) => l.s.index === si);
      if (line) return line.values[ci];
      return c.segments.find((g) => g.s.index === si)?.to ?? null;
    },
    scaleFor(si) {
      return lines.find((l) => l.s.index === si && l.axis === 2) ? val2 : val;
    },
  };

  // ---- series connectors (drawn beneath the bars) ----
  if ((options.connectors && family === 'stack') || (options.connectors && family === 'mekko')) {
    for (let k = 0; k < order.length - 1; k++) {
      const a = cats[order[k]];
      const b = cats[order[k + 1]];
      for (const g of a.segments) {
        const other = b.segments.find((o) => o.s.index === g.s.index);
        if (!other) continue;
        lineUV(slots[a.ci].u1, val(g.to), slots[b.ci].u0, val(other.to), { dash: [3, 2], sw: 0.6 });
      }
    }
  }

  // ---- columns / bars ----
  if (family !== 'line' && family !== 'area') {
    const clusterCount = Math.max(1, barSeries.length);
    for (const ci of order) {
      const cat = cats[ci];
      const slot = slots[ci];
      const pulled = []; // labels that do not fit inside their segment
      for (const seg of cat.segments) {
        let u0 = slot.u0;
        let u1 = slot.u1;
        if (family === 'cluster') {
          const each = (slot.u1 - slot.u0) / clusterCount;
          const k = barSeries.indexOf(seg.s);
          u0 = slot.u0 + each * k;
          u1 = u0 + each;
        }
        const fill = segmentColor(seg, ci);
        const hit = { kind: 'segment', s: seg.s.index, c: ci };
        const from = Math.max(min, Math.min(max, seg.from));
        const to = Math.max(min, Math.min(max, seg.to));
        const box = rectUV(u0, u1, val(from), val(to), {
          fill, hit,
          stroke: family === 'cluster' || family === 'waterfall' ? undefined : style.background,
          sw: 0.5,
        });
        const pointOpt = options.pointOpts?.[`${seg.s.index}:${ci}`] || {};
        if (fill === 'none') continue;
        if (!showLabels || pointOpt.hideLabel || seriesOptions(chart, seg.s).hideLabels) continue;
        if (seg.value === 0 && !pointOpt.showLabel) continue;
        const text = pointOpt.text || segmentText(seg, cat);
        const key = `seg:${seg.s.index}:${ci}`;
        if (family === 'cluster') {
          const end = val(to);
          const positive = seg.to >= 0;
          const off = (positive ? 1 : -1) * dir * 3;
          const item = horizontal
            ? scene.text(end + off, (u0 + u1) / 2, text, { align: positive ? 'left' : 'right', hit })
            : scene.text((u0 + u1) / 2, end + off, text, { valign: positive ? 'bottom' : 'top', hit });
          movable(chart, key, item);
        } else {
          const lone = cat.segments.length === 1 && (family === 'waterfall' || family === 'stack');
          const placed = boxLabel(scene, chart, key, text, box, fill, { force: pointOpt.showLabel, hit });
          if (!placed && lone) {
            const positive = seg.value >= 0;
            const end = val(positive ? Math.max(from, to) : Math.min(from, to));
            const off = (positive ? 1 : -1) * dir * 2;
            const item = horizontal
              ? scene.text(end + off, (u0 + u1) / 2, text, { align: positive ? 'left' : 'right', hit })
              : scene.text((u0 + u1) / 2, end + off, text, { valign: positive ? 'bottom' : 'top', hit });
            movable(chart, key, item);
          } else if (!placed && family === 'stack' && !lone) {
            pulled.push({ text, key, hit, y: box.y + box.h / 2, x: box.x + box.w, cx: box.x + box.w / 2, top: box.y });
          }
        }
      }
      // too-small segments keep their number: it moves beside the column (above a horizontal bar) on a short leader
      if (pulled.length) {
        if (horizontal) {
          const items = pulled.map((q) => ({ ...q, pos: q.cx, size: textWidth(q.text, size) + 4 }));
          spread(items, plot.x, plot.x + plot.w);
          const baseY = Math.min(...pulled.map((q) => q.top));
          for (const it of items) {
            scene.line(it.cx, it.top, it.at, baseY - 6, { sw: 0.5, stroke: style.lineColor });
            movable(chart, it.key, scene.text(it.at, baseY - 8, it.text, { valign: 'bottom', hit: it.hit }));
          }
        } else {
          const items = pulled.map((q) => ({ ...q, pos: q.y, size: lineHeight(size) }));
          spread(items, plot.y, plot.y + plot.h);
          for (const it of items) {
            scene.line(it.x, it.y, it.x + 4, it.at, { sw: 0.5, stroke: style.lineColor });
            movable(chart, it.key, scene.text(it.x + 6, it.at, it.text, { align: 'left', hit: it.hit }));
          }
        }
      }
    }
  }

  // ---- areas ----
  if (family === 'area') {
    for (const area of areas) {
      const fill = colorFor(chart, style, area.s, area.s.index);
      const up = order.map((ci) => point(center(ci), val(area.upper[ci])));
      const low = order.map((ci) => point(center(ci), val(area.lower[ci]))).reverse();
      scene.polygon([...up, ...low], { fill, stroke: style.background, sw: 0.75, opacity: options.overlap ? 0.65 : 1, hit: { kind: 'series', s: area.s.index } });
    }
    for (const area of areas) {
      const fill = colorFor(chart, style, area.s, area.s.index);
      if (!showLabels) continue;
      order.forEach((ci, k) => {
        const v = area.raw[ci];
        const pointOpt = options.pointOpts?.[`${area.s.index}:${ci}`] || {};
        if (v == null || pointOpt.hideLabel) return;
        const lo = val(area.lower[ci]);
        const hi = val(area.upper[ci]);
        if (Math.abs(hi - lo) < size && !pointOpt.showLabel) return;
        const text = pointOpt.text || segmentText({ value: area.s.values[ci] ?? 0, s: area.s }, cats[ci]);
        const tw = textWidth(text, size) + 3;
        let u = center(ci);
        if (k === 0) u += horizontal ? 8 : tw / 2;
        if (k === order.length - 1) u -= horizontal ? 8 : tw / 2;
        const [px, py] = point(u, (lo + hi) / 2);
        movable(chart, `seg:${area.s.index}:${ci}`, scene.text(px, py, text, {
          color: contrastText(fill, style.textColor), hit: { kind: 'segment', s: area.s.index, c: ci },
        }));
      });
    }
  }

  // ---- baseline ----
  lineUV(uStart, zero, uStart + uSpan, zero, { stroke: style.lineColor, sw: 1 });

  // ---- waterfall connectors ----
  if (family === 'waterfall' && (options.waterfall?.connectors ?? true)) {
    const breaks = new Set(options.waterfall?.breaks || []);
    for (let k = 1; k < order.length; k++) {
      const b = cats[order[k]];
      if (breaks.has(b.ci) || !b.segments.length) continue;
      const source = options.waterfall?.from?.[b.ci];
      const a = cats[Number.isInteger(source) && source >= 0 && source < b.ci ? source : order[k - 1]];
      lineUV(slots[a.ci].u0, val(a.end), slots[b.ci].u1, val(a.end), { dash: [2.5, 2], sw: 0.7, hit: { kind: 'connector', c: b.ci } });
    }
  }

  // ---- axis break marks ----
  if (val.brk) {
    const { a, b, from, to } = val.brk;
    for (const ci of order) {
      const crosses = cats[ci].segments.some((g) => Math.min(g.from, g.to) < to && Math.max(g.from, g.to) > from);
      if (!crosses) continue;
      const { u0, u1 } = slots[ci];
      const slant = 3;
      const lo = a + (b - a) * 0.2;
      const hi = a + (b - a) * 0.75;
      scene.polygon([
        point(u0 - 2, lo + slant), point(u1 + 2, lo - slant), point(u1 + 2, hi - slant), point(u0 - 2, hi + slant),
      ], { fill: style.background });
      lineUV(u0 - 2, lo + slant, u1 + 2, lo - slant, { sw: 0.75 });
      lineUV(u0 - 2, hi + slant, u1 + 2, hi - slant, { sw: 0.75 });
    }
  }

  // ---- lines ----
  const taken = {}; // per category: label boxes already placed
  const clashes = (ci, top, h) => (taken[ci] || []).some((b) => top < b.top + b.h && b.top < top + h);
  const reserve = (ci, top, h) => (taken[ci] ||= []).push({ top, h });
  const ordered = [...lines].sort((a, b) => sum(b.values) - sum(a.values));
  for (const l of ordered) {
    const color = colorFor(chart, style, l.s, l.s.index);
    const so = seriesOptions(chart, l.s);
    const scale = l.axis === 2 ? val2 : val;
    const interp = options.interpolate ?? true;
    const runs = [[]];
    for (const ci of order) {
      const v = l.values[ci];
      if (v == null) {
        if (!interp && runs.at(-1).length) runs.push([]);
        continue;
      }
      runs.at(-1).push({ ci, v, p: point(center(ci), scale(v)) });
    }
    const hit = { kind: 'series', s: l.s.index };
    for (const run of runs) {
      if (run.length < 2) continue;
      const pts = run.map((r) => r.p);
      const smooth = so.smooth ?? options.smooth;
      const cmds = [['M', ...pts[0]], ...(smooth ? smoothCommands(pts) : pts.slice(1).map((p) => ['L', ...p]))];
      if (so.noLine !== true) scene.path(cmds, { stroke: color, sw: so.width ?? 2, dash: so.dashed ? [5, 3] : undefined, hit });
    }
    for (const run of runs) {
      for (const { ci, v, p } of run) {
        const pointOpt = options.pointOpts?.[`${l.s.index}:${ci}`] || {};
        const pHit = { kind: 'segment', s: l.s.index, c: ci };
        const marker = so.marker ?? (options.markers ?? true ? 'circle' : 'none');
        if (marker !== 'none') drawMarker(scene, marker, p[0], p[1], 3, { fill: pointOpt.color || color, stroke: style.background, sw: 0.5, hit: pHit });
        const label = options.showLineLabels ?? (family === 'line' ? options.showLabels ?? true : true);
        if (!label || pointOpt.hideLabel || so.hideLabels) continue;
        const text = pointOpt.text || fmtSeries(l.s, v);
        const item = scene.text(p[0] + (horizontal ? 7 : 0), p[1] - (horizontal ? 0 : 6), text, {
          valign: horizontal ? 'middle' : 'bottom', align: horizontal ? 'left' : 'center', hit: pHit,
          // a line over columns gets a background so its numbers stay readable
          bg: family === 'line' ? undefined : style.background,
        });
        if (!horizontal) {
          if (clashes(ci, item.y, item.h)) item.y = p[1] + 5;
          while (clashes(ci, item.y, item.h)) item.y += item.h;
          reserve(ci, item.y, item.h);
        }
        movable(chart, `seg:${l.s.index}:${ci}`, item);
      }
    }
  }

  // ---- error bars between two series ----
  const err = options.errorBars;
  if (err && lines.length >= 2) {
    const low = lines.find((l) => l.s.index === err.low) || lines[0];
    const high = lines.find((l) => l.s.index === err.high) || lines.at(-1);
    for (const ci of order) {
      if (low.values[ci] == null || high.values[ci] == null) continue;
      const u = center(ci);
      const a = val(low.values[ci]);
      const b = val(high.values[ci]);
      lineUV(u, a, u, b, { sw: 1.25 });
      lineUV(u - 5, a, u + 5, a, { sw: 1.25 });
      lineUV(u - 5, b, u + 5, b, { sw: 1.25 });
    }
  }

  // ---- totals ----
  if (showTotals && family !== 'line' && family !== 'cluster') {
    for (const ci of order) {
      const cat = cats[ci];
      if (!cat.segments.length) continue;
      if (family === 'waterfall' && cat.segments.length < 2) continue;
      const total = cat.total;
      const negative = family !== 'waterfall' && total < 0;
      const values = cat.segments.flatMap((g) => [g.from, g.to]);
      let end = negative ? Math.min(...values) : Math.max(...values);
      if (type === 'combo' || lines.length) {
        for (const l of lines) {
          const v = l.values[ci];
          if (l.axis !== 1 || v == null) continue;
          // keep totals clear of line labels sitting just above the column
          if (v > end && val(v) * dir < val(end) * dir + 26) end = v;
        }
      }
      const px = val(Math.max(min, Math.min(max, end)));
      const allPercent = cat.segments.length > 0 && cat.segments.every((g) => g.s?.percent);
      const shown = allPercent ? seriesPercent(total) : family === 'mekko' && type === 'mekko' ? fmt(cat.base) : fmt(family === 'waterfall' ? sum(cat.segments.map((g) => g.value)) : total, explicitDecimals == null ? { decimals: totalsDecimals } : {});
      const off = (negative ? -1 : 1) * dir * 3;
      const item = horizontal
        ? scene.text(px + off, center(ci), shown, { align: negative ? 'right' : 'left', bold: true, hit: { kind: 'total', c: ci } })
        : scene.text(center(ci), px + off, shown, { valign: negative ? 'top' : 'bottom', bold: true, hit: { kind: 'total', c: ci } });
      movable(chart, `total:${ci}`, item);
    }
  }

  // ---- category labels ----
  if (options.showCategoryLabels !== false) {
    const bottom = horizontal ? 0 : Math.max(plot.y + plot.h, val(min));
    let taken = -Infinity;
    // when a single word is wider than its column, show every n-th category instead of overprinting
    const longestWord = Math.max(0, ...cats.map((c) => Math.max(0, ...String(c.name).split(/\s+/).map((w) => textWidth(w, size)))));
    const stride = !horizontal && !spaced && family !== 'mekko' ? Math.max(1, Math.ceil((longestWord + 6) / (uSpan / Math.max(1, model.n)))) : 1;
    for (const ci of order) {
      const cat = cats[ci];
      if (stride > 1 && order.indexOf(ci) % stride) continue;
      if (spaced) {
        const half = (horizontal ? lineHeight(size) : textWidth(cat.name, size) + 4) / 2;
        const u = center(ci);
        if (u - half < taken) continue;
        taken = u + half;
        if (!horizontal) {
          scene.line(u, bottom, u, bottom + 3, {});
          scene.text(u, bottom + 4 + (min < 0 ? lineHeight(size) : 0), cat.name, { valign: 'top', hit: { kind: 'category', c: ci } });
          continue;
        }
      }
      const hit = { kind: 'category', c: ci };
      if (horizontal) {
        const lines2 = wrapText(cat.name, size, plot.x - x - 8, 2).join('\n');
        scene.text(plot.x - 6 - (min < 0 ? textWidth(fmt(min), size) + 8 : 0), center(ci), lines2, { align: 'right', hit });
        continue;
      }
      const band = slots[ci].band1 - slots[ci].band0;
      const width = family === 'area' ? uSpan / model.n : band;
      if (family === 'mekko' && width < 14) continue;
      let text = catLines(cat, width - 2);
      if (family === 'mekko' && type === 'mekko') {
        const share = model.widths[ci] / (sum(model.widths) || 1);
        text = [...wrapText(cat.name, size, width - 2, 2), formatPercent(share, 0)];
      } else if (family === 'mekko') text = [...wrapText(cat.name, size, width - 2, 2), fmt(model.widths[ci])];
      const belowZero = min < 0 ? lineHeight(size) : 0;
      let u = center(ci);
      if (family === 'area') {
        const half = Math.max(...text.map((t) => textWidth(t, size))) / 2;
        u = Math.max(uStart + half, Math.min(uStart + uSpan - half, u));
      }
      scene.text(u, bottom + 4 + belowZero, text.join('\n'), { valign: 'top', hit });
    }
  }

  // ---- series labels aligned with the last column ----
  if (legendPosition === 'series' && !signColors) {
    const lastCi = order.at(-1);
    const items = legendSeries.map((s) => {
      const line = lines.find((l) => l.s.index === s.index);
      const seg = cats[lastCi].segments.find((g) => g.s.index === s.index);
      const px = line ? (line.axis === 2 ? val2 : val)(line.values[lastCi] ?? 0) : seg ? val((seg.from + seg.to) / 2) : null;
      return px == null ? null : { s, pos: px, size: horizontal ? textWidth(seriesText(s), size) + 8 : lineHeight(size) };
    }).filter(Boolean);
    if (!horizontal) {
      spread(items, plot.y - 10, plot.y + plot.h);
      const lx = uStart + uSpan + (percent ? 36 : 6);
      for (const it of items) {
        const color = colorFor(chart, style, it.s, it.s.index);
        scene.rect(lx, it.at - 4, 3, 8, { fill: color });
        movable(chart, `series:${it.s.index}`, scene.text(lx + 6, it.at, seriesText(it.s), { align: 'left', hit: { kind: 'series', s: it.s.index } }));
      }
    } else {
      spread(items, plot.x, plot.x + plot.w);
      for (const it of items) {
        movable(chart, `series:${it.s.index}`, scene.text(it.at, plot.y - 1, seriesText(it.s), { valign: 'bottom', color: colorFor(chart, style, it.s, it.s.index), bold: true, hit: { kind: 'series', s: it.s.index } }));
      }
    }
  }

  // ---- 100% indicator ----
  if (percent && (options.hundredIndicator ?? true)) {
    const at = uStart + uSpan;
    if (!horizontal) {
      lineUV(at + 3, val(1), at + 8, val(1), {});
      scene.text(at + 10, val(1), '100%', { align: 'left', hit: { kind: 'hundred' } });
    } else {
      scene.text(val(1), plot.y + plot.h + 2, '100%', { valign: 'top' });
    }
  }

  legend.draw(plot);
  return anchors;
}

export function drawMarker(scene, shape, x, y, r, props) {
  if (shape === 'square') return scene.rect(x - r, y - r, 2 * r, 2 * r, props);
  if (shape === 'diamond') return scene.polygon([[x, y - r * 1.4], [x + r * 1.4, y], [x, y + r * 1.4], [x - r * 1.4, y]], props);
  if (shape === 'triangle') return scene.polygon([[x, y - r * 1.3], [x + r * 1.2, y + r], [x - r * 1.2, y + r]], props);
  return scene.ellipse(x, y, r, r, props);
}

/** Where a difference arrow is drawn: in a lane right of the chart or between columns. */
export function placement(annotation, order) {
  if (annotation.position === 'right' || annotation.position === 'between') return annotation.position;
  const a = order.indexOf(annotation.from?.cat);
  const b = order.indexOf(annotation.to?.cat);
  return Math.max(a, b) === order.length - 1 ? 'right' : 'between';
}

export function emptyState(ctx) {
  const { scene, frame } = ctx;
  scene.text(frame.x + frame.w / 2, frame.y + frame.h / 2, 'Add data in the datasheet to draw this chart', { color: '#8A8F98' });
  return null;
}

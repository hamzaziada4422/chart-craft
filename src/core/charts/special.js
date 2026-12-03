// Football field (valuation range) and butterfly (back-to-back bar) charts.

import { categoryData } from '../data.js';
import { parseNumber, niceTicks, formatPercent } from '../format.js';
import { textWidth, lineHeight, wrapText } from '../scene.js';
import { contrastText, seriesColor } from '../theme.js';
import { numberFormatter, tickFormatter, colorFor, movable, planLegend } from './common.js';
import { emptyState, drawMarker } from './cartesian.js';

/** Rows: Low, High, then any number of marker rows (e.g. Mid, Offer price). */
export function layoutFootball(ctx) {
  const { scene, chart, style, frame } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const data = categoryData(chart.sheet);
  if (data.series.length < 2 || !data.categories.length) return emptyState(ctx);
  const [low, high, ...markers] = data.series;
  const values = data.series.flatMap((s) => s.values).filter((v) => v != null);
  if (!values.length) return emptyState(ctx);
  const fmt = numberFormatter(options, values);

  const legend = planLegend(scene, options.legend ?? (markers.length ? 'bottom' : 'none'),
    markers.map((s, i) => ({ name: s.name, series: s.index, color: seriesColor(style, i + 2), kind: 'dot' })), frame);
  const { x, y, w, h } = legend.frame;
  const labelW = Math.min(w * 0.3, Math.max(...data.categories.map((c) => textWidth(c, size))) + 14);
  const refs = (options.annotations || []).filter((a) => a.type === 'valueline' && parseNumber(a.value) != null);
  const all = [...values, ...refs.map((a) => parseNumber(a.value))];
  const spanAll = Math.max(...all) - Math.min(...all) || 1;
  const lo = parseNumber(options.axis?.min);
  const hi = parseNumber(options.axis?.max);
  const floor = Math.min(...all) - spanAll * 0.15;
  const ticks = niceTicks(lo ?? (Math.min(...all) >= 0 ? Math.max(0, floor) : floor), hi ?? Math.max(...all) + spanAll * 0.1, 6);
  const min = lo ?? ticks[0];
  const max = hi ?? ticks.at(-1);
  const pad = Math.max(...values.map((v) => textWidth(fmt(v), size))) + 6;
  const plot = { x: x + labelW + pad, y: y + lineHeight(size) + 4, w: w - labelW - 2 * pad, h: h - 2 * lineHeight(size) - 14 };
  const X = (v) => plot.x + ((Math.max(min, Math.min(max, v)) - min) / (max - min || 1)) * plot.w;
  const band = plot.h / data.categories.length;
  const bh = Math.min(26, band * 0.6);

  for (const t of ticks.filter((v) => v >= min && v <= max)) {
    if (options.gridlines ?? true) scene.line(X(t), plot.y, X(t), plot.y + plot.h, { stroke: style.gridColor, sw: 0.5 });
    scene.text(X(t), plot.y + plot.h + 4, tickFormatter(options, ticks)(t), { valign: 'top' });
  }
  scene.line(plot.x, plot.y + plot.h, plot.x + plot.w, plot.y + plot.h, {});

  data.categories.forEach((name, ci) => {
    const cy = plot.y + band * ci + band / 2;
    scene.text(x + labelW - 4, cy, wrapText(name, size, labelW - 10, 2).join('\n'), { align: 'right', hit: { kind: 'category', c: ci } });
    const a = low.values[ci];
    const b = high.values[ci];
    if (a == null || b == null) return;
    const fill = colorFor(chart, style, low, 0, ci);
    scene.rect(X(Math.min(a, b)), cy - bh / 2, X(Math.max(a, b)) - X(Math.min(a, b)), bh, { fill, hit: { kind: 'segment', s: 0, c: ci } });
    if (options.showLabels ?? true) {
      movable(chart, `seg:0:${ci}`, scene.text(X(Math.min(a, b)) - 3, cy, fmt(Math.min(a, b)), { align: 'right', hit: { kind: 'segment', s: 0, c: ci } }));
      movable(chart, `seg:1:${ci}`, scene.text(X(Math.max(a, b)) + 3, cy, fmt(Math.max(a, b)), { align: 'left', hit: { kind: 'segment', s: 1, c: ci } }));
    }
    markers.forEach((s, i) => {
      const v = s.values[ci];
      if (v == null) return;
      const color = seriesColor(style, i + 2);
      drawMarker(scene, 'diamond', X(v), cy, 4.5, { fill: color, stroke: style.background, sw: 0.75, hit: { kind: 'segment', s: s.index, c: ci } });
      if (options.showMarkerLabels) {
        movable(chart, `seg:${s.index}:${ci}`, scene.text(X(v), cy, fmt(v), { color: contrastText(fill, style.textColor), bold: true }));
      }
    });
  });

  for (const a of refs) {
    const v = parseNumber(a.value);
    const color = a.color || style.lineColor;
    const hit = { kind: 'annotation', id: a.id };
    scene.line(X(v), plot.y, X(v), plot.y + plot.h, { stroke: color, sw: 1.25, dash: [5, 3], hit });
    const text = a.label ? a.label.replace('{value}', fmt(v)) : fmt(v);
    scene.text(X(v), plot.y - 1, text, { valign: 'bottom', color, bold: true, hit });
  }
  legend.draw(plot);
  return null;
}

/** First series grows to the left, second to the right, category names in the middle. */
export function layoutButterfly(ctx) {
  const { scene, chart, style, frame } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const data = categoryData(chart.sheet);
  if (data.series.length < 2 || !data.categories.length) return emptyState(ctx);
  const [left, right] = data.series;
  const values = [...left.values, ...right.values].filter((v) => v != null);
  if (!values.length) return emptyState(ctx);
  const fmt = numberFormatter(options, values);
  const max = parseNumber(options.axis?.max) ?? Math.max(...values.map(Math.abs));
  const midW = Math.min(frame.w * 0.3, Math.max(...data.categories.map((c) => textWidth(c, size))) + 20);
  const head = lineHeight(size) + 10;
  const pad = Math.max(...values.map((v) => textWidth(fmt(v), size))) + 6;
  const side = (frame.w - midW) / 2 - pad;
  const band = (frame.h - head) / data.categories.length;
  const bh = band / (1 + (options.gap ?? 50) / 100);
  const leftEdge = frame.x + pad + side;
  const rightEdge = leftEdge + midW;
  const sides = [
    { s: left, edge: leftEdge, dir: -1 },
    { s: right, edge: rightEdge, dir: 1 },
  ];
  for (const { s, edge, dir } of sides) {
    const color = colorFor(chart, style, s, s.index);
    scene.text(edge + (dir * side) / 2, frame.y + lineHeight(size) / 2, s.name, { bold: true, color, hit: { kind: 'series', s: s.index } });
    data.categories.forEach((_, ci) => {
      const v = s.values[ci];
      if (v == null) return;
      const len = (Math.min(Math.abs(v), max) / (max || 1)) * side;
      const y = frame.y + head + band * ci + (band - bh) / 2;
      const fill = colorFor(chart, style, s, s.index, ci);
      const hit = { kind: 'segment', s: s.index, c: ci };
      scene.rect(edge, y, dir * len, bh, { fill, hit });
      if (options.showLabels ?? true) {
        const total = s.values.reduce((a, b) => a + (b || 0), 0);
        const label = options.labelContent === 'percent' ? formatPercent(v / total, 0) : fmt(v);
        movable(chart, `seg:${s.index}:${ci}`, scene.text(edge + dir * (len + 3), y + bh / 2, label, { align: dir < 0 ? 'right' : 'left', hit }));
      }
    });
    scene.line(edge, frame.y + head, edge, frame.y + frame.h, { sw: 1 });
  }
  data.categories.forEach((name, ci) => {
    scene.text(leftEdge + midW / 2, frame.y + head + band * ci + band / 2, wrapText(name, size, midW - 8, 2).join('\n'), { hit: { kind: 'category', c: ci } });
  });
  return null;
}

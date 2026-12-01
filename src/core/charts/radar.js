// Radar (spider) charts: categories are spokes, each series is a polygon.

import { categoryData } from '../data.js';
import { niceTicks, parseNumber } from '../format.js';
import { textWidth, lineHeight, wrapText } from '../scene.js';
import { numberFormatter, tickFormatter, colorFor, seriesOptions, movable, planLegend } from './common.js';
import { emptyState, drawMarker } from './cartesian.js';

export function layoutRadar(ctx) {
  const { scene, chart, style } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const data = categoryData(chart.sheet);
  const n = data.categories.length;
  const values = data.series.flatMap((s) => s.values).filter((v) => v != null);
  if (n < 3 || !values.length) return emptyState(ctx);
  const fmt = numberFormatter(options, values);
  const legend = planLegend(scene, options.legend ?? (data.series.length > 1 ? 'right' : 'none'),
    data.series.map((s) => ({ name: s.name, series: s.index, color: colorFor(chart, style, s, s.index), kind: options.filled ? 'box' : 'line' })), ctx.frame);
  const { x, y, w, h } = legend.frame;
  const ticks = niceTicks(Math.min(0, ...values), Math.max(...values), 4);
  const min = parseNumber(options.axis?.min) ?? ticks[0];
  let max = parseNumber(options.axis?.max) ?? ticks.at(-1);
  if (max <= min) max = min + 1;
  const tickText = tickFormatter(options, niceTicks(min, max, 4));
  const labelW = Math.min(w * 0.22, Math.max(...data.categories.map((c) => textWidth(c, size))) + 6);
  const r = Math.max(20, Math.min(w / 2 - labelW - 8, h / 2 - lineHeight(size) - 8));
  const cx = x + w / 2;
  const cy = y + h / 2;
  const angle = (i) => (i / n) * Math.PI * 2;
  const at = (i, v) => {
    const d = (Math.max(0, Math.min(1, (v - min) / (max - min)))) * r;
    return [cx + d * Math.sin(angle(i)), cy - d * Math.cos(angle(i))];
  };
  for (const t of niceTicks(min, max, 4).filter((v) => v > min && v <= max)) {
    if (options.gridlines === false) break;
    scene.polygon(data.categories.map((_, i) => at(i, t)), { fill: 'none', stroke: style.gridColor, sw: 0.6 });
    if (options.axis?.show ?? true) scene.text(cx + 3, at(0, t)[1], tickText(t), { align: 'left', size: size * 0.82, color: '#6B7280' });
  }
  data.categories.forEach((name, i) => {
    const [ex, ey] = at(i, max);
    scene.line(cx, cy, ex, ey, { stroke: style.gridColor, sw: 0.6 });
    const s = Math.sin(angle(i));
    const c = Math.cos(angle(i));
    const align = Math.abs(s) < 0.2 ? 'center' : s > 0 ? 'left' : 'right';
    scene.text(ex + s * 6, ey - c * 8, wrapText(name, size, labelW, 2).join('\n'), {
      align, valign: Math.abs(s) < 0.2 ? (c > 0 ? 'bottom' : 'top') : 'middle', hit: { kind: 'category', c: i },
    });
  });
  for (const s of data.series) {
    const color = colorFor(chart, style, s, s.index);
    if (color === 'none') continue;
    const pts = data.categories.map((_, i) => at(i, s.values[i] ?? min));
    const hit = { kind: 'series', s: s.index };
    if (options.filled) scene.polygon(pts, { fill: color, stroke: color, sw: 1.5, opacity: 0.45, hit });
    else scene.polygon(pts, { fill: 'none', stroke: color, sw: seriesOptions(chart, s).width ?? 2, hit });
    pts.forEach((p, i) => {
      if (s.values[i] == null) return;
      const point = { kind: 'segment', s: s.index, c: i };
      if (options.markers ?? !options.filled) drawMarker(scene, 'circle', p[0], p[1], 2.5, { fill: color, hit: point });
      const opt = options.pointOpts?.[`${s.index}:${i}`] || {};
      if ((options.showLabels && !opt.hideLabel) || opt.showLabel) {
        movable(chart, `seg:${s.index}:${i}`, scene.text(p[0], p[1] - 5, opt.text || fmt(s.values[i]), { valign: 'bottom', color: style.textColor, hit: point }));
      }
    });
  }
  legend.draw({ y: cy - r });
  return null;
}

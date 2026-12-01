// Scatter and bubble charts with collision-aware point labels.

import { pointData } from '../data.js';
import { niceTicks, parseNumber } from '../format.js';
import { linearRegression } from '../calc.js';
import { textWidth, lineHeight } from '../scene.js';
import { seriesColor } from '../theme.js';
import { numberFormatter, tickFormatter, movable, planLegend } from './common.js';
import { emptyState, drawMarker } from './cartesian.js';

const overlaps = (a, b) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

function domain(values, userMin, userMax) {
  let lo = Math.min(...values);
  let hi = Math.max(...values);
  const pad = (hi - lo || Math.abs(hi) || 1) * 0.08;
  lo = lo >= 0 && lo - pad < (hi - lo) * 0.5 ? 0 : lo - pad;
  hi += pad;
  const ticks = niceTicks(lo, hi, 6);
  const min = parseNumber(userMin) ?? ticks[0];
  let max = parseNumber(userMax) ?? ticks.at(-1);
  if (max <= min) max = min + 1;
  return { min, max, ticks: niceTicks(min, max, 6).filter((t) => t >= min - 1e-9 && t <= max + 1e-9) };
}

export function layoutScatter(ctx) {
  const { scene, chart, style } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const bubble = chart.type === 'bubble';
  const data = pointData(chart.sheet);
  const { points } = data;
  if (!points.length) return emptyState(ctx);
  const fx = numberFormatter({ numberFormat: options.xFormat }, points.map((p) => p.x));
  const fy = numberFormatter({ numberFormat: options.numberFormat }, points.map((p) => p.y));

  const groups = [...new Set(points.map((p) => p.group).filter(Boolean))];
  const legend = planLegend(scene, options.legend ?? (groups.length > 1 ? 'top' : 'none'),
    groups.map((g, i) => ({ name: g, series: i, color: seriesColor(style, i), kind: 'dot' })), ctx.frame);
  const { x, y, w, h } = legend.frame;

  const dx = domain(points.map((p) => p.x), options.xAxis?.min, options.xAxis?.max);
  const dy = domain(points.map((p) => p.y), options.axis?.min, options.axis?.max);
  const tx = tickFormatter({ numberFormat: options.xFormat }, dx.ticks);
  const ty = tickFormatter(options, dy.ticks);
  const yLabelW = Math.max(...dy.ticks.map((t) => textWidth(ty(t), size))) + 8;
  const plot = {
    x: x + yLabelW,
    y: y + lineHeight(size) + 8,
    w: w - yLabelW - 16,
    h: h - lineHeight(size) * 3 - 16,
  };
  const X = (v) => plot.x + ((v - dx.min) / (dx.max - dx.min)) * plot.w;
  const Y = (v) => plot.y + plot.h - ((v - dy.min) / (dy.max - dy.min)) * plot.h;

  if (options.gridlines) {
    for (const t of dy.ticks) scene.line(plot.x, Y(t), plot.x + plot.w, Y(t), { stroke: style.gridColor, sw: 0.5 });
    for (const t of dx.ticks) scene.line(X(t), plot.y, X(t), plot.y + plot.h, { stroke: style.gridColor, sw: 0.5 });
  }
  const axisX = dy.min <= 0 && dy.max >= 0 ? Y(0) : plot.y + plot.h;
  const axisY = dx.min <= 0 && dx.max >= 0 ? X(0) : plot.x;
  scene.line(plot.x, axisX, plot.x + plot.w, axisX, {});
  scene.line(axisY, plot.y, axisY, plot.y + plot.h, {});
  for (const t of dx.ticks) {
    scene.line(X(t), plot.y + plot.h, X(t), plot.y + plot.h + 3, {});
    scene.text(X(t), plot.y + plot.h + 5, tx(t), { valign: 'top' });
  }
  for (const t of dy.ticks) {
    scene.line(plot.x - 3, Y(t), plot.x, Y(t), {});
    scene.text(plot.x - 6, Y(t), ty(t), { align: 'right' });
  }
  scene.text(x, y, options.axis?.title || data.yName, { align: 'left', valign: 'top', bold: true });
  scene.text(plot.x + plot.w, y + h, options.xAxis?.title || data.xName, { align: 'right', valign: 'bottom', bold: true });

  // partition and mean lines
  const mean = (key) => points.reduce((a, p) => a + p[key], 0) / points.length;
  const px = options.meanLines ? mean('x') : parseNumber(options.partition?.x);
  const py = options.meanLines ? mean('y') : parseNumber(options.partition?.y);
  if (px != null && px >= dx.min && px <= dx.max) {
    scene.line(X(px), plot.y, X(px), plot.y + plot.h, { dash: [5, 3], stroke: style.negative, sw: 0.9 });
    scene.text(X(px), plot.y - 1, `${options.meanLines ? 'Ø ' : ''}${fx(Number(px.toFixed(2)))}`, { valign: 'bottom', color: style.negative });
  }
  if (py != null && py >= dy.min && py <= dy.max) {
    scene.line(plot.x, Y(py), plot.x + plot.w, Y(py), { dash: [5, 3], stroke: style.negative, sw: 0.9 });
    scene.text(plot.x + plot.w, Y(py) - 2, `${options.meanLines ? 'Ø ' : ''}${fy(Number(py.toFixed(2)))}`, { align: 'right', valign: 'bottom', color: style.negative });
  }

  if (options.trendline) {
    const fit = linearRegression(points);
    if (fit) {
      const clip = [];
      const x0 = Math.min(...points.map((p) => p.x));
      const x1 = Math.max(...points.map((p) => p.x));
      for (let i = 0; i <= 100; i++) {
        const xv = x0 + ((x1 - x0) * i) / 100;
        const yv = fit.slope * xv + fit.intercept;
        if (yv >= dy.min && yv <= dy.max) clip.push([X(xv), Y(yv)]);
      }
      if (clip.length > 1) {
        const a = clip[0];
        const b = clip.at(-1);
        scene.line(a[0], a[1], b[0], b[1], { stroke: style.lineColor, sw: 1.25, dash: [6, 3] });
        scene.text(b[0], b[1] - 3, `R² = ${fit.r2.toFixed(2)}`, { align: 'right', valign: 'bottom' });
      }
    }
  }

  const maxSize = Math.max(0, ...points.map((p) => Math.abs(p.size || 0)));
  const maxR = Math.min(plot.w, plot.h) * (options.bubbleScale ?? 0.11);
  const radius = (p) => (bubble && maxSize ? Math.max(2, Math.sqrt(Math.abs(p.size || 0) / maxSize) * maxR) : 4);
  const placed = points.map((p) => {
    const r = radius(p);
    return { x: X(p.x) - r, y: Y(p.y) - r, w: 2 * r, h: 2 * r };
  });
  const shapes = ['circle', 'square', 'diamond', 'triangle'];
  if (options.connect) {
    for (const g of groups.length ? groups : ['']) {
      const run = points.filter((p) => p.group === g);
      if (run.length < 2) continue;
      const color = options.pointOpts?.[`0:${run[0].row - 1}`]?.color || seriesColor(style, Math.max(0, groups.indexOf(g)));
      scene.path(run.map((p, i) => [i ? 'L' : 'M', X(p.x), Y(p.y)]), { stroke: color, sw: 1.5 });
    }
  }
  const drawOrder = points.map((p, i) => i).sort((a, b) => radius(points[b]) - radius(points[a]));
  for (const i of drawOrder) {
    const p = points[i];
    const g = Math.max(0, groups.indexOf(p.group));
    const key = `0:${p.row - 1}`;
    const color = options.pointOpts?.[key]?.color || seriesColor(style, g);
    const hit = { kind: 'segment', s: 0, c: p.row - 1 };
    const shape = !bubble && options.shapesByGroup ? shapes[g % shapes.length] : 'circle';
    if (options.markers === false && !bubble) continue;
    drawMarker(scene, shape, X(p.x), Y(p.y), radius(p), {
      fill: color, stroke: style.background, sw: 0.75, opacity: bubble ? 0.82 : 1, hit,
    });
  }

  if (options.showLabels !== false) {
    const labels = [];
    const lh = lineHeight(size);
    points.forEach((p, i) => {
      const key = `0:${p.row - 1}`;
      const pointOpt = options.pointOpts?.[key] || {};
      if (pointOpt.hideLabel) return;
      let text = pointOpt.text || p.label;
      if (options.labelContent === 'xy') text = `${p.label} (${fx(p.x)}; ${fy(p.y)})`;
      if (options.labelContent === 'size' && p.size != null) text = `${p.label} ${p.size}`;
      if (!text) return;
      const r = radius(p);
      const tw = textWidth(text, size) + 3;
      const cx = X(p.x);
      const cy = Y(p.y);
      const options8 = [
        { x: cx + r + 2, y: cy - lh / 2 },
        { x: cx - r - 2 - tw, y: cy - lh / 2 },
        { x: cx - tw / 2, y: cy - r - lh - 1 },
        { x: cx - tw / 2, y: cy + r + 1 },
        { x: cx + r * 0.7, y: cy - r * 0.7 - lh },
        { x: cx - r * 0.7 - tw, y: cy - r * 0.7 - lh },
        { x: cx + r * 0.7, y: cy + r * 0.7 },
        { x: cx - r * 0.7 - tw, y: cy + r * 0.7 },
      ].map((o) => ({ ...o, w: tw, h: lh }));
      const cost = (box) => {
        let c = 0;
        for (const other of labels) if (overlaps(box, other)) c += 10;
        placed.forEach((m, j) => { if (j !== i && overlaps(box, m)) c += 3; });
        if (box.x < plot.x || box.x + box.w > x + w || box.y < y || box.y + box.h > plot.y + plot.h) c += 8;
        return c;
      };
      let best = options8[0];
      let bestCost = cost(best);
      for (const candidate of options8.slice(1)) {
        if (!bestCost) break;
        const c = cost(candidate);
        if (c < bestCost) { best = candidate; bestCost = c; }
      }
      labels.push(best);
      movable(chart, `seg:0:${p.row - 1}`, scene.text(best.x + best.w / 2, best.y + best.h / 2, text, { hit: { kind: 'segment', s: 0, c: p.row - 1 } }));
    });
  }
  if (bubble && maxSize) {
    scene.text(x, y + h, `Bubble area: ${data.sizeName}`, { align: 'left', valign: 'bottom', color: '#6B7280' });
  }
  legend.draw(plot);
  return null;
}

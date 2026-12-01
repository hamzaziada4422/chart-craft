// Pie and doughnut charts with automatic inside/outside label placement.

import { categoryData } from '../data.js';
import { formatPercent } from '../format.js';
import { arcCommands, textWidth, lineHeight } from '../scene.js';
import { contrastText, seriesColor } from '../theme.js';
import { numberFormatter, movable, planLegend, spread } from './common.js';
import { emptyState } from './cartesian.js';

/** Slices come from one series across categories, or several series in one column. */
export function pieSlices(sheet) {
  const data = categoryData(sheet);
  if (data.series.length > 1 && data.categories.length === 1) {
    return data.series.map((s, i) => ({ i, name: s.name, value: s.values[0] }));
  }
  return data.categories.map((name, i) => ({ i, name, value: data.series[0]?.values[i] ?? null }));
}

/** A doughnut with several data rows draws one ring per row (first row outermost). */
function ringSeries(sheet) {
  const data = categoryData(sheet);
  if (data.categories.length < 2) return [];
  return data.series.slice(1).filter((r) => r.values.some((v) => v > 0));
}

export function layoutPie(ctx) {
  const { scene, chart, style } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const slices = pieSlices(chart.sheet).filter((s) => s.value != null && s.value > 0);
  if (!slices.length) return emptyState(ctx);
  const rings = chart.type === 'doughnut' ? ringSeries(chart.sheet) : [];
  const total = slices.reduce((a, s) => a + s.value, 0);
  const fmt = numberFormatter(options, slices.map((s) => s.value));
  const content = options.labelContent || 'percent';
  const legendPosition = options.legend ?? 'none';
  const sliceColor = (s, ring = 0) => options.pointOpts?.[`${ring}:${s.i}`]?.color || seriesColor(style, s.i);

  const legend = planLegend(scene, legendPosition, slices.map((s) => ({
    name: s.name, series: s.i, color: sliceColor(s), kind: 'box',
  })), ctx.frame);
  const { x, y, w, h } = legend.frame;
  const named = legendPosition === 'none';

  const text = (s) => {
    const share = formatPercent(s.value / total, options.pctDecimals ?? 0);
    if (content === 'value') return fmt(s.value);
    if (content === 'both') return `${fmt(s.value)} (${share})`;
    return share;
  };

  const maxName = named ? Math.max(...slices.map((s) => textWidth(s.name, size))) : 0;
  const side = Math.min(w * 0.3, Math.max(maxName, 40) + 18);
  const cx = x + w / 2;
  const cy = y + h / 2;
  const r = Math.max(20, Math.min((w - 2 * side) / 2, h / 2 - lineHeight(size) - 6));
  const hole = chart.type === 'doughnut' ? options.hole ?? 0.58 : 0;
  const ringWidth = rings.length ? (r * (1 - hole)) / (rings.length + 1) : 0;
  const start = ((options.startAngle ?? 0) * Math.PI) / 180;

  let angle = start;
  const outside = [];
  for (const s of slices) {
    const a0 = angle;
    const a1 = angle + (s.value / total) * Math.PI * 2;
    angle = a1;
    const mid = (a0 + a1) / 2;
    const pointOpt = options.pointOpts?.[`0:${s.i}`] || {};
    const explode = pointOpt.explode ? r * 0.08 : 0;
    const ox = cx + explode * Math.sin(mid);
    const oy = cy - explode * Math.cos(mid);
    const outer = arcCommands(ox, oy, r, a0, a1);
    const hit = { kind: 'segment', s: 0, c: s.i };
    let cmds;
    const full = slices.length === 1;
    if (hole > 0) {
      const inner = arcCommands(ox, oy, rings.length ? r - ringWidth : r * hole, a1, a0);
      cmds = full
        ? [['M', ...outer.start], ...outer.cmds, ['Z'], ['M', ...inner.start], ...inner.cmds, ['Z']]
        : [['M', ...outer.start], ...outer.cmds, ['L', ...inner.start], ...inner.cmds, ['Z']];
    } else {
      cmds = full
        ? [['M', ...outer.start], ...outer.cmds, ['Z']]
        : [['M', ox, oy], ['L', ...outer.start], ...outer.cmds, ['Z']];
    }
    const fill = sliceColor(s);
    scene.path(cmds, { fill, stroke: fill === 'none' ? undefined : style.background, sw: 1, hit });

    if (fill === 'none' || pointOpt.hideLabel || options.showLabels === false) continue;
    const label = pointOpt.text || text(s);
    const labelR = rings.length ? r - ringWidth / 2 : hole > 0 ? r * (1 + hole) / 2 : r * 0.66;
    const chord = 2 * labelR * Math.sin(Math.min(Math.PI, a1 - a0) / 2);
    const room = rings.length ? ringWidth : hole > 0 ? r * (1 - hole) : r * 0.6;
    const fits = chord >= textWidth(label, size) * 0.95 && chord >= lineHeight(size) && room >= lineHeight(size);
    if (fits) {
      movable(chart, `seg:0:${s.i}`, scene.text(ox + labelR * Math.sin(mid), oy - labelR * Math.cos(mid), label, {
        color: contrastText(sliceColor(s), style.textColor), hit,
      }));
    }
    const outer2 = [named ? s.name : null, fits ? null : label].filter(Boolean).join(', ');
    if (outer2) outside.push({ s, mid, ox, oy, label: outer2, hit, key: fits ? `name:${s.i}` : `seg:0:${s.i}` });
  }

  rings.forEach((series, k) => {
    const ring = k + 1;
    const sum = series.values.reduce((a, v) => a + (v > 0 ? v : 0), 0);
    const outerR = r - ringWidth * ring;
    let a = start;
    slices.length && series.values.forEach((v, i) => {
      if (!(v > 0)) return;
      const end = a + (v / sum) * Math.PI * 2;
      const o = arcCommands(cx, cy, outerR, a, end);
      const n = arcCommands(cx, cy, outerR - ringWidth, end, a);
      const full = end - a > Math.PI * 2 - 1e-6;
      const fill = sliceColor({ i }, ring);
      scene.path(full ? [['M', ...o.start], ...o.cmds, ['Z'], ['M', ...n.start], ...n.cmds, ['Z']] : [['M', ...o.start], ...o.cmds, ['L', ...n.start], ...n.cmds, ['Z']],
        { fill, stroke: fill === 'none' ? undefined : style.background, sw: 1, hit: { kind: 'segment', s: ring, c: i } });
      a = end;
    });
  });

  for (const right of [true, false]) {
    const group = outside.filter((o) => (Math.sin(o.mid) >= 0) === right).map((o) => ({
      ...o, pos: o.oy - (r + 12) * Math.cos(o.mid), size: lineHeight(size) + 1,
    }));
    spread(group, y, y + h);
    for (const o of group) {
      const ax = o.ox + r * Math.sin(o.mid);
      const ay = o.oy - r * Math.cos(o.mid);
      const dy = o.at - cy;
      const reach = Math.sqrt(Math.max(0, (r + 12) ** 2 - dy * dy));
      const tx = cx + (right ? 1 : -1) * Math.max(reach, 8);
      scene.path([['M', ax, ay], ['L', tx - (right ? 3 : -3), o.at], ['L', tx, o.at]], { stroke: style.lineColor, sw: 0.5 });
      movable(chart, o.key, scene.text(tx + (right ? 2 : -2), o.at, o.label, { align: right ? 'left' : 'right', hit: o.hit }));
    }
  }

  if (hole > 0 && (options.showTotals ?? true)) {
    movable(chart, 'total:0', scene.text(cx, cy, fmt(total), { bold: true, size: size * 1.5, hit: { kind: 'total', c: 0 } }));
  }
  legend.draw({ y: cy - (slices.length * (lineHeight(size) + 4)) / 2 });
  return null;
}

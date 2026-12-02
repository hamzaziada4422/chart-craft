// Pieces shared by the chart layouts: options, label helpers and legends.

import { autoDecimals, formatNumber } from '../format.js';
import { textWidth, lineHeight } from '../scene.js';
import { contrastText, seriesColor } from '../theme.js';

export function numberFormatter(options, values) {
  // automatic decimals are worked out per label, so one 0.5 does not turn every 100 into 100.0
  const base = { ...(options.numberFormat || {}) };
  if (base.decimals == null) base.decimals = 'auto';
  return (v, extra) => formatNumber(v, { ...base, ...extra });
}

/** Axis labels get enough decimals to tell neighbouring ticks apart. */
export function tickFormatter(options, ticks) {
  const base = { ...(options.numberFormat || {}) };
  const needed = autoDecimals(ticks, base.scale || 1);
  base.decimals = base.decimals == null || base.decimals === 'auto' ? needed : Math.max(base.decimals, needed);
  const trim = options.numberFormat?.decimals != null && base.decimals === needed && needed === 0;
  return (v) => formatNumber(v, trim ? { ...base, decimals: 0 } : base);
}

export function colorFor(chart, style, series, si, ci) {
  const point = ci != null ? chart.options.pointOpts?.[`${si}:${ci}`] : null;
  return point?.color || chart.options.seriesOpts?.[series?.name]?.color || seriesColor(style, si);
}

export const seriesOptions = (chart, series) => chart.options.seriesOpts?.[series?.name] || {};

/** Apply a user's drag offset to a label and tag it so the editor can move it. */
export function movable(chart, key, item) {
  const off = chart.options.labelOffsets?.[key];
  if (off) {
    item.x += off[0];
    item.y += off[1];
  }
  item.labelKey = key;
  return item;
}

/** A centred label inside a filled box, only when it fits (or when forced). */
export function boxLabel(scene, chart, key, text, box, fill, { force = false, hit } = {}) {
  const size = scene.style.fontSize;
  const w = textWidth(text, size);
  const fits = box.w >= w + 1 && box.h >= size * 0.98;
  if (!fits && !force) return null;
  const color = fits ? contrastText(fill, scene.style.textColor) : scene.style.textColor;
  const item = scene.text(box.x + box.w / 2, box.y + box.h / 2, text, {
    color, hit, bg: fits ? undefined : scene.style.background,
  });
  return movable(chart, key, item);
}

/** Spread label centres so neighbours do not overlap. items: [{pos, size}] */
export function spread(items, min, max) {
  const sorted = [...items].sort((a, b) => a.pos - b.pos);
  let cursor = min;
  for (const it of sorted) {
    it.at = Math.max(it.pos, cursor + it.size / 2);
    cursor = it.at + it.size / 2;
  }
  cursor = max;
  for (let i = sorted.length - 1; i >= 0; i--) {
    const it = sorted[i];
    it.at = Math.min(it.at, cursor - it.size / 2);
    cursor = it.at - it.size / 2;
  }
  return items;
}

const SWATCH = 9;

/**
 * Reserve space for a legend and return {frame, draw()}.
 * entries: [{name, color, series, kind:'box'|'line'|'dot'}]
 */
export function planLegend(scene, position, entries, frame) {
  const size = scene.style.fontSize;
  const list = entries.filter((e) => e.name);
  if (!list.length || position === 'none' || position === 'series') return { frame, draw() {} };
  const itemW = (e) => SWATCH + 5 + textWidth(e.name, size) + 4;
  const marker = (e, x, cy) => {
    const hit = { kind: 'series', s: e.series };
    if (e.kind === 'line') {
      scene.line(x - 1, cy, x + SWATCH + 1, cy, { stroke: e.color, sw: 2.25, hit });
    } else if (e.kind === 'dot') {
      scene.ellipse(x + SWATCH / 2, cy, SWATCH / 2, SWATCH / 2, { fill: e.color, hit });
    } else scene.rect(x, cy - SWATCH / 2, SWATCH, SWATCH, { fill: e.color, hit });
  };
  const row = lineHeight(size) + 4;
  if (position === 'right') {
    const w = Math.min(frame.w * 0.35, Math.max(...list.map(itemW)) + 4);
    const x = frame.x + frame.w - w;
    return {
      frame: { ...frame, w: frame.w - w - 12 },
      draw(plot) {
        const top = plot ? plot.y : frame.y;
        list.forEach((e, i) => {
          const cy = top + row * i + row / 2;
          marker(e, x, cy);
          scene.text(x + SWATCH + 5, cy, e.name, { align: 'left', hit: { kind: 'series', s: e.series } });
        });
      },
    };
  }
  // top / bottom: flow entries into centred rows
  const rows = [[]];
  let used = 0;
  for (const e of list) {
    const w = itemW(e) + 12;
    if (used + w > frame.w && rows.at(-1).length) {
      rows.push([]);
      used = 0;
    }
    rows.at(-1).push(e);
    used += w;
  }
  const h = rows.length * row + 4;
  const top = position === 'top' ? frame.y : frame.y + frame.h - h + 4;
  return {
    frame: position === 'top' ? { ...frame, y: frame.y + h, h: frame.h - h } : { ...frame, h: frame.h - h },
    draw() {
      rows.forEach((entriesInRow, r) => {
        const total = entriesInRow.reduce((a, e) => a + itemW(e) + 12, -12);
        let x = frame.x + (frame.w - total) / 2;
        const cy = top + row * r + row / 2;
        for (const e of entriesInRow) {
          marker(e, x, cy);
          scene.text(x + SWATCH + 5, cy, e.name, { align: 'left', hit: { kind: 'series', s: e.series } });
          x += itemW(e) + 12;
        }
      });
    },
  };
}

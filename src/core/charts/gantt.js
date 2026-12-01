// Gantt charts: tasks, milestones, summary bars, progress and a calendar scale.

import { trimSheet } from '../data.js';
import { parseDate } from '../calc.js';
import { parseNumber } from '../format.js';
import { textWidth, lineHeight, wrapText } from '../scene.js';
import { seriesColor } from '../theme.js';
import { movable } from './common.js';
import { emptyState, drawMarker } from './cartesian.js';

const DAY = 86400000;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function ganttData(sheet) {
  const s = trimSheet(sheet);
  const head = (s[0] || []).map((c) => c.trim().toLowerCase());
  const find = (names, fallback) => {
    const i = head.findIndex((h) => names.includes(h));
    return i >= 0 ? i : fallback;
  };
  const cols = {
    task: find(['task', 'activity', 'name'], 0),
    start: find(['start', 'from', 'date'], 1),
    end: find(['end', 'to', 'finish'], 2),
    type: find(['type'], 3),
    owner: find(['owner', 'responsible', 'remark'], 4),
    progress: find(['progress', '% done', 'done'], 5),
  };
  const rows = [];
  for (let r = 1; r < s.length; r++) {
    const name = (s[r][cols.task] || '').trim();
    const start = parseDate(s[r][cols.start]);
    const end = parseDate(s[r][cols.end]);
    let kind = (s[r][cols.type] || '').trim().toLowerCase();
    if (!name && start == null) continue;
    if (!['task', 'milestone', 'group'].includes(kind)) kind = start != null && end == null ? 'milestone' : 'task';
    let progress = parseNumber(s[r][cols.progress]);
    if (progress != null && progress > 1) progress /= 100;
    rows.push({ r, name, start, end, kind, owner: (s[r][cols.owner] || '').trim(), progress });
  }
  // Summary rows without dates span the tasks that follow them.
  rows.forEach((row, i) => {
    if (row.kind !== 'group' || (row.start != null && row.end != null)) return;
    const children = [];
    for (let j = i + 1; j < rows.length && rows[j].kind !== 'group'; j++) children.push(rows[j]);
    const dates = children.flatMap((c) => [c.start, c.end]).filter((d) => d != null);
    if (dates.length) {
      row.start = Math.min(...dates);
      row.end = Math.max(...dates);
    }
  });
  return { rows, hasOwner: rows.some((r) => r.owner) };
}

function floorTo(t, unit) {
  const d = new Date(t);
  const y = d.getUTCFullYear();
  const m = d.getUTCMonth();
  if (unit === 'day') return Date.UTC(y, m, d.getUTCDate());
  if (unit === 'week') return Date.UTC(y, m, d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  if (unit === 'month') return Date.UTC(y, m, 1);
  if (unit === 'quarter') return Date.UTC(y, m - (m % 3), 1);
  return Date.UTC(y, 0, 1);
}

function advance(t, unit) {
  const d = new Date(t);
  const y = d.getUTCFullYear();
  const m = d.getUTCMonth();
  if (unit === 'day') return t + DAY;
  if (unit === 'week') return t + 7 * DAY;
  if (unit === 'month') return Date.UTC(y, m + 1, 1);
  if (unit === 'quarter') return Date.UTC(y, m + 3, 1);
  return Date.UTC(y + 1, 0, 1);
}

export function isoWeek(t) {
  const d = new Date(t);
  const thursday = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate() + 3 - ((d.getUTCDay() + 6) % 7)));
  const jan4 = Date.UTC(thursday.getUTCFullYear(), 0, 4);
  const first = new Date(jan4);
  const week1 = jan4 - ((first.getUTCDay() + 6) % 7) * DAY;
  return 1 + Math.round((floorTo(thursday.getTime(), 'week') - week1) / (7 * DAY));
}

const tickLabel = (t, unit) => {
  const d = new Date(t);
  if (unit === 'day') return String(d.getUTCDate());
  if (unit === 'week') return `W${isoWeek(t)}`;
  if (unit === 'month') return MONTHS[d.getUTCMonth()];
  if (unit === 'quarter') return `Q${Math.floor(d.getUTCMonth() / 3) + 1}`;
  return String(d.getUTCFullYear());
};

export const shortDate = (t) => `${new Date(t).getUTCDate()} ${MONTHS[new Date(t).getUTCMonth()]}`;

export function layoutGantt(ctx) {
  const { scene, chart, style, frame } = ctx;
  const { options } = chart;
  const gantt = options.gantt || {};
  const size = style.fontSize;
  const { rows, hasOwner } = ganttData(chart.sheet);
  const dates = rows.flatMap((r) => [r.start, r.end]).filter((d) => d != null);
  if (!rows.length || !dates.length) return emptyState(ctx);

  const first = parseDate(gantt.from) ?? Math.min(...dates);
  const lastRaw = parseDate(gantt.to) ?? Math.max(...dates);
  const span = (lastRaw - first) / DAY + 1;
  const unit = gantt.unit && gantt.unit !== 'auto' ? gantt.unit
    : span <= 35 ? 'day' : span <= 140 ? 'week' : span <= 800 ? 'month' : span <= 2200 ? 'quarter' : 'year';
  const upper = { day: 'month', week: 'month', month: 'year', quarter: 'year', year: null }[unit];
  const t0 = floorTo(first, unit);
  const t1 = advance(floorTo(lastRaw, unit), unit);

  const labelW = Math.min(frame.w * 0.3, Math.max(60, ...rows.map((r) => textWidth(r.name, size, r.kind === 'group') + (r.kind === 'group' ? 0 : 10))) + 12);
  const ownerW = hasOwner ? Math.min(frame.w * 0.16, Math.max(textWidth('Owner', size, true), ...rows.map((r) => textWidth(r.owner, size))) + 14) : 0;
  const headerH = (upper ? 2 : 1) * (lineHeight(size) + 4);
  const plot = { x: frame.x + labelW, y: frame.y + headerH, w: frame.w - labelW - ownerW, h: frame.h - headerH };
  const X = (t) => plot.x + ((t - t0) / (t1 - t0)) * plot.w;
  const rowH = Math.min(gantt.rowHeight || 28, plot.h / rows.length);
  const bottom = plot.y + rowH * rows.length;

  rows.forEach((row, i) => {
    if ((gantt.banding ?? true) && i % 2 === 0) scene.rect(frame.x, plot.y + i * rowH, frame.w, rowH, { fill: '#F4F5F7', hit: { kind: 'row', c: row.r - 1 } });
  });
  if ((gantt.weekends ?? true) && (unit === 'day' || unit === 'week') && span < 120) {
    for (let t = floorTo(t0, 'week') + 5 * DAY; t < t1; t += 7 * DAY) {
      const a = Math.max(t, t0);
      const b = Math.min(t + 2 * DAY, t1);
      if (b > a) scene.rect(X(a), plot.y, X(b) - X(a), bottom - plot.y, { fill: '#E4E6EA', opacity: 0.7 });
    }
  }

  const tier = (u, top, h) => {
    let previousRight = -Infinity;
    for (let t = floorTo(t0, u); t < t1; t = advance(t, u)) {
      const a = Math.max(t, t0);
      const b = Math.min(advance(t, u), t1);
      if (b <= a) continue;
      const left = X(a);
      const right = X(b);
      scene.line(left, top, left, top + h, { stroke: style.gridColor, sw: 0.75 });
      if (u === unit) scene.line(left, plot.y, left, bottom, { stroke: style.gridColor, sw: 0.4 });
      let label = tickLabel(t, u);
      if (u === 'month' && unit !== 'month') label = `${label} ${new Date(t).getUTCFullYear()}`;
      const tw = textWidth(label, size) + 2;
      if (tw > right - left) label = tickLabel(t, u);
      const need = textWidth(label, size) + 2;
      const mid = (left + right) / 2;
      if (need <= right - left + 0.5 && mid - need / 2 >= previousRight) {
        scene.text(mid, top + h / 2, label, { bold: u !== unit });
        previousRight = mid + need / 2 + 2;
      }
    }
  };
  if (upper) {
    tier(upper, frame.y, headerH / 2);
    scene.line(plot.x, frame.y + headerH / 2, plot.x + plot.w, frame.y + headerH / 2, { stroke: style.gridColor });
    tier(unit, frame.y + headerH / 2, headerH / 2);
  } else tier(unit, frame.y, headerH);
  scene.line(frame.x, plot.y, frame.x + frame.w, plot.y, { sw: 1 });
  scene.line(frame.x, bottom, frame.x + frame.w, bottom, { sw: 0.75 });
  scene.line(plot.x + plot.w, frame.y, plot.x + plot.w, bottom, { stroke: style.gridColor });
  if (hasOwner) scene.text(plot.x + plot.w + 8, frame.y + headerH / 2, 'Owner', { align: 'left', bold: true });

  let group = -1;
  rows.forEach((row, i) => {
    if (row.kind === 'group') group++;
    const cy = plot.y + i * rowH + rowH / 2;
    const hit = { kind: 'segment', s: 0, c: row.r - 1 };
    const color = options.pointOpts?.[`0:${row.r - 1}`]?.color || seriesColor(style, gantt.colorByGroup ? Math.max(0, group) : row.kind === 'group' ? 0 : 1);
    scene.text(frame.x + (row.kind === 'group' || group < 0 ? 4 : 14), cy, wrapText(row.name, size, labelW - 18, rowH > 2 * lineHeight(size) ? 2 : 1).join('\n'), {
      align: 'left', bold: row.kind === 'group', hit,
    });
    if (row.owner) scene.text(plot.x + plot.w + 8, cy, row.owner, { align: 'left', hit });
    if (row.start == null) return;
    const clip = (t) => Math.max(plot.x, Math.min(plot.x + plot.w, X(t)));
    if (row.kind === 'milestone') {
      const mx = clip(row.start + DAY / 2);
      drawMarker(scene, 'diamond', mx, cy, Math.min(5, rowH * 0.22), { fill: options.pointOpts?.[`0:${row.r - 1}`]?.color || style.negative, hit });
      if (gantt.dateLabels ?? true) {
        const label = shortDate(row.start);
        const right = mx + 9 + textWidth(label, size) < plot.x + plot.w;
        movable(chart, `seg:0:${row.r - 1}`, scene.text(mx + (right ? 9 : -9), cy, label, { align: right ? 'left' : 'right', hit }));
      }
      return;
    }
    const end = (row.end ?? row.start) + DAY; // the end date is inclusive
    const a = clip(row.start);
    const b = clip(end);
    if (b <= a) return;
    if (row.kind === 'group') {
      const th = Math.min(5, rowH * 0.2);
      scene.rect(a, cy - th, b - a, th, { fill: style.total, hit });
      scene.polygon([[a, cy], [a, cy + th], [a + th, cy]], { fill: style.total });
      scene.polygon([[b, cy], [b, cy + th], [b - th, cy]], { fill: style.total });
    } else {
      const bh = rowH * 0.5;
      const done = row.progress != null ? Math.max(0, Math.min(1, row.progress)) : null;
      scene.rect(a, cy - bh / 2, b - a, bh, { fill: done == null ? color : '#FFFFFF', stroke: color, sw: 0.9, hit });
      if (done) scene.rect(a, cy - bh / 2, (b - a) * done, bh, { fill: color, hit });
      if (gantt.dateLabels) {
        const label = `${shortDate(row.start)} – ${shortDate(end - DAY)}`;
        const right = b + 4 + textWidth(label, size) < plot.x + plot.w;
        movable(chart, `seg:0:${row.r - 1}`, scene.text(right ? b + 4 : a - 4, cy, label, { align: right ? 'left' : 'right', hit }));
      }
    }
  });

  const todaySetting = gantt.today;
  if (todaySetting && todaySetting !== 'off') {
    const now = todaySetting === 'auto' ? floorTo(ctx.now ?? Date.now(), 'day') : parseDate(todaySetting);
    if (now != null && now >= t0 && now < t1) {
      const tx = X(now + DAY / 2);
      scene.line(tx, plot.y, tx, bottom, { stroke: style.negative, sw: 1.5, dash: [4, 2] });
      scene.text(tx, bottom + 2, 'Today', { valign: 'top', color: style.negative, bold: true });
    }
  }
  return null;
}

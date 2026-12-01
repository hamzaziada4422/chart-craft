// Sunburst: hierarchical shares as concentric rings.
// Datasheet: one row per leaf — Level 1 | Level 2 | … | Value.

import { trimSheet } from '../data.js';
import { parseNumber, formatPercent } from '../format.js';
import { arcCommands, textWidth, lineHeight } from '../scene.js';
import { contrastText, seriesColor } from '../theme.js';
import { numberFormatter, movable } from './common.js';
import { emptyState } from './cartesian.js';

export function sunburstTree(sheet) {
  const s = trimSheet(sheet);
  const depth = (s[0]?.length || 0) - 1;
  const root = { name: '', value: 0, children: [], rows: [] };
  if (depth < 1) return { root, depth: 0 };
  let used = 0;
  let previous = [];
  for (let r = 1; r < s.length; r++) {
    const value = parseNumber(s[r][depth]);
    if (value == null || value <= 0) continue;
    let node = root;
    root.value += value;
    const path = [];
    for (let level = 0; level < depth; level++) {
      // a blank parent cell repeats the one above, as in a merged spreadsheet cell
      const own = s[r][level].trim();
      const restBlank = s[r].slice(level, depth).every((c) => !c.trim());
      if (!own && restBlank) break;
      const name = own || previous[level] || '';
      if (!name) break;
      path.push(name);
      let child = node.children.find((c) => c.name === name);
      if (!child) {
        child = { name, value: 0, children: [], row: r };
        node.children.push(child);
      }
      child.value += value;
      node = child;
      used = Math.max(used, level + 1);
    }
    previous = path;
  }
  return { root, depth: used };
}

export function layoutSunburst(ctx) {
  const { scene, chart, style, frame } = ctx;
  const { options } = chart;
  const size = style.fontSize;
  const { root, depth } = sunburstTree(chart.sheet);
  if (!root.value || !depth) return emptyState(ctx);
  const fmt = numberFormatter(options, [root.value]);
  const r = Math.max(30, Math.min(frame.w, frame.h) / 2 - 4);
  const cx = frame.x + frame.w / 2;
  const cy = frame.y + frame.h / 2;
  const hole = r * (options.hole ?? 0.24);
  const ring = (r - hole) / depth;
  const draw = (nodes, level, a0, total, branch) => {
    let a = a0;
    nodes.forEach((node, i) => {
      const span = (node.value / total.value) * total.span;
      const index = branch ?? i;
      const color = options.pointOpts?.[`0:${node.row - 1}:${level}`]?.color || seriesColor(style, index);
      const inner = hole + ring * level;
      const outer = inner + ring;
      const end = a + span;
      const full = span > Math.PI * 2 - 1e-6;
      const o = arcCommands(cx, cy, outer, a, end);
      const n = arcCommands(cx, cy, inner, end, a);
      const cmds = full
        ? [['M', ...o.start], ...o.cmds, ['Z'], ['M', ...n.start], ...n.cmds, ['Z']]
        : [['M', ...o.start], ...o.cmds, ['L', ...n.start], ...n.cmds, ['Z']];
      const opacity = Math.max(0.45, 1 - level * 0.22);
      const hit = { kind: 'segment', s: 0, c: node.row - 1 };
      scene.path(cmds, { fill: color, stroke: style.background, sw: 1, opacity, hit });
      const mid = a + span / 2;
      const lr = (inner + outer) / 2;
      const label = options.labelContent === 'percent' ? formatPercent(node.value / root.value, 0)
        : options.labelContent === 'value' ? fmt(node.value) : node.name;
      const chord = 2 * lr * Math.sin(Math.min(Math.PI, span) / 2);
      if (options.showLabels !== false && textWidth(label, size) <= Math.max(chord, 0) && chord >= lineHeight(size) && textWidth(label, size) <= ring * 1.9) {
        movable(chart, `sun:${node.row}:${level}`, scene.text(cx + lr * Math.sin(mid), cy - lr * Math.cos(mid), label, {
          color: opacity > 0.7 ? contrastText(color, style.textColor) : style.textColor, hit,
        }));
      }
      if (node.children.length) draw(node.children, level + 1, a, { value: node.value, span }, index);
      a = end;
    });
  };
  draw(root.children, 0, 0, { value: root.value, span: Math.PI * 2 }, null);
  if (options.showTotals ?? true) scene.text(cx, cy, fmt(root.value), { bold: true, size: size * 1.2, hit: { kind: 'total', c: 0 } });
  return null;
}

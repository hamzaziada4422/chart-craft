// Edits made directly on the slide. PowerPoint tells an add-in nothing about
// mouse actions, but the slide's XML shows the result, so we compare what is
// there with what we drew and fold the differences back into the chart's data:
//   retyped value   -> datasheet cell        retyped name -> category or series
//   new fill colour -> colour of that item   moved label  -> label offset
//   deleted label   -> hidden label          deleted arrow or note -> removed

import { parseXml, child, children, find } from '../import/xml.js';
import { parseNumber } from '../format.js';
import { categoryData, normalizeSheet } from '../data.js';
import { renderSlide } from '../project.js';
import { targetAt, retarget } from '../targets.js';

const EMU = 12700;
const MARK = / ·cc:([\w-]+):(\d+)$/;

export const partSuffix = (chartId, index) => ` ·cc:${chartId}:${index}`;

/** Which chart and which drawn item a shape name refers to. */
export function parseShapeName(name) {
  const m = MARK.exec(name || '');
  return m ? { chartId: m[1], index: Number(m[2]) } : null;
}

/** Position, text and fill of every marked shape inside a group's XML. */
export function shapeFacts(groupSource) {
  const out = new Map();
  const doc = parseXml(groupSource);
  const walk = (node) => {
    for (const el of node.children) {
      if (!['sp', 'cxnSp', 'pic', 'grpSp'].includes(el.name)) continue;
      const props = el.children.find((c) => /^nv/.test(c.name));
      const mark = parseShapeName(child(props, 'cNvPr')?.attrs.name);
      if (mark) {
        const spPr = child(el, 'spPr');
        const off = find(child(spPr, 'xfrm'), 'off');
        const ext = find(child(spPr, 'xfrm'), 'ext');
        const color = child(spPr, 'solidFill')?.children[0];
        const text = children(child(el, 'txBody'), 'p')
          .map((p) => p.children.filter((r) => ['r', 'fld', 'br'].includes(r.name)).map((r) => (r.name === 'br' ? '\n' : child(r, 't')?.text || '')).join(''))
          .join('\n').replace(/\u000b/g, '\n').trim();
        const attrs = child(spPr, 'xfrm')?.attrs || {};
        out.set(mark.index, {
          flip: [attrs.flipH === '1', attrs.flipV === '1'],
          rot: Number(attrs.rot || 0) / 60000,
          box: off && ext ? [off.attrs.x / EMU, off.attrs.y / EMU, ext.attrs.cx / EMU, ext.attrs.cy / EMU].map((v) => Math.round(v * 100) / 100) : null,
          text,
          fill: color ? `${color.name === 'schemeClr' ? 'scheme:' : ''}${color.attrs.val}` : '',
        });
      }
      if (el.name === 'grpSp') walk(el);
    }
  };
  walk(doc.children.find((c) => c.name === 'grpSp') || doc);
  return out;
}

/**
 * Tail and head of a line: [x1, y1, x2, y2]. PowerPoint may store a line that points left and up as a
 * half-turn rotation instead of two flips, so flips and rotation are both applied, about the box's centre.
 */
function ends({ box, flip = [], rot = 0 }) {
  if (!box) return null;
  const [x, y, w, h] = box;
  const cx = x + w / 2;
  const cy = y + h / 2;
  let points = [[x, y], [x + w, y + h]].map(([px, py]) => [flip[0] ? 2 * cx - px : px, flip[1] ? 2 * cy - py : py]);
  if (rot) {
    const a = (rot * Math.PI) / 180;
    points = points.map(([px, py]) => [cx + (px - cx) * Math.cos(a) - (py - cy) * Math.sin(a), cy + (px - cx) * Math.sin(a) + (py - cy) * Math.cos(a)]);
  }
  return [...points[0], ...points[1]].map((v) => Math.round(v * 100) / 100);
}

/** An arrow dragged on the slide: reattach its ends to the columns they now touch. */
function movedArrow(chart, annotation, before, after, only = null) {
  const project = { style: {}, slides: [{ charts: [chart] }] };
  const anchors = renderSlide(project, 0).anchors[chart.id];
  if (!anchors) return false;
  let changed = false;
  let snappedBack = false;
  const along = anchors.horizontal ? 1 : 0;
  for (const [end, k] of only || [['tail', 0], ['head', 2]]) {
    if (Math.hypot(after[k] - before[k], after[k + 1] - before[k + 1]) <= 3) continue;
    // a difference arrow sitting in the side lane only slides sideways
    const level = annotation.type === 'diff' && annotation.kind !== 'top';
    const target = targetAt(anchors, after[k], after[k + 1], { level, slack: 2 });
    const patch = retarget(annotation, end, target);
    if (patch && Object.entries(patch).some(([key, value]) => JSON.stringify(annotation[key]) !== JSON.stringify(value))) {
      Object.assign(annotation, patch);
      changed = true;
    } else {
      // dropped where no column is, or back on its own column: redraw so the arrow snaps back into place
      snappedBack = true;
    }
  }
  if (!changed && !only && annotation.type === 'diff') {
    const shift = ((after[along] - before[along]) + (after[along + 2] - before[along + 2])) / 2;
    if (Math.abs(shift) > 3) {
      annotation.offset = Math.round(((annotation.offset || 0) + shift) * 10) / 10;
      changed = true;
    }
  } else if (changed) delete annotation.offset;
  return changed || snappedBack;
}

/** The record kept with the chart: only items a person could meaningfully edit. */
export function describeParts(items, facts) {
  const parts = [];
  items.forEach((item, index) => {
    if (!item.hit && !item.labelKey) return;
    const f = facts.get(index);
    if (!f) return;
    parts.push({
      i: index, t: item.t, ...(item.hit ? { h: item.hit } : {}), ...(item.labelKey ? { l: item.labelKey } : {}),
      b: f.box, ...(item.t === 'text' ? { s: f.text } : {}), ...(f.fill ? { f: f.fill } : {}),
      ...(item.arrowEnd || item.anchorEnd ? { a: 1, p: ends(f) } : {}),
      ...(item.anchorEnd ? { ae: item.anchorEnd, ak: item.anchorAt } : {}),
    });
  });
  return parts;
}

const stripAffixes = (text, format = {}) => {
  let s = String(text).trim();
  for (const affix of [format.prefix, format.suffix]) if (affix) s = s.split(affix).join('');
  return s.trim();
};

/** The datasheet cell behind a drawn item, as [row, column], or null. */
export function cellFor(chart, hit) {
  const sheet = normalizeSheet(chart.sheet);
  const { type } = chart;
  if (!hit || hit.c == null && hit.s == null) return null;
  if (['scatter', 'bubble', 'gantt', 'sunburst'].includes(type)) return hit.c != null && sheet[hit.c + 1] ? [hit.c + 1, 0] : null;
  const data = categoryData(sheet, { widthRow: type === 'mekkoUnit' });
  if (type === 'pie' || type === 'doughnut') {
    if (hit.c == null) return null;
    const row = data.series[hit.s ?? 0]?.row;
    return row == null ? null : [row, hit.c + 1];
  }
  if (hit.kind === 'category') return hit.c != null ? [0, hit.c + 1] : null;
  const row = data.series[hit.s]?.row;
  if (row == null) return null;
  if (hit.kind === 'series') return [row, 0];
  return hit.c != null ? [row, hit.c + 1] : null;
}

/**
 * @param payload   the data stored with the chart (chart, parts)
 * @param shapes    Map from shapeFacts() describing the group as it is now
 * @returns {{chart: object, changes: string[]}} a corrected copy of the chart
 */
export function readEdits(payload, shapes) {
  const chart = JSON.parse(JSON.stringify(payload.chart));
  const changes = [];
  const options = (chart.options ||= {});
  const parts = payload.parts || [];
  // a group whose shapes lost their marks (ungrouped, regrouped) is left alone
  if (!parts.length || !shapes?.size) return { chart, changes };
  chart.sheet = normalizeSheet(chart.sheet);
  const point = (hit) => {
    const key = `${hit.s ?? 0}:${hit.c}`;
    options.pointOpts ||= {};
    return (options.pointOpts[key] ||= {});
  };
  const annotation = (id) => options.annotations?.find((a) => a.id === id);
  const gone = new Set();

  for (const part of parts) {
    const now = shapes.get(part.i);
    const hit = part.h || {};
    if (!now) {
      if (hit.kind === 'annotation') gone.add(hit.id);
      else if (part.t === 'text' && hit.kind === 'segment') { point(hit).hideLabel = true; changes.push('Label hidden'); }
      continue;
    }

    // ---- text ----
    if (part.t === 'text' && now.text !== part.s) {
      const value = now.text;
      if (hit.kind === 'annotation') {
        const a = annotation(hit.id);
        if (a?.type === 'text') a.text = value;
        else if (a) a.label = value;
        if (a) changes.push('Annotation text changed');
      } else if (hit.kind === 'category' || hit.kind === 'series') {
        const cell = cellFor(chart, hit);
        const name = value.split('\n')[0].trim();
        if (cell && name) {
          const [r, c] = cell;
          const before = chart.sheet[r][c];
          chart.sheet[r][c] = name;
          // series settings are filed under the series name
          if (hit.kind === 'series' && options.seriesOpts?.[before]) {
            options.seriesOpts[name] = options.seriesOpts[before];
            delete options.seriesOpts[before];
          }
          changes.push(`Renamed to ${name}`);
        }
      } else if (hit.kind === 'segment') {
        const cell = cellFor(chart, hit);
        if (!value) {
          point(hit).hideLabel = true;
          changes.push('Label hidden');
        } else if (['scatter', 'bubble', 'gantt', 'sunburst'].includes(chart.type)) {
          if (cell && chart.type !== 'sunburst' && part.s === chart.sheet[cell[0]][cell[1]].trim()) {
            chart.sheet[cell[0]][cell[1]] = value;
            changes.push(`Renamed to ${value}`);
          } else { point(hit).text = value; changes.push('Label text changed'); }
        } else {
          const format = options.numberFormat || {};
          const scale = format.scale || 1;
          const shown = parseNumber(stripAffixes(part.s, format));
          const typed = parseNumber(stripAffixes(value, format));
          const stored = cell ? parseNumber(chart.sheet[cell[0]][cell[1]]) : null;
          const decimals = (stripAffixes(part.s, format).split('.')[1] || '').length;
          // only a label that showed the cell's own value may overwrite that cell
          // percentage labels are shares, not cell values, so they stay custom text
          const isValue = shown != null && stored != null && !part.s.includes('%') && !value.includes('%')
            && Math.abs(shown * scale - stored) <= (0.5 * 10 ** -decimals) * scale + 1e-9;
          if (isValue && typed != null) {
            chart.sheet[cell[0]][cell[1]] = String(Number((typed * scale).toPrecision(12)));
            changes.push(`Value changed to ${value}`);
          } else {
            point(hit).text = value;
            changes.push('Label text changed');
          }
        }
      } else if (hit.kind === 'total') changes.push('Totals are calculated, so the typed total was replaced');
    }

    // ---- dragged arrows ----
    if (part.a && part.p && hit.kind === 'annotation') {
      const a = annotation(hit.id);
      const after = ends(now);
      if (a && after && after.some((v, k) => Math.abs(v - part.p[k]) > 3) && (a.type === 'cagr' || a.type === 'diff')) {
        // one piece of a bracket arrow stands for a single end of the arrow
        const only = part.ae ? [[part.ae, part.ak]] : null;
        if (movedArrow(chart, a, part.p, after, only)) changes.push('Arrow moved');
      }
    }

    // ---- fill colour ----
    if (part.t !== 'text' && now.fill && part.f && now.fill !== part.f && /^[0-9a-f]{6}$/i.test(now.fill)) {
      const color = `#${now.fill.toUpperCase()}`;
      if (hit.kind === 'segment') { point(hit).color = color; changes.push('Colour changed'); }
      else if (hit.kind === 'annotation') { const a = annotation(hit.id); if (a) { a.color = color; changes.push('Colour changed'); } }
    }

    // ---- a column segment resized on the slide: its value follows (think-cell's drag handle) ----
    if (part.t === 'rect' && hit.kind === 'segment' && now.box && part.b && ['stacked', 'clustered'].includes(chart.type)) {
      const k = chart.orientation === 'h' ? 2 : 3;
      if (part.b[k] > 0 && Math.abs(now.box[k] - part.b[k]) > 1.5) {
        const cell = cellFor(chart, hit);
        const stored = cell ? parseNumber(chart.sheet[cell[0]][cell[1]]) : null;
        if (stored) {
          chart.sheet[cell[0]][cell[1]] = String(Number((stored * now.box[k] / part.b[k]).toPrecision(4)));
          changes.push('Value changed by resizing');
        }
      }
    }

    // ---- moved labels and notes ----
    if (part.t === 'text' && part.l && now.box && part.b) {
      // compare centres: retyping text changes a box's width but not its place
      const dx = (now.box[0] + now.box[2] / 2) - (part.b[0] + part.b[2] / 2);
      const dy = (now.box[1] + now.box[3] / 2) - (part.b[1] + part.b[3] / 2);
      if (Math.hypot(dx, dy) > 1.5 && (now.text === part.s || Math.abs(dy) > 1.5)) {
        const round = (v) => Math.round(v * 10) / 10;
        if (part.l.startsWith('ann:')) {
          const a = annotation(part.l.slice(4));
          if (a && ['text', 'harvey', 'checkbox', 'image'].includes(a.type)) {
            a.x += dx / chart.frame.w;
            a.y += dy / chart.frame.h;
          } else if (a) {
            const o = a.labelOffset || [0, 0];
            a.labelOffset = [round(o[0] + dx), round(o[1] + dy)];
          }
        } else {
          const o = options.labelOffsets?.[part.l] || [0, 0];
          (options.labelOffsets ||= {})[part.l] = [round(o[0] + dx), round(o[1] + dy)];
        }
        changes.push('Label moved');
      }
    }
  }

  // an annotation is removed once its arrow or note itself is gone
  for (const id of gone) {
    const own = parts.filter((p) => p.h?.kind === 'annotation' && p.h.id === id);
    if (own.some((p) => !shapes.has(p.i))) {
      options.annotations = (options.annotations || []).filter((a) => a.id !== id);
      changes.push('Annotation removed');
    }
  }
  return { chart, changes };
}

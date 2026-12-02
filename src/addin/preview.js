// What an arrow would look like if one end moved to an anchor, before it is placed (think-cell shows this
// live while dragging; a PowerPoint add-in gets no mouse events, so it is shown after one click).

import { renderSlide } from '../core/project.js';
import { anchorPoints, retarget, arrowOf } from '../core/targets.js';
import { cagrLabel, differenceLabel } from '../core/annotations.js';

/** Growth arrows and change-from-the-top arrows attach to column tops; level changes to any segment level. */
export const topsOnly = (arrow) => !arrow || arrow.type === 'cagr' || arrow.kind !== 'level';

/** The anchors offered for an arrow, in slide points. The index in this list is the dot's identity. */
export function visibleAnchors(chart, style, arrow) {
  const project = { style, slides: [{ id: 's', title: '', subtitle: '', source: '', charts: [chart] }] };
  const points = anchorPoints(renderSlide(project, 0).anchors?.[chart.id]);
  return topsOnly(arrow) ? points.filter((p) => p.series === null) : points;
}

/** The change, the new figure, the dotted line and where the label goes. Null if nothing would change. */
export function previewAnchor({ chart, style, arrow, end, spot }) {
  const change = retarget(arrow, end, { cat: spot.cat, series: spot.series });
  if (!change) return null;
  const copy = JSON.parse(JSON.stringify(chart));
  Object.assign(copy.options.annotations.find((a) => a.id === arrow.id), change);
  const next = copy.options.annotations.find((a) => a.id === arrow.id);
  const project = { style, slides: [{ id: 's', title: '', subtitle: '', source: '', charts: [copy] }] };
  const { scene, anchors } = renderSlide(project, 0);
  const line = arrowOf(scene, copy.id, arrow.id);
  if (!line) return null;
  const text = (next.type === 'cagr' ? cagrLabel : differenceLabel)(anchors[copy.id], next);
  const bubble = scene.items.find((i) => i.t === 'text' && i.hit?.id === arrow.id);
  return {
    change, text,
    line: [line.x1, line.y1, line.x2, line.y2],
    label: { x: bubble ? bubble.x : (line.x1 + line.x2) / 2, y: bubble ? bubble.y : (line.y1 + line.y2) / 2, text },
  };
}

/**
 * A line that was dragged by one end: which end moved and where it now is. `before` is its two ends
 * [x1, y1, x2, y2]; `box` is its new box [x, y, w, h] (PowerPoint reports no flip, but the end that did not
 * move still sits on a corner of the box, so the other end is the opposite corner). `only` limits it to one end.
 */
export function movedEnd(before, box, only = null) {
  const [x, y, w, h] = box;
  const near = (a, b) => Math.abs(a - b) < 2;
  for (const end of only ? [only] : ['tail', 'head']) {
    const k = end === 'tail' ? 0 : 2;
    const fixed = end === 'tail' ? [before[2], before[3]] : [before[0], before[1]];
    const onX = near(fixed[0], x) || near(fixed[0], x + w);
    const onY = near(fixed[1], y) || near(fixed[1], y + h);
    if (!onX || !onY) continue;
    // the end that stayed is a corner of the box; the moved end is the opposite corner
    const mx = near(w, 0) ? x : near(fixed[0], x) ? x + w : x;
    const my = near(h, 0) ? y : near(fixed[1], y) ? y + h : y;
    if (Math.hypot(mx - before[k], my - before[k + 1]) > 2) return { end, x: mx, y: my };
  }
  return null;
}

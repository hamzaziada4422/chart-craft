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


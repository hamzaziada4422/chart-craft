// Dropping the end of an arrow onto a column: which column and level is that?

/** The arrow line of a CAGR or difference annotation: {x1,y1 (tail), x2,y2 (head)}. */
export function arrowOf(scene, chartId, annotationId) {
  return scene.items.find((i) => i.t === 'line' && i.arrowEnd && i.chart === chartId && i.hit?.kind === 'annotation' && i.hit.id === annotationId) || null;
}

/**
 * The column under a point (slide coordinates). With `level`, dropping on a lower
 * segment picks that segment; the top segment or the space above means the total.
 * Returns {cat, series} (series is null for a total) or null if no column is there.
 */
export function targetAt(anchors, x, y, { level = false, slack = 8 } = {}) {
  if (!anchors) return null;
  const { horizontal, slots, order, val, family, model } = anchors;
  const u = horizontal ? y : x;
  const v = horizontal ? x : y;
  let cat = null;
  let best = Infinity;
  for (const ci of order) {
    const slot = slots[ci];
    const centre = (slot.u0 + slot.u1) / 2;
    const reach = Math.max(slot.u1 - slot.u0, slot.band1 - slot.band0) / 2 + slack;
    const distance = Math.abs(u - centre);
    if (distance <= reach && distance < best) { best = distance; cat = ci; }
  }
  if (cat == null) return null;
  if (!level) return { cat, series: null };
  if (family === 'line') {
    // line charts attach to the nearest point
    let nearest = null;
    for (const s of model.lineSeries) {
      const value = s.values[cat];
      if (value == null) continue;
      const d = Math.abs(anchors.scaleFor(s.index)(value) - v);
      if (!nearest || d < nearest.d) nearest = { d, series: s.index };
    }
    return nearest ? { cat, series: nearest.series } : null;
  }
  const segments = model.cats[cat].segments;
  if (segments.length < 2 || family === 'area') return { cat, series: null };
  const top = segments.reduce((a, b) => (b.to > a.to ? b : a));
  const inside = segments.find((g) => {
    const a = val(g.from);
    const b = val(g.to);
    return v > Math.min(a, b) && v <= Math.max(a, b);
  });
  return { cat, series: inside && inside !== top ? inside.s.index : null };
}

/** The change to an annotation when one end ('tail' or 'head') is dropped on a target. */
export function retarget(annotation, end, target) {
  if (!target) return null;
  if (annotation.type === 'cagr') {
    // CAGR always runs forward: the tail is the earlier column
    const next = { from: annotation.from, to: annotation.to, [end === 'tail' ? 'from' : 'to']: target.cat };
    if (next.from === next.to) return null;
    if (next.from > next.to) [next.from, next.to] = [next.to, next.from];
    return next;
  }
  if (annotation.type !== 'diff') return null;
  // a reversed arrow points from "to" back to "from"
  const reversed = annotation.mode === 'relrev';
  const key = (end === 'tail') !== reversed ? 'from' : 'to';
  const value = { cat: target.cat, ...(target.series != null ? { series: target.series } : {}) };
  const other = annotation[key === 'from' ? 'to' : 'from'];
  if (other?.value == null && other?.cat === value.cat && (other.series ?? null) === (value.series ?? null)) return null;
  return { [key]: value };
}

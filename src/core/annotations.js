// Decorations that recalculate from the data: CAGR arrows, difference arrows,
// value lines, plus free-form text boxes and arrows.

import { cagr, difference, periodsBetween } from './calc.js';
import { formatPercent, parseNumber } from './format.js';
import { textWidth, lineHeight, wrapText, arcCommands } from './scene.js';

function bubble(scene, annotation, x, y, text, color) {
  const size = scene.style.fontSize;
  const w = textWidth(text, size, true) + 14;
  const h = lineHeight(size) + 5;
  const [dx, dy] = annotation.labelOffset || [0, 0];
  const hit = { kind: 'annotation', id: annotation.id };
  const cx = x + dx;
  const cy = y + dy;
  scene.rect(cx - w / 2, cy - h / 2, w, h, {
    fill: scene.style.background, stroke: color, sw: 0.9, radius: h / 2, hit, labelKey: `ann:${annotation.id}`,
  });
  const item = scene.text(cx, cy, text, { bold: true, hit });
  item.labelKey = `ann:${annotation.id}`;
}

export function cagrLabel(anchors, a) {
  const { model } = anchors;
  const from = anchors.total(a.from, a.series ?? null);
  const to = anchors.total(a.to, a.series ?? null);
  const names = model.data.categories;
  const periods = periodsBetween(names[a.from], names[a.to], a.to - a.from);
  return formatPercent(cagr(from, to, periods), a.decimals ?? 1, true);
}

export function differenceLabel(anchors, a) {
  const percentChart = anchors.percent;
  const read = (end) => {
    if (end.value != null) return parseNumber(end.value);
    const raw = anchors.total(end.cat, end.series ?? null);
    if (!percentChart) return raw;
    const cat = anchors.model.cats[end.cat];
    return end.series == null ? 1 : cat?.base ? raw / Math.abs(cat.base) : null;
  };
  const from = read(a.from);
  const to = read(a.to);
  const mode = a.mode || 'rel';
  if (mode === 'pct100') {
    // the change measured against the 100% value of the column the arrow starts in
    const base = anchors.model.cats[a.from.cat]?.base;
    if (from == null || to == null || !base) return 'n/a';
    const share = percentChart ? to - from : (to - from) / Math.abs(base);
    return formatPercent(share, a.decimals ?? 0, true);
  }
  const d = difference(from, to, mode);
  if (d == null) return 'n/a';
  if (mode === 'abs') {
    if (percentChart) return `${d > 0 ? '+' : ''}${(d * 100).toFixed(a.decimals ?? 0)} pp`;
    return anchors.fmt(d, { plusSign: true, ...(a.decimals != null ? { decimals: a.decimals } : {}) });
  }
  return formatPercent(d, a.decimals ?? 0, true);
}

const exists = (anchors, ci) => Number.isInteger(ci) && ci >= 0 && ci < anchors.model.n;

export function drawAnnotations(ctx, anchors) {
  const { scene, chart, style, frame } = ctx;
  const list = chart.options.annotations || [];
  if (anchors) {
    const { horizontal, dir, val, point, slots, center, order, plot } = anchors;
    const lineUV = anchors.lineUV;
    const size = style.fontSize;

    // value lines first so arrows sit on top of them
    for (const a of list.filter((i) => i.type === 'valueline')) {
      let v = parseNumber(a.value);
      if (a.value === 'mean') {
        const cats = anchors.model.cats.filter((c) => c.segments.length || anchors.family === 'line');
        if (anchors.family === 'mekko') {
          const widths = anchors.model.widths;
          const total = widths.reduce((x, y) => x + y, 0);
          v = cats.reduce((s, c) => s + anchors.level(c.ci, null) * widths[c.ci], 0) / (total || 1);
        } else {
          const totals = cats.map((c) => anchors.total(c.ci, a.series ?? null)).filter((t) => t != null);
          v = totals.reduce((s, t) => s + t, 0) / (totals.length || 1);
        }
      }
      if (v == null || v < anchors.min || v > anchors.max) continue;
      const px = val(v);
      const color = a.color || style.negative;
      const hit = { kind: 'annotation', id: a.id };
      const end = anchors.uEnd + (horizontal ? 0 : 8);
      lineUV(anchors.uStart, px, end, px, { stroke: color, sw: 1.25, dash: [5, 3], hit });
      const shown = anchors.percent ? formatPercent(v, 0) : anchors.fmt(v, a.value === 'mean' ? { decimals: 1 } : {});
      const text = a.label != null && a.label !== '' ? a.label.replace('{value}', shown) : a.value === 'mean' ? `Ø ${shown}` : shown;
      const item = horizontal
        ? scene.text(px, plot.y - 1, text, { valign: 'bottom', color, bold: true, hit })
        : scene.text(end + 3, px, text, { align: 'left', color, bold: true, hit });
      const [dx, dy] = a.labelOffset || [0, 0];
      item.x += dx;
      item.y += dy;
      item.labelKey = `ann:${a.id}`;
    }

    let level = 0;
    for (const a of list.filter((i) => i.type === 'cagr')) {
      if (!exists(anchors, a.from) || !exists(anchors, a.to) || a.from === a.to) continue;
      const first = Math.min(order.indexOf(a.from), order.indexOf(a.to));
      const last = Math.max(order.indexOf(a.from), order.indexOf(a.to));
      const range = order.slice(first, last + 1);
      // a CAGR arrow rises (or falls) with the data: from just above the first column's label
      // to just above the last one's, and clear of every column in between
      const gap = horizontal ? 10 : 8;
      const clear = (ci) => anchors.cats[ci].topPx + dir * (anchors.labelClearance + gap);
      const ua = center(a.from);
      const ub = center(a.to);
      let va = clear(a.from);
      let vb = clear(a.to);
      let lift = 0;
      for (const ci of range) {
        const t = ub === ua ? 0 : (center(ci) - ua) / (ub - ua);
        lift = Math.max(lift, (clear(ci) - (va + (vb - va) * t)) * dir);
      }
      lift += level * (horizontal ? 40 : 26);
      va += dir * lift;
      vb += dir * lift;
      level++;
      const color = a.color || style.lineColor;
      const hit = { kind: 'annotation', id: a.id };
      const p0 = point(ua, va);
      const p1 = point(ub, vb);
      scene.line(p0[0], p0[1], p1[0], p1[1], { stroke: color, sw: 1.5, arrowEnd: true, hit });
      const mid = point((ua + ub) / 2, (va + vb) / 2);
      const label = cagrLabel(anchors, a);
      bubble(scene, a, mid[0], mid[1], a.label ? a.label.replace('{value}', label) : label, color);
    }

    let lane = 0;
    let bracketLevel = 0;
    for (const a of list.filter((i) => i.type === 'diff')) {
      if (!a.from || !a.to) continue;
      if (a.from.value == null && !exists(anchors, a.from.cat)) continue;
      if (a.to.value == null && !exists(anchors, a.to.cat)) continue;
      // "change from the top": an elbow from one total to the other, beside the bars (above columns,
      // right of bars), with the figure in an oval on the stretch between them, as think-cell draws it
      if (a.kind === 'top' && a.from.value == null && a.to.value == null) {
        // bars carry wide value labels (three digits and more): leave room so the arrow end is not on top of one
        const gap = horizontal ? 20 : 6;
        const tip = (ci) => anchors.cats[ci].topPx + dir * (anchors.labelClearance + gap);
        const ia = order.indexOf(a.from.cat);
        const ib = order.indexOf(a.to.cat);
        const span = order.slice(Math.min(ia, ib), Math.max(ia, ib) + 1);
        const reach = span.map(tip).reduce((m, v) => (dir > 0 ? Math.max(m, v) : Math.min(m, v)));
        const lanePx = reach + dir * (horizontal ? 24 : 18 + bracketLevel * 26);
        if (horizontal) bracketLevel += 0; else bracketLevel++;
        const ua = center(a.from.cat);
        const ub = center(a.to.cat);
        const color = a.color || style.lineColor;
        const hit = { kind: 'annotation', id: a.id };
        const [reverse] = [a.mode === 'relrev'];
        const [tailCat, headCat, tu, hu] = reverse ? [a.to.cat, a.from.cat, ub, ua] : [a.from.cat, a.to.cat, ua, ub];
        const t0 = point(tu, tip(tailCat));
        const t1 = point(tu, lanePx);
        const h1 = point(hu, lanePx);
        const h0 = point(hu, tip(headCat));
        // the ends that can be dragged onto another column say which end of the arrow they are
        scene.line(t0[0], t0[1], t1[0], t1[1], { stroke: color, sw: 1.25, hit, anchorEnd: reverse ? 'head' : 'tail', anchorAt: 0 });
        scene.line(t1[0], t1[1], h1[0], h1[1], { stroke: color, sw: 1.25, hit });
        scene.line(h1[0], h1[1], h0[0], h0[1], { stroke: color, sw: 1.25, arrowEnd: true, hit, anchorEnd: reverse ? 'tail' : 'head', anchorAt: 2 });
        const label = differenceLabel(anchors, a);
        const mid = point((ua + ub) / 2, lanePx);
        bubble(scene, a, mid[0], mid[1], a.label ? a.label.replace('{value}', label) : label, color);
        continue;
      }
      const levelOf = (end) => (end.value != null
        ? val(parseNumber(end.value) ?? 0)
        : anchors.scaleFor(end.series)(anchors.level(end.cat, end.series ?? null) ?? 0));
      const pa = levelOf(a.from);
      const pb = levelOf(a.to);
      const mode = a.mode || 'rel';
      const where = anchors.placement(a, order);
      let u;
      if (where === 'right') {
        u = anchors.uEnd + (horizontal ? 0 : (anchors.percent ? 36 : 0) + 30 + lane * 62);
        if (horizontal) u = anchors.uEnd + 12 + lane * 24;
        lane++;
      } else {
        const ia = order.indexOf(a.from.cat);
        const ib = order.indexOf(a.to.cat);
        const target = order[Math.max(ia, ib)];
        const prev = order[Math.max(0, Math.max(ia, ib) - 1)];
        u = (slots[prev].u1 + slots[target].u0) / 2;
      }
      u += a.offset || 0;
      const color = a.color || style.lineColor;
      const hit = { kind: 'annotation', id: a.id };
      for (const [end, px] of [[a.from, pa], [a.to, pb]]) {
        if (end.value != null) continue;
        const slot = slots[end.cat];
        const start = u >= (slot.u0 + slot.u1) / 2 ? slot.u1 : slot.u0;
        lineUV(start, px, u + (u >= start ? 6 : -6), px, { stroke: color, sw: 0.6, dash: [3, 2], hit });
      }
      const [tail, head] = mode === 'relrev' ? [pb, pa] : [pa, pb];
      const q0 = point(u, tail);
      const q1 = point(u, head);
      scene.line(q0[0], q0[1], q1[0], q1[1], {
        stroke: color, sw: 1.25, arrowEnd: true, arrowStart: mode === 'abs', hit,
      });
      const label = differenceLabel(anchors, a);
      const text = a.label ? a.label.replace('{value}', label) : label;
      const short = Math.abs(pb - pa) < lineHeight(size) + 12;
      const mid = point(u, (pa + pb) / 2);
      if (short) {
        const above = dir > 0 ? Math.max(pa, pb) : Math.min(pa, pb);
        const at = point(u, above + dir * 13);
        bubble(scene, a, at[0], at[1], text, color);
      } else bubble(scene, a, mid[0], mid[1], text, color);
    }
  }

  // free-form annotations are positioned relative to the chart frame (0..1)
  for (const a of list) {
    const hit = { kind: 'annotation', id: a.id };
    const px = (fx) => frame.x + fx * frame.w;
    const py = (fy) => frame.y + fy * frame.h;
    if (a.type === 'text') {
      const maxW = a.width || 180;
      const lines = wrapText(a.text || 'Text', a.size || style.fontSize, maxW, 8).join('\n');
      const item = scene.text(px(a.x), py(a.y), lines, {
        size: a.size || style.fontSize, bold: a.bold, hit,
        align: 'left', valign: 'top', color: a.color || style.textColor,
      });
      if (a.box) {
        scene.items.splice(scene.items.indexOf(item), 0, {
          t: 'rect', x: item.x - 5, y: item.y - 4, w: item.w + 10, h: item.h + 8,
          fill: a.fill || style.background, stroke: a.color || style.lineColor, sw: 0.75, hit, labelKey: `ann:${a.id}`,
        });
      }
      item.labelKey = `ann:${a.id}`;
    } else if (a.type === 'arrow') {
      scene.line(px(a.x1), py(a.y1), px(a.x2), py(a.y2), {
        stroke: a.color || style.lineColor, sw: a.width || 1.5, arrowEnd: true, dash: a.dashed ? [5, 3] : undefined, hit,
        labelKey: `ann:${a.id}`,
      });
    } else if (a.type === 'harvey') {
      drawHarvey(scene, px(a.x), py(a.y), a.r || 10, a.fraction ?? 0.5, a.color || style.total, hit, `ann:${a.id}`);
    } else if (a.type === 'image') {
      scene.push({ t: 'image', x: px(a.x), y: py(a.y), w: a.w || 60, h: a.h || 60, href: a.href, name: a.name, hit, labelKey: `ann:${a.id}` });
    } else if (a.type === 'checkbox') {
      const s = a.r ? a.r * 2 : 16;
      const bx = px(a.x) - s / 2;
      const by = py(a.y) - s / 2;
      const key = `ann:${a.id}`;
      scene.rect(bx, by, s, s, { fill: style.background, stroke: a.color || style.lineColor, sw: 1, hit, labelKey: key });
      if (a.state === 'cross') {
        scene.line(bx + 3, by + 3, bx + s - 3, by + s - 3, { stroke: style.negative, sw: 2, hit });
        scene.line(bx + s - 3, by + 3, bx + 3, by + s - 3, { stroke: style.negative, sw: 2, hit });
      } else if (a.state !== 'empty') {
        scene.path([['M', bx + s * 0.2, by + s * 0.55], ['L', bx + s * 0.42, by + s * 0.78], ['L', bx + s * 0.82, by + s * 0.25]], { stroke: style.positive, sw: 2.2, hit });
      }
    }
  }
}

export function drawHarvey(scene, cx, cy, r, fraction, color, hit, labelKey) {
  const f = Math.max(0, Math.min(1, fraction));
  scene.ellipse(cx, cy, r, r, { fill: scene.style.background, stroke: color, sw: 1.25, hit, labelKey });
  if (f >= 0.999) scene.ellipse(cx, cy, r, r, { fill: color, hit });
  else if (f > 0.001) {
    const arc = arcCommands(cx, cy, r, 0, f * Math.PI * 2);
    scene.path([['M', cx, cy], ['L', ...arc.start], ...arc.cmds, ['Z']], { fill: color, hit });
  }
}

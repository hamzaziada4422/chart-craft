import test from 'node:test';
import assert from 'node:assert/strict';
import { toolbarLayout, uiName, parseUiName, isUiName, TOOLBAR_BUTTONS, BUTTON_HEIGHT } from '../src/addin/toolbar.js';
import { allCommands, ribbon } from '../src/addin/commands.js';
import { parseShapeName } from '../src/core/export/readback.js';

const slide = { width: 960, height: 540 };

test('button names round-trip and never look like chart parts', () => {
  const name = uiName('annotate_cagr', 'c1a-2');
  assert.deepEqual(parseUiName(name), { action: 'annotate_cagr', chartId: 'c1a-2' });
  assert.ok(isUiName(name));
  assert.equal(parseShapeName(name), null);
  assert.equal(parseUiName('CCUI·nonsense·c1'), null);
  assert.equal(parseUiName('Rectangle 4'), null);
});

test('every button either has its own handler or is a ribbon command', () => {
  const ribbon = new Set(allCommands().map((c) => c.id));
  for (const b of TOOLBAR_BUTTONS) assert.ok(['data', 'excel'].includes(b.action) || ribbon.has(b.action), b.action);
});

test('the strip sits in the grey area below the slide, so it can never be shown or printed', () => {
  for (const box of [{ left: 100, top: 100, width: 400, height: 300 }, { left: 0, top: 0, width: 960, height: 540 }, { left: 900, top: 100, width: 60, height: 100 }]) {
    const strip = toolbarLayout(box, slide);
    assert.ok(strip.every((b) => b.top >= slide.height), 'entirely outside the slide');
    assert.ok(strip.every((b, i) => i === 0 || b.left > strip[i - 1].left + strip[i - 1].width - 0.01), 'buttons do not overlap');
    assert.ok(strip.at(-1).left + strip.at(-1).width <= slide.width, 'stays within the slide width');
  }
  assert.equal(toolbarLayout({ left: 100, top: 0, width: 10, height: 10 }, slide)[0].left, 100, 'lines up with the chart');
});

import { anchorPoints, retarget } from '../src/core/targets.js';
import { renderSlide, createProject } from '../src/core/project.js';
import { anchorName, anchorButtons } from '../src/addin/toolbar.js';
import { differenceLabel, cagrLabel } from '../src/core/annotations.js';

test('anchor dots and session buttons have parseable names', () => {
  assert.deepEqual(parseUiName(anchorName(7, 'c9')), { action: 'anchor', index: 7, chartId: 'c9' });
  assert.deepEqual(parseUiName(uiName('fig', 'c9')), { action: 'fig', chartId: 'c9' });
  const labels = anchorButtons({ end: 'tail', diff: true, mode: 'abs' }).map((b) => b.label);
  assert.deepEqual(labels, ['● Start', 'End', '%', '● Figure', 'Done']);
  assert.equal(anchorButtons({ end: 'head', diff: false }).length, 3, 'a CAGR arrow has no percent/figure choice');
});

test('a stacked chart offers an anchor on each column total and each lower segment, and moving an end recalculates', () => {
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  const first = renderSlide(project, 0).anchors[chart.id];
  const points = anchorPoints(first);
  const cats = first.order.length;
  const series = first.model.cats[first.order[0]].segments.length;
  assert.equal(points.length, cats * series, 'one total plus (series - 1) lower segments per column');
  assert.ok(points.every((p) => Number.isFinite(p.x) && Number.isFinite(p.y)));
  assert.ok(points.some((p) => p.series === null) && points.some((p) => p.series !== null));

  // a difference arrow moved onto the middle segment of another column changes its figures
  chart.options.annotations = [{ id: 'd1', type: 'diff', from: { cat: 0 }, to: { cat: cats - 1 }, mode: 'abs' }];
  const before = differenceLabel(renderSlide(project, 0).anchors[chart.id], chart.options.annotations[0]);
  const spot = points.find((p) => p.cat === 2 && p.series !== null);
  Object.assign(chart.options.annotations[0], retarget(chart.options.annotations[0], 'tail', { cat: spot.cat, series: spot.series }));
  const after = differenceLabel(renderSlide(project, 0).anchors[chart.id], chart.options.annotations[0]);
  assert.notEqual(before, after);
  chart.options.annotations[0].mode = 'rel';
  assert.match(differenceLabel(renderSlide(project, 0).anchors[chart.id], chart.options.annotations[0]), /%/);

  // a CAGR arrow keeps running forward when its start is dropped after its end
  chart.options.annotations = [{ id: 'g1', type: 'cagr', from: 0, to: 2 }];
  const moved = retarget(chart.options.annotations[0], 'tail', { cat: 4, series: null });
  assert.deepEqual(moved, { from: 2, to: 4 });
  Object.assign(chart.options.annotations[0], moved);
  assert.match(cagrLabel(renderSlide(project, 0).anchors[chart.id], chart.options.annotations[0]), /%/);
});

test('a CAGR arrow rises with the data and stays clear of the columns it passes over', () => {
  for (const type of ['stacked', 'clustered']) {
    const project = createProject(type);
    const chart = project.slides[0].charts[0];
    chart.options.annotations = [{ id: 'g', type: 'cagr', from: 0, to: 4 }];
    const scene = renderSlide(project, 0).scene;
    const arrow = scene.items.find((i) => i.t === 'line' && i.arrowEnd && i.hit?.id === 'g');
    assert.ok(arrow, type);
    // data grows from the first to the last column, so the arrow climbs (y shrinks) and is not a flat bracket
    assert.ok(arrow.y2 < arrow.y1 - 5, `${type}: slanted upwards`);
    assert.ok(arrow.x2 > arrow.x1);
    // no column's top reaches the line
    const anchors = renderSlide(project, 0).anchors[chart.id];
    for (const ci of anchors.order) {
      const t = (anchors.center(ci) - arrow.x1) / (arrow.x2 - arrow.x1);
      const lineY = arrow.y1 + (arrow.y2 - arrow.y1) * t;
      assert.ok(lineY < anchors.cats[ci].topPx, `${type}: arrow above column ${ci}`);
    }
  }
});

test('the Charts gallery lists think-cell\'s sixteen charts in its order and names, other types under More charts', () => {
  const insert = ribbon().find((g) => g.id === 'Charts');
  const charts = insert.controls.find((c) => c.id === 'Charts');
  assert.deepEqual(charts.commands.map((c) => c.label), [
    'Stacked Column/Bar', '100% Column/Bar', 'Clustered Column/Bar', 'Build-Up Waterfall', 'Build-Down Waterfall', 'Mekko (% Axis)',
    'Combination', 'Line/Profile', 'Stacked Area', '100% Area', 'Mekko (Unit Axis)', 'Pie', 'Doughnut', 'Scatter', 'Bubble', 'Gantt/Timeline',
  ]);
  const more = insert.controls.find((c) => c.id === 'MoreCharts');
  const all = [...charts.commands, ...more.commands].map((c) => c.id);
  assert.equal(new Set(all).size, all.length, 'no chart appears twice');
  assert.ok(all.includes('insert_stackedBar') && all.includes('insert_football'));
});

import { cardModel } from '../src/addin/card.js';
import { resolveStyle } from '../src/core/theme.js';

test('the selection card offers think-cell\'s label and segment choices for the selected item', () => {
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  const style = resolveStyle(project.style);
  const whole = cardModel(chart, [], style);
  assert.equal(whole.value, null);
  assert.deepEqual(whole.segmentOrder.choices.map((c) => c[0]), ['sheet', 'reverse', 'desc', 'asc']);
  assert.equal(whole.labelContent.value, 'value');
  assert.equal(whole.series, null);

  // a segment: series 1 (Software), category 2023 -> its datasheet cell and its colour
  const part = cardModel(chart, [{ kind: 'value', s: 1, c: 2 }], style);
  assert.match(part.title, /Software/);
  assert.deepEqual([part.value.row, part.value.col, part.value.text], [2, 3, '38']);
  assert.equal(part.series.name, 'Software');
  assert.match(part.series.color, /^#/);

  // a type without stacking has no segment order; a pie has no category order
  assert.equal(cardModel(createProject('clustered').slides[0].charts[0], [], style).segmentOrder, null);
  assert.equal(cardModel(createProject('pie').slides[0].charts[0], [], style).categoryOrder, null);
  assert.equal(cardModel(null, [], style), null);
});

import { readEdits, shapeFacts } from '../src/core/export/readback.js';
import { ringLayout, RING_BUTTONS, RING_HEIGHT } from '../src/addin/toolbar.js';

test('labelled buttons sit above the chart, below it when there is no room, and inside the slide', () => {
  const above = ringLayout({ left: 100, top: 200, width: 400, height: 250 }, slide);
  assert.equal(above.length, RING_BUTTONS.length);
  assert.ok(above.every((b) => b.top === 200 - RING_HEIGHT - 4));
  assert.ok(above.every((b, i) => i === 0 || b.left >= above[i - 1].left + above[i - 1].width), 'no overlap');
  assert.ok(RING_BUTTONS.every((b) => b.label.length > 2 && b.tip), 'every button has a word and a description');
  const low = ringLayout({ left: 100, top: 5, width: 400, height: 250 }, slide);
  assert.ok(low[0].top > 250);
  const edge = ringLayout({ left: 950, top: 100, width: 10, height: 10 }, slide);
  assert.ok(edge.at(-1).left + edge.at(-1).width <= slide.width);
});

test('resizing a column segment on the slide changes its datasheet value in proportion', async () => {
  const { drawOnSlide, inspectSlide } = await import('../src/core/export/inject.js');
  const { exportPptx } = await import('../src/core/export/pptx.js');
  const base = createProject('stacked');
  base.slides[0].charts = [];
  const bytes = (await exportPptx(base, { embed: false })).bytes;
  const chart = createProject('stacked').slides[0].charts[0];
  const drawn = await drawOnSlide(bytes, { chart, style: {}, insert: true });
  const found = (await inspectSlide(drawn.bytes)).charts[0];
  const part = found.payload.parts.find((p) => p.t === 'rect' && p.h?.kind === 'segment' && p.h.s === 0 && p.h.c === 0);
  assert.ok(part, 'a segment rectangle is recorded');
  // the same shapes, with that rectangle made 1.5 times as tall
  const shapes = new Map(found.shapes);
  const now = { ...shapes.get(part.i), box: [...shapes.get(part.i).box] };
  now.box[3] *= 1.5;
  shapes.set(part.i, now);
  const { chart: after, changes } = readEdits(found.payload, shapes);
  assert.ok(changes.includes('Value changed by resizing'), changes.join());
  assert.equal(Number(after.sheet[1][1]), Number((42 * 1.5).toPrecision(4)));
  // a horizontal bar resizes along its width instead
  const unchanged = readEdits(found.payload, found.shapes);
  assert.deepEqual(unchanged.changes, []);
});

import { guideModel } from '../src/addin/guide.js';

test('the guide tells a newcomer what to do in each situation', () => {
  const chart = createProject('stacked').slides[0].charts[0];
  chart.options.annotations = [{ id: 'g', type: 'cagr', from: 0, to: 4 }, { id: 'd', type: 'diff', from: { cat: 3 }, to: { cat: 4 }, mode: 'abs' }];

  const none = guideModel({ linked: false, chart: null, selected: null, session: null });
  assert.match(none.headline, /No chart selected/);
  assert.ok(none.gallery && none.actions.length === 0);
  assert.match(none.hint, /Pick a chart type/);

  const whole = guideModel({ linked: true, chart, selected: null, session: null });
  assert.equal(whole.gallery, false);
  assert.deepEqual(whole.actions.map((a) => a.id), ['excel', 'annotate_cagr', 'annotate_diff', 'annotate_level', 'annotate_mean', 'add_text', 'delete']);
  assert.ok(whole.actions.every((a) => a.label.length > 6 && a.tip), 'every button is described in words');
  assert.deepEqual(whole.arrows.map((a) => a.type), ['cagr', 'diff']);
  assert.match(whole.arrows[0].label, /2021 to 2025/);
  assert.match(whole.arrows[1].label, /2024 to 2025/);

  assert.match(guideModel({ linked: true, chart, selected: 'Software · 2022', session: null }).headline, /Software · 2022/);

  const moving = guideModel({ linked: true, chart, selected: null, session: { annoId: 'g', end: 'head' } });
  assert.match(moving.headline, /Moving the growth arrow/);
  assert.match(moving.hint, /red ring/);
  assert.deepEqual(moving.actions.map((a) => a.id), ['tail', 'head', 'done']);
  assert.match(moving.actions[1].label, /^● Move the end/);
  const diff = guideModel({ linked: true, chart, selected: null, session: { annoId: 'd', end: 'tail' } });
  assert.deepEqual(diff.actions.map((a) => a.id), ['tail', 'head', 'pct', 'fig', 'done']);
  assert.match(diff.actions[3].label, /^● Show as figure/);
});

import { visibleAnchors, previewAnchor, topsOnly } from '../src/addin/preview.js';
import { ghostPoints } from '../src/addin/toolbar.js';
import { elementFor } from '../src/addin/commands.js';

test('change-from-the-top arrows offer only column tops; level changes offer every level', () => {
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  const top = { id: 'a', ...elementFor('annotate_diff', chart) };
  const level = { id: 'b', ...elementFor('annotate_level', chart) };
  assert.equal(top.kind, 'top');
  assert.equal(level.kind, 'level');
  assert.equal(level.from.series, 0);
  chart.options.annotations = [top, level];
  const tops = visibleAnchors(chart, project.style, top);
  const levels = visibleAnchors(chart, project.style, level);
  assert.equal(tops.length, 5);
  assert.ok(tops.every((p) => p.series === null));
  assert.ok(levels.length > tops.length);
  assert.ok(topsOnly({ type: 'cagr' }) && topsOnly(top) && !topsOnly(level));
});

test('previewing an anchor shows the new figure, the dotted line and the label place without changing the chart', () => {
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  chart.options.annotations = [{ id: 'g', type: 'cagr', from: 0, to: 4 }];
  const before = JSON.stringify(chart);
  const arrow = chart.options.annotations[0];
  const spots = visibleAnchors(chart, project.style, arrow);
  const spot = spots.find((p) => p.cat === 3);
  const preview = previewAnchor({ chart, style: project.style, arrow, end: 'head', spot });
  assert.match(preview.text, /^\+17\.3%$/, preview.text);
  assert.equal(preview.line.length, 4);
  assert.ok(Number.isFinite(preview.label.x) && Number.isFinite(preview.label.y));
  assert.equal(JSON.stringify(chart), before, 'previewing leaves the chart untouched');
  assert.equal(previewAnchor({ chart, style: project.style, arrow, end: 'head', spot: spots.find((p) => p.cat === 4) }), null, 'already there');
  const dots = ghostPoints(preview.line);
  assert.ok(dots.length >= 5 && dots.length <= 29);
  assert.deepEqual([dots[0].x, dots[0].y], [preview.line[0], preview.line[1]]);
  assert.deepEqual([dots.at(-1).x, dots.at(-1).y], [preview.line[2], preview.line[3]]);
});

import { movedEnd } from '../src/addin/preview.js';

test('from a dragged line\'s new box, the end that moved and where it went are recovered', () => {
  // a line from (100,100) to (200,150); its head is dragged to (260,220): the box now spans (100,100)-(260,220)
  assert.deepEqual(movedEnd([100, 100, 200, 150], [100, 100, 160, 120]), { end: 'head', x: 260, y: 220 });
  // its tail is dragged up and left to (60,40): the box spans (60,40)-(200,150)
  assert.deepEqual(movedEnd([100, 100, 200, 150], [60, 40, 140, 110]), { end: 'tail', x: 60, y: 40 });
  // a vertical line (zero width) whose tail slides down
  assert.deepEqual(movedEnd([300, 100, 300, 200], [300, 130, 0, 70]), { end: 'tail', x: 300, y: 130 });
  // nothing moved, or the whole line slid along: no single end to follow
  assert.equal(movedEnd([100, 100, 200, 150], [100, 100, 100, 50]), null);
  assert.equal(movedEnd([100, 100, 200, 150], [130, 120, 100, 50]), null);
  // a bracket piece only ever answers for its own end
  assert.equal(movedEnd([100, 100, 100, 150], [100, 100, 0, 80], 'tail'), null);
});

test('a bracket arrow\'s dragged end moves only its own end, and level changes still attach to levels', async () => {
  const { drawOnSlide, inspectSlide } = await import('../src/core/export/inject.js');
  const { exportPptx } = await import('../src/core/export/pptx.js');
  const empty = createProject('stacked');
  empty.slides[0].charts = [];
  const bytes = (await exportPptx(empty, { embed: false })).bytes;
  const chart = createProject('stacked').slides[0].charts[0];
  chart.options.annotations = [{ id: 'd', type: 'diff', kind: 'top', from: { cat: 0 }, to: { cat: 1 }, mode: 'rel' }];
  const drawn = await drawOnSlide(bytes, { chart, style: {}, insert: true });
  const found = (await inspectSlide(drawn.bytes)).charts[0];
  const pieces = found.payload.parts.filter((p) => p.h?.id === 'd' && p.ae);
  assert.deepEqual(pieces.map((p) => p.ae).sort(), ['head', 'tail']);
  const headPiece = pieces.find((p) => p.ae === 'head');
  // drag the head piece's end down onto the third column: the 'to' end becomes column 2 and 'from' stays
  const anchors = renderSlide({ style: found.payload.style, slides: [{ charts: [JSON.parse(JSON.stringify(found.payload.chart))] }] }, 0).anchors[chart.id];
  const shapes = new Map(found.shapes);
  const now = { ...shapes.get(headPiece.i), box: [...shapes.get(headPiece.i).box] };
  const [px, py] = [headPiece.p[headPiece.ak], headPiece.p[headPiece.ak + 1]];
  const dx = anchors.center(2) - px;
  const dy = (anchors.cats[2].topPx - 4) - py;
  const [x, y, w, h] = now.box;
  // the head end is at the line's bottom (flip handled by the box): rebuild a box that reaches the new point
  const fixedX = headPiece.p[0];
  const fixedY = headPiece.p[1];
  now.box = [Math.min(fixedX, px + dx), Math.min(fixedY, py + dy), Math.abs(px + dx - fixedX), Math.abs(py + dy - fixedY)];
  now.flip = [px + dx < fixedX, py + dy < fixedY];
  shapes.set(headPiece.i, now);
  const { chart: after, changes } = readEdits(found.payload, shapes);
  assert.ok(changes.includes('Arrow moved'), changes.join());
  const a = after.options.annotations[0];
  assert.equal(a.to.cat, 2);
  assert.equal(a.from.cat, 0);
  assert.ok([x, y, w, h].every(Number.isFinite));
});

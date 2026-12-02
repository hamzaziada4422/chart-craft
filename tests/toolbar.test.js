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
import { ringLayout, RING_BUTTONS, RING_SIZE } from '../src/addin/toolbar.js';

test('round buttons sit above the chart, below it when there is no room, and inside the slide', () => {
  const above = ringLayout({ left: 100, top: 200, width: 400, height: 250 }, slide);
  assert.equal(above.length, RING_BUTTONS.length);
  assert.ok(above.every((b) => b.top === 200 - RING_SIZE - 4 && b.width === RING_SIZE));
  const low = ringLayout({ left: 100, top: 5, width: 400, height: 250 }, slide);
  assert.ok(low[0].top > 250);
  const edge = ringLayout({ left: 950, top: 100, width: 10, height: 10 }, slide);
  assert.ok(edge.at(-1).left + RING_SIZE <= slide.width);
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

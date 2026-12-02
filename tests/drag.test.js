// Dragging an arrow end on a slide, end to end through the add-in's own PowerPoint code (simulated PowerPoint):
// the slide's XML is changed the way PowerPoint changes it when a handle is dragged, then the add-in reads it.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHost } from '../src/addin/ppt.js';
import { createFakePowerPoint } from './helpers/fake-powerpoint.js';
import { createProject, createChart, renderSlide } from '../src/core/project.js';
import { exportPptx } from '../src/core/export/pptx.js';
import { inspectSlide } from '../src/core/export/inject.js';
import { createZip } from '../src/core/zip.js';
import { anchorPoints } from '../src/core/targets.js';
import { unpack, textOf } from './helpers/package.js';
import { visibleAnchors } from '../src/addin/preview.js';

async function blankSlide() {
  const project = createProject('stacked');
  project.slides[0].charts = [];
  return (await exportPptx(project, { embed: false })).bytes;
}

/** Move the shape `index` of a chart so that its two ends are where `ends` says: what PowerPoint writes after a handle drag. */
async function dragTo(bytes, chartId, index, ends, { rotated = false } = {}) {
  const files = await unpack(bytes);
  let xml = textOf(files, 'ppt/slides/slide1.xml');
  const name = ` ·cc:${chartId}:${index}"`;
  const at = xml.indexOf(name);
  assert.ok(at > 0, 'the shape is in the slide');
  const start = xml.indexOf('<a:xfrm', at);
  const end = xml.indexOf('</a:xfrm>', start) + '</a:xfrm>'.length;
  const [x1, y1, x2, y2] = ends.map((v) => Math.round(v * 12700));
  // PowerPoint stores a line that points both left and up as a half-turn rotation instead of two flips
  const both = rotated && x2 < x1 && y2 < y1;
  const flips = both ? ' rot="10800000"' : `${x2 < x1 ? ' flipH="1"' : ''}${y2 < y1 ? ' flipV="1"' : ''}`;
  const frame = `<a:xfrm${flips}><a:off x="${Math.min(x1, x2)}" y="${Math.min(y1, y2)}"/><a:ext cx="${Math.abs(x2 - x1)}" cy="${Math.abs(y2 - y1)}"/></a:xfrm>`;
  xml = xml.slice(0, start) + frame + xml.slice(end);
  files.set('ppt/slides/slide1.xml', new TextEncoder().encode(xml));
  return createZip([...files].map(([n, d]) => ({ name: n, data: d })));
}

async function setup(type, annotation) {
  const chart = createChart(type);
  chart.options.annotations = [annotation];
  const fake = await createFakePowerPoint([await blankSlide()]);
  const host = createHost(fake);
  const placed = await host.insertCharts([{ chart, style: {} }]);
  const found = (await inspectSlide(fake.slides[0].bytes)).charts[0];
  return { fake, host, placed, found, chart: found.payload.chart };
}

/** Drag the end of the piece standing for `end` onto the anchor (cat, series); return the arrow afterwards. */
async function drag({ type, annotation, end, cat, series = null }) {
  const { fake, host, placed, found, chart } = await setup(type, annotation);
  const arrow = chart.options.annotations[0];
  const piece = found.payload.parts.find((p) => p.h?.id === arrow.id && p.a && (p.ae ? p.ae === end : true));
  assert.ok(piece, `a draggable piece for the ${end} end`);
  const k = piece.ae ? piece.ak : end === 'tail' ? 0 : 2;
  const dot = visibleAnchors(chart, found.payload.style, arrow).find((p) => p.cat === cat && (p.series ?? null) === series);
  assert.ok(dot, `an anchor at column ${cat}`);
  const ends = [...piece.p];
  ends[k] = dot.x;
  ends[k + 1] = dot.y;
  fake.slides[0].bytes = await dragTo(fake.slides[0].bytes, chart.id, piece.i, ends);
  const result = await host.applySlideEdits({ slideId: placed.slideId, chartId: chart.id });
  assert.ok(result, 'the drop was noticed');
  assert.equal(fake.slides.length, 1, 'no extra slides');
  const after = (await inspectSlide(fake.slides[0].bytes)).charts;
  assert.equal(after.length, 1, 'no extra charts');
  return { arrow: result.chart.options.annotations[0], changes: result.changes };
}

test('growth arrow: dragging the head or the tail onto another column re-anchors that end only', async () => {
  const head = await drag({ type: 'stacked', annotation: { id: 'g', type: 'cagr', from: 0, to: 4 }, end: 'head', cat: 3 });
  assert.deepEqual([head.arrow.from, head.arrow.to], [0, 3]);
  const tail = await drag({ type: 'stacked', annotation: { id: 'g', type: 'cagr', from: 0, to: 4 }, end: 'tail', cat: 1 });
  assert.deepEqual([tail.arrow.from, tail.arrow.to], [1, 4]);
});

test('change from the top (bracket): each end moves on its own, on columns and on bars', async () => {
  for (const type of ['stacked', 'stackedBar']) {
    const base = { id: 'd', type: 'diff', kind: 'top', from: { cat: 0 }, to: { cat: 1 }, mode: 'rel' };
    const head = await drag({ type, annotation: { ...base }, end: 'head', cat: 3 });
    assert.deepEqual([head.arrow.from.cat, head.arrow.to.cat], [0, 3], `${type} head`);
    const tail = await drag({ type, annotation: { ...base }, end: 'tail', cat: 4 });
    assert.deepEqual([tail.arrow.from.cat, tail.arrow.to.cat], [4, 1], `${type} tail`);
    assert.equal(head.arrow.kind, 'top');
  }
});

test('level change: an end dropped on a segment attaches to that segment level', async () => {
  const level = { id: 'l', type: 'diff', kind: 'level', from: { cat: 0, series: 0 }, to: { cat: 1, series: 0 }, mode: 'rel' };
  const head = await drag({ type: 'stacked', annotation: level, end: 'head', cat: 3, series: 1 });
  assert.equal(head.arrow.to.cat, 3);
  assert.equal(head.arrow.to.series, 1);
  assert.equal(head.arrow.from.series, 0);
});

test('dropping an end where it already is changes nothing', async () => {
  const { fake, host, placed, found, chart } = await setup('stacked', { id: 'g', type: 'cagr', from: 0, to: 4 });
  const piece = found.payload.parts.find((p) => p.a);
  fake.slides[0].bytes = await dragTo(fake.slides[0].bytes, chart.id, piece.i, piece.p);
  assert.equal(await host.applySlideEdits({ slideId: placed.slideId, chartId: chart.id }), null);
});

test('the figure follows the move: a change arrow\'s percentage is recalculated from the new anchors', async () => {
  const { arrow } = await drag({ type: 'stacked', annotation: { id: 'd', type: 'diff', kind: 'top', from: { cat: 0 }, to: { cat: 1 }, mode: 'rel' }, end: 'head', cat: 4 });
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  chart.options.annotations = [arrow];
  const slide = renderSlide(project, 0);
  const label = slide.scene.items.find((i) => i.t === 'text' && i.hit?.id === 'd');
  assert.match(label.lines.join(''), /^\+93%$/, label.lines.join('')); // 80 -> 154
  assert.ok(anchorPoints(slide.anchors[chart.id]).length > 0);
});

test('an end dropped where no column is snaps back: the slide is redrawn and the arrow is unchanged', async () => {
  const { fake, host, placed, found, chart } = await setup('stacked', { id: 'd', type: 'diff', kind: 'top', from: { cat: 0 }, to: { cat: 1 }, mode: 'rel' });
  const piece = found.payload.parts.find((p) => p.ae === 'head');
  const ends = [...piece.p];
  ends[piece.ak] = 920; // far right of every column, in the legend area
  ends[piece.ak + 1] = 60;
  fake.slides[0].bytes = await dragTo(fake.slides[0].bytes, chart.id, piece.i, ends);
  const result = await host.applySlideEdits({ slideId: placed.slideId, chartId: chart.id });
  assert.ok(result, 'redrawn so the stray end is put back');
  assert.deepEqual([result.chart.options.annotations[0].from.cat, result.chart.options.annotations[0].to.cat], [0, 1]);
  const again = (await inspectSlide(fake.slides[0].bytes)).charts[0];
  const head = again.payload.parts.find((p) => p.ae === 'head');
  assert.deepEqual(head.p.map(Math.round), piece.p.map(Math.round), 'the end is back where it was');
});

test('a line that PowerPoint rewrote as a half-turn rotation (dragged up and left) is still read correctly', async () => {
  const { fake, host, placed, found, chart } = await setup('stackedBar', { id: 'd', type: 'diff', kind: 'top', from: { cat: 3 }, to: { cat: 4 }, mode: 'rel' });
  const arrow = chart.options.annotations[0];
  const piece = found.payload.parts.find((p) => p.ae === 'head');
  const dot = visibleAnchors(chart, found.payload.style, arrow).find((p) => p.cat === 1 && p.series === null);
  const ends = [...piece.p];
  ends[piece.ak] = dot.x;
  ends[piece.ak + 1] = dot.y;
  assert.ok(ends[2] < ends[0] && ends[3] < ends[1], 'the dragged line points left and up, so PowerPoint would rotate it');
  fake.slides[0].bytes = await dragTo(fake.slides[0].bytes, chart.id, piece.i, ends, { rotated: true });
  const result = await host.applySlideEdits({ slideId: placed.slideId, chartId: chart.id });
  assert.equal(result.chart.options.annotations[0].to.cat, 1);
  assert.equal(result.chart.options.annotations[0].from.cat, 3);
});

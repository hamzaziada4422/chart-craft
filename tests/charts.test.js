import test from 'node:test';
import assert from 'node:assert/strict';
import { CHART_TYPES } from '../src/core/charts/registry.js';
import { createProject, renderSlide, loadProject, serializeProject } from '../src/core/project.js';
import { exportPptx, readProjectFromPptx } from '../src/core/export/pptx.js';
import { sceneToSvg } from '../src/core/export/svg.js';
import { checkPackage, textOf } from './helpers/package.js';
import { assertWellFormed } from './helpers/xml.js';

const finite = (item) => Object.values(item).every((v) => typeof v !== 'number' || Number.isFinite(v))
  && (item.cmds || []).every((c) => c.slice(1).every(Number.isFinite));

const draw = (type, change = () => {}) => {
  const project = createProject(type);
  change(project.slides[0].charts[0], project);
  const result = renderSlide(project, 0);
  assert.deepEqual(result.errors, [], type);
  assert.ok(result.scene.items.every(finite), `${type}: non-finite geometry`);
  return { ...result, project, labels: result.scene.items.filter((i) => i.t === 'text').flatMap((i) => i.lines) };
};

for (const { id, label } of CHART_TYPES) {
  test(`${label} draws and exports`, async () => {
    const { scene, project } = draw(id);
    assert.ok(scene.items.filter((i) => i.chart).length > 8);
    assertWellFormed(sceneToSvg(scene, { interactive: true }), id);
    const { bytes, errors } = await exportPptx(project);
    assert.deepEqual(errors, []);
    await checkPackage(bytes);
  });

  test(`${label} survives awkward data`, () => {
    const empty = createProject(id);
    empty.slides[0].charts[0].sheet = [['']];
    assert.deepEqual(renderSlide(empty, 0).errors, []);
    for (const fill of ['0', '-5', 'x', '1e12']) {
      draw(id, (chart) => { chart.sheet = chart.sheet.map((row, r) => row.map((v, c) => (r && c && !/\d{4}-/.test(v) ? fill : v))); });
    }
    draw(id, (chart) => { chart.frame = { x: 0, y: 0, w: 60, h: 40 }; chart.orientation = 'h'; });
  });
}

test('totals, percentages and waterfall labels show the right numbers', () => {
  assert.ok(draw('stacked').labels.includes('154'));
  const percent = draw('area100').labels.filter((l) => l.endsWith('%')).map((l) => parseInt(l, 10));
  assert.ok(percent.some((v) => v > 30), `100% area labels look wrong: ${percent}`);
  assert.ok(draw('waterfall').labels.includes('465'));
  assert.ok(draw('waterfallDown').labels.includes('109'));
  assert.ok(draw('mekko').labels.includes('320'));
  assert.ok(draw('doughnut').labels.includes('320'));
});

test('axis ticks never repeat', () => {
  const { labels } = draw('line', (chart) => { chart.sheet = [['', 'a', 'b'], ['s', '1', '2']]; chart.options.showLabels = false; });
  const ticks = labels.filter((l) => /^-?[\d.,]+$/.test(l));
  assert.equal(new Set(ticks).size, ticks.length, ticks.join(' '));
});

test('annotations recalculate from the data', () => {
  const add = (chart) => {
    chart.options.annotations = [
      { id: 'a', type: 'cagr', from: 0, to: 4 },
      { id: 'b', type: 'diff', from: { cat: 3 }, to: { cat: 4 } },
      { id: 'c', type: 'valueline', value: 'mean' },
    ];
  };
  const first = draw('stacked', add).labels;
  assert.ok(first.includes('+17.8%') && first.includes('+19%') && first.includes('Ø 113.4'), first.join('|'));
  const changed = draw('stacked', (chart) => { add(chart); chart.sheet[1][5] = '163'; }).labels;
  assert.ok(changed.includes('+33.6%') || changed.includes('+33.5%') || !changed.includes('+17.8%'));
  for (const type of ['clustered', 'percent', 'line', 'area', 'waterfall', 'mekko', 'stackedBar', 'combo']) draw(type, add);
});

test('options change what is drawn', () => {
  const plain = draw('stacked').scene.items.length;
  assert.ok(draw('stacked', (c) => { c.options.showLabels = false; }).scene.items.length < plain);
  assert.ok(draw('stacked', (c) => { c.options.gridlines = true; c.options.axis = { show: true }; }).scene.items.length > plain);
  draw('stacked', (c) => { c.sheet[1][1] = '900'; c.options.axis = { break: { from: 100, to: 800 } }; });
  draw('stacked', (c) => { c.options.sortCategories = 'asc'; c.options.segmentOrder = 'desc'; c.options.connectors = true; c.options.legend = 'series'; });
  draw('combo', (c) => { c.options.axis2 = { show: true }; });
  const hidden = draw('stacked', (c) => { c.options.pointOpts = { '0:0': { hideLabel: true } }; }).labels;
  assert.ok(!hidden.includes('42'));
});

test('projects load, validate and reopen from PowerPoint', async () => {
  const project = createProject('waterfall');
  const again = loadProject(serializeProject(project));
  assert.deepEqual(again, project);
  assert.throws(() => loadProject('{}'));
  assert.throws(() => loadProject({ slides: [{ charts: [{ type: 'nope' }] }] }));
  const short = loadProject({ slides: [{ type: 'pie', data: [['', 'a', 'b'], ['v', '1', '2']] }] });
  assert.equal(short.slides[0].charts[0].type, 'pie');
  const { bytes } = await exportPptx(project);
  assert.deepEqual((await readProjectFromPptx(bytes)).slides[0].charts[0].sheet, project.slides[0].charts[0].sheet);
  const files = await checkPackage(bytes);
  assert.ok(textOf(files, 'ppt/slides/slide1.xml').includes('<p:grpSp>'));
});

test('text from the datasheet cannot break the XML', async () => {
  const { scene, project } = draw('stacked', (c) => { c.sheet[0][1] = '<a & "b">\u0001'; c.sheet[1][0] = '</text><script>'; });
  assert.ok(!sceneToSvg(scene).includes('<script>'));
  assertWellFormed(sceneToSvg(scene, { interactive: true }));
  await checkPackage((await exportPptx(project)).bytes);
});

test('series growth labels, share-of-100% arrows and reversed stacking', () => {
  const grown = draw('stacked', (c) => { c.options.seriesOpts = { Software: { cagr: true } }; }).labels;
  assert.ok(grown.includes('Software (+27.6%)'), grown.join('|'));
  const share = draw('stacked', (c) => { c.options.annotations = [{ id: 'd', type: 'diff', from: { cat: 0 }, to: { cat: 4 }, mode: 'pct100' }]; }).labels;
  assert.ok(share.includes('+93%'), share.join('|'));
  for (const type of ['waterfall', 'area']) {
    const two = (c) => { c.sheet = [['', 'a', 'b'], ['first', '10', '12'], ['second', '5', '6']]; };
    const base = (order) => {
      const { project, anchors } = draw(type, (c) => { two(c); c.options.segmentOrder = order; });
      const segments = anchors[project.slides[0].charts[0].id].model.cats[0].segments;
      return segments.find((g) => g.from === 0).s.name;
    };
    assert.deepEqual([base('sheet'), base('reverse')], ['first', 'second'], type);
  }
});

test('line charts space dates by time, and numbers when asked', () => {
  const positions = (categories, mode) => {
    const { project, anchors } = draw('line', (c) => { c.sheet = [['', ...categories], ['s', ...categories.map((_, i) => String(i + 1))]]; c.options.categoryAxis = mode; });
    const a = anchors[project.slides[0].charts[0].id];
    return categories.map((_, i) => a.center(i));
  };
  const ratio = ([a, b, c]) => (c - b) / (b - a);
  assert.ok(Math.abs(ratio(positions(['2025-01-01', '2025-01-11', '2025-02-10'])) - 3) < 1e-6);
  assert.ok(Math.abs(ratio(positions(['2025-01-01', '2025-01-11', '2025-02-10'], 'even')) - 1) < 1e-6);
  assert.ok(Math.abs(ratio(positions(['1', '2', '6'], 'value')) - 4) < 1e-6);
  assert.ok(Math.abs(ratio(positions(['1', '2', '6'])) - 1) < 1e-6, 'plain numbers stay even unless asked');
  assert.ok(Math.abs(ratio(positions(['2025-03-01', '2025-01-01', '2025-02-01'])) - 1) < 1e-6, 'unsorted dates stay even');
});

test('a waterfall connector can start from any earlier column', () => {
  const sheet = [['', 'start', 'a', 'b', 'total'], ['s', '100', '20', '5', 'e']];
  const ends = (from) => {
    const { project, anchors, scene } = draw('waterfall', (c) => { c.sheet = sheet; c.options.waterfall = from ? { from } : {}; });
    const cats = anchors[project.slides[0].charts[0].id].model.cats;
    return { ends: cats.map((c) => c.end), links: scene.items.filter((i) => i.hit?.kind === 'connector').length };
  };
  assert.deepEqual(ends().ends, [100, 120, 125, 125]);
  assert.deepEqual(ends({ 2: 0 }).ends, [100, 120, 105, 105]);
  assert.deepEqual(ends({ 3: 1 }).ends, [100, 120, 125, 120]);
  assert.deepEqual(ends({ 2: 9 }).ends, [100, 120, 125, 125], 'a bad source is ignored');
  assert.equal(ends({ 2: 0 }).links, 3);
});

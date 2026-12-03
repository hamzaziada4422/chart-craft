import test from 'node:test';
import fs from 'node:fs';
import assert from 'node:assert/strict';
import https from 'node:https';
import { mkdtemp, rm, readFile, writeFile, mkdir } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createProject, createChart } from '../src/core/project.js';
import { exportPptx } from '../src/core/export/pptx.js';
import { drawOnSlide, inspectSlide, followShape, treeChildren, withoutEmptyPlaceholders, freeFrame, coversArea, sideBySide, placeholderFrame } from '../src/core/export/inject.js';
import { createHost, fromBase64, toBase64 } from '../src/addin/ppt.js';
import { addElement } from '../src/core/export/inject.js';
import { ELEMENTS } from '../src/core/export/elements.js';
import { arrange, switchDecimals, ARRANGE } from '../src/addin/arrange.js';
import { readEdits } from '../src/core/export/readback.js';
import { arrowOf, targetAt, retarget } from '../src/core/targets.js';
import { renderSlide } from '../src/core/project.js';
import { createZip } from '../src/core/zip.js';
import { allCommands, ribbon, ELEMENT_COMMANDS, elementFor } from '../src/addin/commands.js';
import { manifestXml, createAddin, startServer, childEnvironment } from '../src/main/powerpoint.js';
import { CHART_TYPES } from '../src/core/charts/registry.js';
import { checkPackage, textOf, unpack } from './helpers/package.js';
import { assertWellFormed } from './helpers/xml.js';
import { createFakePowerPoint } from './helpers/fake-powerpoint.js';

const SRC = fileURLToPath(new URL('../src', import.meta.url));

/** A slide the way PowerPoint exports it: a title plus whatever is already there. */
async function userSlide() {
  const project = createProject('stacked');
  project.slides[0].charts = [];
  project.slides[0].title = 'My own title';
  return (await exportPptx(project, { embed: false })).bytes;
}

const slideXml = async (bytes) => textOf(await unpack(bytes), 'ppt/slides/slide1.xml');

test('every chart type can be drawn onto an existing slide', async () => {
  const base = await userSlide();
  for (const type of CHART_TYPES) {
    const chart = createChart(type.id);
    const result = await drawOnSlide(base, { chart, style: {}, insert: true });
    await checkPackage(result.bytes);
    const xml = await slideXml(result.bytes);
    assert.ok(xml.includes('My own title'), 'existing content is kept');
    const info = await inspectSlide(result.bytes);
    assert.equal(info.charts.length, 1, type.id);
    assert.deepEqual(info.charts[0].payload.chart.sheet, chart.sheet);
  }
});

test('redrawing replaces the chart and keeps its shape id', async () => {
  const chart = createChart('stacked');
  const first = await drawOnSlide(await userSlide(), { chart, style: {}, insert: true });
  const other = await drawOnSlide(first.bytes, { chart: createChart('pie'), style: {}, insert: true });
  const before = (await inspectSlide(other.bytes)).charts;
  chart.sheet[1][1] = '999';
  const redrawn = await drawOnSlide(other.bytes, { chart, style: {}, shapeId: before[0].shapeId });
  await checkPackage(redrawn.bytes);
  const after = (await inspectSlide(redrawn.bytes)).charts;
  assert.equal(after.length, 2);
  assert.deepEqual(after.map((c) => c.shapeId), before.map((c) => c.shapeId));
  assert.ok((await slideXml(redrawn.bytes)).includes('>999<'));
  const files = await unpack(redrawn.bytes);
  assert.equal([...files.keys()].filter((n) => n.startsWith('ppt/tags/')).length, 2, 'old tag parts are removed');
});

test('inserting the same chart twice gives two independent charts', async () => {
  const chart = createChart('waterfall');
  const first = await drawOnSlide(await userSlide(), { chart, style: {}, insert: true });
  const second = await drawOnSlide(first.bytes, { chart, style: {}, insert: true });
  const ids = (await inspectSlide(second.bytes)).charts.map((c) => c.payload.chart.id);
  assert.equal(new Set(ids).size, 2);
});

test('moving or resizing the group in PowerPoint is respected', async () => {
  const frame = { x: 40, y: 100, w: 600, h: 300 };
  const drawn = { x: 40, y: 110, w: 590, h: 290 };
  assert.deepEqual(followShape(frame, drawn, drawn), frame);
  assert.deepEqual(followShape(frame, drawn, { ...drawn, x: 140, y: 60 }), { x: 140, y: 50, w: 600, h: 300 });
  const half = followShape(frame, drawn, { x: 40, y: 110, w: 295, h: 145 });
  assert.deepEqual([half.w, half.h], [300, 150]);

  const chart = createChart('stacked', frame);
  const first = await drawOnSlide(await userSlide(), { chart, style: {}, insert: true });
  const files = await unpack(first.bytes);
  const moved = textOf(files, 'ppt/slides/slide1.xml').replace(/(<p:grpSpPr><a:xfrm><a:off x=")(\d+)/, (_, a, x) => a + (Number(x) + 127000));
  files.set('ppt/slides/slide1.xml', new TextEncoder().encode(moved));
  const repacked = await createZip([...files].map(([name, data]) => ({ name, data })));
  const again = await drawOnSlide(repacked, { chart: first.payload.chart, style: {} });
  assert.ok(Math.abs(again.payload.chart.frame.x - 50) < 0.1, String(again.payload.chart.frame.x));
});

test('theme colours are used when asked for', async () => {
  const base = await userSlide();
  const themed = await drawOnSlide(base, { chart: createChart('stacked'), style: { palette: 'Teal' }, useTheme: true, insert: true });
  const xml = await slideXml(themed.bytes);
  assert.ok(xml.includes('schemeClr val="accent1"') && xml.includes('+mn-lt'));
  const literal = await drawOnSlide(base, { chart: createChart('stacked'), style: { palette: 'Teal' }, insert: true });
  assert.ok((await slideXml(literal.bytes)).includes('srgbClr val="0E4C4A"'));
});

test('the shape tree scanner ignores nesting', () => {
  const xml = '<p:sld><p:cSld><p:spTree><p:nvGrpSpPr><p:x/></p:nvGrpSpPr><p:grpSpPr/><p:grpSp><p:grpSp></p:grpSp></p:grpSp><p:sp></p:sp></p:spTree></p:cSld></p:sld>';
  assert.deepEqual(treeChildren(xml).children.map((c) => c.name), ['p:nvGrpSpPr', 'p:grpSpPr', 'p:grpSp', 'p:sp']);
});

test('PowerPoint host: drop in, select, edit in place', async () => {
  const fake = await createFakePowerPoint([await userSlide(), await userSlide()]);
  const host = createHost(fake);
  const placed = await host.insertCharts([{ chart: createChart('mekko'), style: {} }]);
  assert.equal(fake.slides.length, 2, 'the chart lands on the current slide, not on a new one');
  assert.equal(fake.slides[0].id, placed.slideId);
  assert.ok(placed.shapeId);

  const selected = await host.selectedChart();
  assert.equal(selected.payload.chart.type, 'mekko');
  const chart = selected.payload.chart;
  chart.sheet[1][1] = '777';
  const updated = await host.updateChart({ slideId: selected.slideId, shapeId: selected.shapeId, chart, style: selected.payload.style });
  assert.equal(fake.slides.length, 2);
  assert.equal(fake.slides[0].id, updated.slideId);
  const xml = await slideXml(fake.slides[0].bytes);
  assert.ok(xml.includes('>977<') && xml.includes('My own title'), 'the Mekko column total follows the edit');
  assert.equal((await inspectSlide(fake.slides[0].bytes)).charts.length, 1);
});

test('PowerPoint host: several charts are tiled on one slide', async () => {
  const fake = await createFakePowerPoint([await userSlide()]);
  await createHost(fake).insertCharts(['stacked', 'pie', 'line', 'gantt'].map((t) => ({ chart: createChart(t), style: {} })));
  const charts = (await inspectSlide(fake.slides[0].bytes)).charts;
  assert.equal(charts.length, 4);
  const frames = charts.map((c) => c.payload.chart.frame);
  assert.equal(new Set(frames.map((f) => `${f.x},${f.y}`)).size, 4);
});

test('PowerPoint host: a rejected slide changes nothing', async () => {
  const fake = await createFakePowerPoint([await userSlide()]);
  const original = fake.slides[0];
  fake.rejectInsert = true;
  await assert.rejects(createHost(fake).insertCharts([{ chart: createChart('stacked'), style: {} }]), /Nothing was changed/);
  assert.deepEqual(fake.slides, [original]);
  fake.rejectInsert = false;
  await createHost(fake).insertCharts([{ chart: createChart('stacked'), style: {} }]);
  assert.equal(fake.slides.length, 1);
});

test('PowerPoint host: old versions get a clear message', async () => {
  const fake = await createFakePowerPoint([await userSlide()], { api: '1.4' });
  assert.throws(() => createHost(fake).insertCharts([]), /1\.8/);
});

test('base64 helpers round trip binary data', () => {
  const bytes = new Uint8Array(100000).map((_, i) => i % 256);
  assert.deepEqual(fromBase64(toBase64(bytes)), bytes);
});

test('manifest: well formed, complete and consistent with the ribbon commands', () => {
  const xml = manifestXml(38417);
  assertWellFormed(xml, 'manifest');
  const functions = [...xml.matchAll(/<FunctionName>([^<]+)</g)].map((m) => m[1]);
  const expected = allCommands().map((c) => c.id);
  assert.deepEqual([...functions].sort(), [...expected].sort());
  assert.equal(new Set(expected).size, expected.length, 'command ids are unique');
  const defined = new Set([...xml.matchAll(/<bt:(?:Image|Url|String) id="([^"]+)"/g)].map((m) => m[1]));
  for (const m of xml.matchAll(/resid="([^"]+)"/g)) assert.ok(defined.has(m[1]), `missing resource ${m[1]}`);
  assert.ok([...defined].every((id) => id.length <= 32));
  for (const group of xml.match(/<Group id=[\s\S]*?<\/Group>/g)) assert.ok((group.match(/<Control /g) || []).length <= 6);
  assert.ok(![...xml.matchAll(/DefaultValue="(http:[^"]+)"/g)].length, 'only https addresses');
  const controls = [...xml.matchAll(/<(?:Control|Item|Group|CustomTab)\b[^>]*?\sid="([^"]+)"/g)].map((m) => m[1]);
  assert.equal(new Set(controls).size, controls.length, 'control ids are unique');
  assert.ok(ribbon().length <= 10);
  for (const m of xml.matchAll(/DefaultValue="https:\/\/localhost:38417\/(addin\/icons\/[^"]+)"/g)) assert.ok(existsSync(path.join(SRC, m[1])), `missing icon ${m[1]}`);
  for (const m of xml.matchAll(/<bt:String id="[^"]+" DefaultValue="([^"]*)"/g)) assert.ok(m[1].length <= 250);
});

test('ribbon annotations apply to the right charts', () => {
  const column = createChart('stacked');
  assert.deepEqual(elementFor('annotate_cagr', column), { type: 'cagr', from: 0, to: 4 });
  assert.throws(() => elementFor('annotate_cagr', createChart('pie')));
  for (const { id } of ELEMENT_COMMANDS) assert.ok(elementFor(id, column).type);
});

test('installer: registers and removes exactly what it says (commands recorded, not run)', { skip: !fs.existsSync('/usr/bin/openssl') && 'needs /usr/bin/openssl (macOS/Linux)' }, async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'cc-addin-'));
  try {
    const home = path.join(root, 'home');
    await mkdir(path.join(home, 'Library/Containers/com.microsoft.Powerpoint'), { recursive: true });
    const calls = [];
    const { execFile } = await import('node:child_process');
    const { promisify } = await import('node:util');
    // only certificate creation really runs; trust changes are recorded
    const exec = async (command, args) => {
      calls.push([path.basename(command), ...args]);
      return command.endsWith('openssl') ? (await promisify(execFile)(command, args)).stdout : '';
    };
    const addin = createAddin({ dir: path.join(root, 'ppt'), platform: 'darwin', home, exec });
    assert.equal(await addin.isInstalled(), false);
    await addin.install();
    assert.equal(await addin.isInstalled(), true);
    assert.ok((await readFile(addin.sideload, 'utf8')).includes('<Host Name="Presentation"/>'));
    const trust = calls.find((c) => c[1] === 'add-trusted-cert');
    assert.deepEqual(trust.slice(1, 6), ['add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl']);

    const credentials = await addin.credentials();
    const { X509Certificate } = await import('node:crypto');
    const cert = new X509Certificate(credentials.cert);
    assert.equal(cert.ca, false, 'the certificate cannot sign others');
    assert.ok(cert.subjectAltName.includes('DNS:localhost'));

    // the server speaks HTTPS with that certificate and only serves the add-in files
    const server = await startServer(SRC, credentials, 0);
    const get = (url, headers = {}, method = 'GET') => new Promise((resolve, reject) => {
      https.request({ host: '127.0.0.1', port: server.port, path: url, method, ca: credentials.cert, servername: 'localhost', headers: { host: `localhost:${server.port}`, ...headers } }, (res) => {
        let body = '';
        res.on('data', (d) => { body += d; });
        res.on('end', () => resolve({ status: res.statusCode, body, type: res.headers['content-type'] }));
      }).on('error', reject).end();
    });
    try {
      const pane = await get('/addin/taskpane.html');
      assert.equal(pane.status, 200);
      assert.ok(pane.body.includes('office.js'));
      assert.equal((await get('/core/project.js')).status, 200);
      assert.equal((await get('/renderer/styles.css')).type, 'text/css; charset=utf-8');
      assert.equal((await get('/main/main.js')).status, 404);
      assert.equal((await get('/addin/..%2f..%2fpackage.json')).status, 404);
      assert.equal((await get('/addin/%2e%2e/%2e%2e/package.json')).status, 404);
      assert.equal((await get('/addin/taskpane.html', { host: 'evil.example' })).status, 403);
      assert.equal((await get('/addin/taskpane.html', {}, 'POST')).status, 405);
    } finally {
      server.close();
    }

    // an app update refreshes the installed ribbon without touching certificates
    assert.equal(await addin.refresh(), false);
    await writeFile(addin.sideload, 'old ribbon');
    const before = calls.length;
    assert.equal(await addin.refresh(), true);
    assert.ok((await readFile(addin.sideload, 'utf8')).includes('<CustomTab'));
    assert.equal(calls.length, before, 'no system commands were run');

    await addin.remove();
    assert.equal(await addin.isInstalled(), false);
    assert.ok(calls.some((c) => c[1] === 'remove-trusted-cert') && calls.some((c) => c[1] === 'delete-certificate'));
    await assert.rejects(readFile(addin.sideload));

    const windows = [];
    const winDir = path.join(root, 'win');
    const win = createAddin({
      dir: winDir, platform: 'win32', home,
      exec: async (c, a) => {
        windows.push([c, ...a]);
        if (c !== 'powershell.exe') return '';
        await writeFile(path.join(winDir, 'cert.pfx'), 'pfx');
        return 'A'.repeat(40);
      },
    });
    await win.install();
    assert.ok(windows.some((c) => c[0] === 'reg.exe' && c[1] === 'add'));
    const trusted = windows.findIndex((c) => c[0] === 'certutil.exe' && c.includes('-addstore'));
    assert.ok(trusted >= 0 && trusted < windows.findIndex((c) => c[0] === 'reg.exe'), 'trust comes before registration');
    assert.ok(!windows.some((c) => String(c).includes('Import-Certificate')));
    await win.remove();
    assert.ok(windows.some((c) => c[0] === 'certutil.exe'));
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('installer asks for PowerPoint to have been opened once', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'cc-addin-'));
  try {
    const addin = createAddin({ dir: path.join(root, 'ppt'), platform: 'darwin', home: root, exec: async () => '' });
    await assert.rejects(addin.install(), /Open Microsoft PowerPoint once/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('every ribbon element lands on the slide as a valid native shape', async () => {
  let bytes = await userSlide();
  for (const key of Object.keys(ELEMENTS)) {
    const result = await addElement(bytes, key);
    bytes = result.bytes;
    await checkPackage(bytes);
    assert.ok((await slideXml(bytes)).includes(`name="${result.shapeName}"`), key);
  }
  for (const command of allCommands()) if (command.element) assert.ok(ELEMENTS[command.element], command.element);
  const fake = await createFakePowerPoint([await userSlide()]);
  const placed = await createHost(fake).insertElement('harvey75');
  assert.equal(fake.slides.length, 1);
  assert.ok(placed.shapeId && (await slideXml(fake.slides[0].bytes)).includes('prst="pie"'));
});

test('align, distribute, size and swap', () => {
  const boxes = [{ left: 10, top: 10, width: 20, height: 10 }, { left: 100, top: 40, width: 40, height: 30 }, { left: 50, top: 80, width: 10, height: 10 }];
  assert.deepEqual(arrange(boxes, 'align_left').map((b) => b.left), [10, 10, 10]);
  assert.deepEqual(arrange(boxes, 'align_right').map((b) => b.left + b.width), [140, 140, 140]);
  assert.deepEqual(arrange(boxes, 'align_middle').map((b) => b.top + b.height / 2), [50, 50, 50]);
  const spread = arrange(boxes, 'distribute_h').sort((a, b) => a.left - b.left);
  assert.equal(spread[1].left - (spread[0].left + spread[0].width), spread[2].left - (spread[1].left + spread[1].width));
  assert.deepEqual(arrange(boxes, 'same_size').map((b) => [b.width, b.height]), [[20, 10], [20, 10], [20, 10]]);
  const swapped = arrange(boxes.slice(0, 2), 'swap');
  assert.equal(swapped[0].left + 10, 120);
  assert.throws(() => arrange(boxes.slice(0, 1), 'align_left'));
  assert.equal(switchDecimals('Total 1,234.5 and 7,5. Done'), 'Total 1.234,5 and 7.5. Done');
});

// ---- editing on the slide itself ---------------------------------------------

/** Change the slide's XML the way a person editing in PowerPoint would. */
async function editSlide(bytes, change) {
  const files = await unpack(bytes);
  const before = textOf(files, 'ppt/slides/slide1.xml');
  const after = change(before);
  assert.notEqual(after, before, 'the edit did nothing');
  files.set('ppt/slides/slide1.xml', new TextEncoder().encode(after));
  return createZip([...files].map(([name, data]) => ({ name, data })));
}

const shapeBlock = (xml, name) => {
  const blocks = xml.match(/<p:(sp|cxnSp)>[\s\S]*?<\/p:\1>/g);
  const found = blocks.find((b) => name.test(/name="([^"]*)"/.exec(b)[1]));
  assert.ok(found, `no shape matching ${name}`);
  return found;
};

async function drawn(type, change = () => {}) {
  const chart = createChart(type);
  change(chart);
  return drawOnSlide(await userSlide(), { chart, style: {}, insert: true });
}

const editsAfter = async (bytes) => {
  const found = (await inspectSlide(bytes)).charts[0];
  return readEdits(found.payload, found.shapes);
};

test('a freshly drawn chart reports no edits, whatever its type', async () => {
  for (const type of CHART_TYPES) {
    const result = await drawn(type.id, (chart) => {
      chart.options.annotations = ['stacked', 'waterfall', 'line'].includes(type.id) ? [{ id: 'c', type: 'cagr', from: 0, to: 3 }] : [];
    });
    assert.deepEqual((await editsAfter(result.bytes)).changes, [], type.id);
  }
});

test('retyping a number, a series name and a category on the slide updates the data', async () => {
  const result = await drawn('stacked');
  const edited = await editSlide(result.bytes, (xml) => {
    let out = xml;
    const retype = (pattern, from, to) => {
      const block = shapeBlock(out, pattern);
      out = out.replace(block, block.replace(`<a:t>${from}</a:t>`, `<a:t>${to}</a:t>`));
    };
    retype(/^Label Hardware 2021 ·/, '42', '77');
    retype(/^Category label ·/, '2021', 'FY21');
    retype(/^Series label ·.*/, 'Services', 'Support');
    return out;
  });
  const { chart, changes } = await editsAfter(edited);
  assert.equal(chart.sheet[1][1], '77', changes.join());
  assert.equal(chart.sheet[0][1], 'FY21');
  assert.ok(chart.sheet.some((row) => row[0] === 'Support'));
});

test('recolouring, moving and deleting on the slide are kept', async () => {
  const result = await drawn('stacked');
  const edited = await editSlide(result.bytes, (xml) => {
    const bar = shapeBlock(xml, /^Segment Hardware 2021 ·/);
    const label = shapeBlock(xml, /^Label Hardware 2022 ·/);
    const doomed = shapeBlock(xml, /^Label Software 2023 ·/);
    return xml
      .replace(bar, bar.replace(/<a:solidFill><a:srgbClr val="[0-9A-F]{6}"/, '<a:solidFill><a:srgbClr val="FF8800"'))
      .replace(label, label.replace(/<a:off x="(\d+)" y="(\d+)"/, (_, x, y) => `<a:off x="${Number(x) + 254000}" y="${Number(y) - 127000}"`))
      .replace(doomed, '');
  });
  const { chart } = await editsAfter(edited);
  assert.equal(chart.options.pointOpts['0:0'].color, '#FF8800');
  assert.deepEqual(chart.options.labelOffsets['seg:0:1'], [20, -10]);
  assert.equal(chart.options.pointOpts['1:2'].hideLabel, true);
  const redrawn = await drawOnSlide(edited, { chart, style: {}, shapeId: (await inspectSlide(edited)).charts[0].shapeId });
  assert.deepEqual((await editsAfter(redrawn.bytes)).changes, [], 'edits are absorbed by the redraw');
});

test('dragging an arrow on the slide reattaches it to the column it is dropped on', async () => {
  for (const orientation of ['v', 'h']) {
    const result = await drawn('stacked', (chart) => {
      chart.orientation = orientation;
      chart.options.annotations = [{ id: 'c', type: 'cagr', from: 0, to: 4 }];
    });
    const { scene, anchors } = renderSlide({ style: {}, slides: [{ charts: [result.payload.chart] }] }, 0);
    const id = result.payload.chart.id;
    const arrow = arrowOf(scene, id, 'c');
    const slot = anchors[id].center(2);
    const along = orientation === 'v' ? 'cx' : 'cy';
    const at = orientation === 'v' ? arrow.x1 : arrow.y1;
    // pull the head back from the last column to the third one
    const edited = await editSlide(result.bytes, (xml) => {
      const line = xml.match(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/g).find((b) => b.includes('tailEnd type="triangle"') && b.includes('·cc:'));
      return xml.replace(line, line.replace(new RegExp(`(<a:ext[^>]*?${along}=")(\\d+)`), (_, head) => head + Math.round((slot - at) * 12700)));
    });
    const { chart, changes } = await editsAfter(edited);
    assert.deepEqual([chart.options.annotations[0].from, chart.options.annotations[0].to], [0, 2], `${orientation} ${changes}`);
  }
});

test('drop targets: columns, segments and retargeting rules', () => {
  const project = createProject('stacked');
  const chart = project.slides[0].charts[0];
  chart.options.annotations = [{ id: 'd', type: 'diff', from: { cat: 0 }, to: { cat: 4 } }];
  const { anchors } = renderSlide(project, 0);
  const a = anchors[chart.id];
  const x = a.center(1);
  assert.deepEqual(targetAt(a, x, a.plot.y + 1), { cat: 1, series: null });
  const bottom = a.model.cats[1].segments[0];
  assert.deepEqual(targetAt(a, x, a.val((bottom.from + bottom.to) / 2), { level: true }), { cat: 1, series: 0 });
  assert.equal(targetAt(a, 5, 5), null);
  assert.deepEqual(retarget({ type: 'cagr', from: 1, to: 3 }, 'head', { cat: 0 }), { from: 0, to: 1 });
  assert.equal(retarget({ type: 'cagr', from: 1, to: 3 }, 'head', { cat: 1 }), null);
  assert.deepEqual(retarget({ type: 'diff', from: { cat: 0 }, to: { cat: 4 } }, 'tail', { cat: 2, series: 1 }), { from: { cat: 2, series: 1 } });
  assert.deepEqual(retarget({ type: 'diff', mode: 'relrev', from: { cat: 0 }, to: { cat: 4 } }, 'tail', { cat: 2, series: null }), { to: { cat: 2 } });
});

test('PowerPoint host applies slide edits and keeps them when the datasheet changes', async () => {
  const fake = await createFakePowerPoint([await userSlide(), await userSlide()]);
  const host = createHost(fake);
  const placed = await host.insertCharts([{ chart: createChart('stacked'), style: {} }]);
  assert.equal(await host.applySlideEdits(placed), null, 'nothing changed yet');
  fake.slides[0].bytes = await editSlide(fake.slides[0].bytes, (xml) => xml.replace('<a:t>42</a:t>', '<a:t>55</a:t>'));
  // a datasheet edit made after a hand edit keeps the hand edit instead of being refused
  const edited = structuredClone(placed.chart);
  edited.sheet[1][2] = '77';
  const merged = await host.updateChart({ ...placed, chart: edited, style: {} });
  const xml = await slideXml(fake.slides[0].bytes);
  assert.ok(xml.includes('>77<') && xml.includes('>55<'), 'both the slide edit and the datasheet edit are drawn');
  assert.equal(merged.chart.sheet[1][1], '55');
  fake.selectedSlide = fake.slides[1].id;
  const result = await host.applySlideEdits({ ...placed, slideId: merged.slideId });
  assert.equal(result, null, 'the slide edit was already folded in');
  assert.equal(fake.selectedSlide, fake.slides[1].id, 'the user stays on the slide they moved to');
  assert.equal(fake.slides.length, 2);
});

test('PowerPoint host still finds a chart after the slide was redrawn for something else', async () => {
  const fake = await createFakePowerPoint([await userSlide()]);
  const host = createHost(fake);
  const placed = await host.insertCharts([{ chart: createChart('stacked'), style: {} }]);
  const element = await host.insertElement('textbox');
  assert.equal(element.previous, placed.slideId);
  const chart = placed.chart;
  chart.sheet[1][1] = '88';
  const updated = await host.updateChart({ slideId: placed.slideId, shapeId: placed.shapeId, chart, style: {} });
  assert.ok((await slideXml(fake.slides[0].bytes)).includes('>88<'));
  assert.equal(fake.slides.length, 1);
  assert.notEqual(updated.slideId, placed.slideId);
});

test('slide-relative, stacking and scaling arrangements', () => {
  const boxes = [{ left: 10, top: 10, width: 20, height: 10 }, { left: 100, top: 40, width: 40, height: 30 }];
  const slide = { width: 960, height: 540 };
  const centred = arrange(boxes, 'slide_center', slide);
  assert.equal((centred[0].left + centred[1].left + centred[1].width) / 2, 480);
  assert.equal(centred[1].left - centred[0].left, 90, 'spacing is kept');
  const fitted = arrange(boxes, 'slide_fill', slide);
  assert.ok(Math.abs(fitted[1].left + fitted[1].width - (960 - 43.2)) < 1e-9);
  assert.equal(arrange(boxes, 'stack_h')[1].left, 30);
  assert.equal(arrange(boxes.slice(0, 1), 'scale_up')[0].width, 22);
  const three = [...boxes, { left: 300, top: 200, width: 10, height: 10 }];
  for (const op of Object.keys(ARRANGE)) assert.equal(arrange(op === 'swap' ? boxes : three, op, slide).length, op === 'swap' ? 2 : 3, op);
});

/** Shapes that record what is done to them. */
function recordingPowerPoint(count) {
  const log = [];
  const shapes = Array.from({ length: count }, (_, i) => ({
    id: String(i + 2), type: i ? 'GeometricShape' : 'Group', left: i * 50, top: i * 20, width: 40, height: 30,
    load() {},
    fill: { setSolidColor: (c) => log.push(`fill ${i} ${c}`), clear: () => log.push(`nofill ${i}`) },
    lineFormat: {},
    textFrame: { textRange: { font: { bold: false, size: 14 }, paragraphFormat: { bulletFormat: { visible: false } } } },
    setZOrder: (z) => log.push(`z ${i} ${z}`),
    group: { ungroup: () => log.push(`ungroup ${i}`) },
  }));
  const context = {
    sync: async () => {},
    presentation: {
      getSelectedShapes: () => ({ items: shapes, load() {} }),
      getSelectedSlides: () => ({ items: [{ id: 's1' }], load() {} }),
      slides: { items: [{ id: 's1' }], load() {}, add: () => log.push('new slide'), getItem: () => ({ shapes: { addGroup: (ids) => log.push(`group ${ids.join('+')}`) } }) },
    },
  };
  return { log, shapes, PowerPoint: { run: (job) => job(context) }, Office: { context: { requirements: { isSetSupported: () => true } } } };
}

test('format, order, group and slide buttons act on the selected shapes', async () => {
  const fake = recordingPowerPoint(3);
  const host = createHost(fake);
  const run = (c) => {
    if (c.format) return host.formatShapes(c.format);
    if (c.order) return host.orderShapes(c.order);
    if (c.grouping) return host.groupShapes(c.grouping);
    if (c.page) return host.slidePage(c.page);
    return host.arrangeShapes(c.arrange);
  };
  const local = allCommands().filter((x) => x.format || x.order || x.grouping || x.page === 'new' || (x.arrange && !x.arrange.startsWith('slide_') && x.arrange !== 'swap'));
  assert.ok(local.length > 50);
  for (const c of local) await run(c);
  assert.ok(fake.log.includes('fill 0 #0B2D4F') && fake.log.includes('nofill 2'));
  assert.equal(fake.shapes[0].lineFormat.visible, false, 'the last outline command was "no outline"');
  for (const entry of ['z 0 BringToFront', 'group 2+3+4', 'ungroup 0', 'new slide']) assert.ok(fake.log.includes(entry), entry);
  assert.equal(fake.shapes[0].textFrame.textRange.font.bold, true);
  assert.equal(fake.shapes[0].textFrame.textRange.paragraphFormat.bulletFormat.visible, true);
  await assert.rejects(createHost(recordingPowerPoint(0)).formatShapes({ kind: 'fill', value: 'FF0000' }), /Select one or more shapes/);
});

test('Windows PowerShell is not given the PowerShell 7 module path', () => {
  const env = childEnvironment('powershell.exe', { CC_PASS: 'x' }, { PSModulePath: 'C:/pwsh', Path: 'p' });
  assert.deepEqual(env, { Path: 'p', CC_PASS: 'x' });
  assert.equal(childEnvironment('/usr/bin/openssl', {}, { PSModulePath: 'keep' }).PSModulePath, 'keep');
});

test('manifest asks for PowerPointApi 1.8 and carries the app version', () => {
  const xml = manifestXml(38417);
  assert.match(xml, /<Set Name="PowerPointApi" MinVersion="1\.8"\/>/);
  const version = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version;
  assert.ok(xml.includes(`<Version>${version}.0</Version>`), 'manifest version follows package.json');
});

test('empty placeholders under a new chart are removed, titles and filled boxes stay', () => {
  const sp = (name, ph, text, box) => `<p:sp><p:nvSpPr><p:cNvPr id="${name.length}" name="${name}"/><p:cNvSpPr/><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${box ? `<a:xfrm><a:off x="${box[0] * 12700}" y="${box[1] * 12700}"/><a:ext cx="${box[2] * 12700}" cy="${box[3] * 12700}"/></a:xfrm>` : ''}</p:spPr><p:txBody><a:bodyPr/><a:p>${text ? `<a:r><a:t>${text}</a:t></a:r>` : ''}</a:p></p:txBody></p:sp>`;
  const xml = `<p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>`
    + sp('Title', 'type="title"', '', [50, 20, 800, 60])
    + sp('Empty body', 'idx="1"', '', [50, 100, 860, 400])
    + sp('Inherited body', 'idx="2"', '', null)
    + sp('Typed body', 'type="body" idx="3"', 'Keep me', [50, 100, 860, 400])
    + sp('Far away', 'idx="4"', '', [0, 500, 100, 30])
    + `</p:spTree></p:cSld></p:sld>`;
  const out = withoutEmptyPlaceholders(xml, { x: 100, y: 120, w: 700, h: 360 });
  assert.ok(out.includes('name="Title"'));
  assert.ok(!out.includes('Empty body'));
  assert.ok(!out.includes('Inherited body'));
  assert.ok(out.includes('Keep me'));
  assert.ok(out.includes('Far away'));
  assertWellFormed(out);
});

test('a single shape aligns to the slide edges, like PowerPoint\'s own Align', () => {
  const one = [{ left: 100, top: 50, width: 200, height: 100 }];
  const slide = { width: 960, height: 540 };
  assert.equal(arrange(one, 'align_left', slide)[0].left, 0);
  assert.equal(arrange(one, 'align_right', slide)[0].left, 760);
  assert.equal(arrange(one, 'align_center', slide)[0].left, 380);
  assert.equal(arrange(one, 'align_top', slide)[0].top, 0);
  assert.equal(arrange(one, 'align_bottom', slide)[0].top, 440);
  assert.equal(arrange(one, 'align_middle', slide)[0].top, 220);
  assert.throws(() => arrange(one, 'align_left'), /slide size/);
  assert.throws(() => arrange(one, 'distribute_h', slide), /at least 3/);
});

test('a new chart goes beside the existing ones, not on top of them', () => {
  const area = { x: 40, y: 100, w: 880, h: 380 };
  assert.deepEqual(freeFrame(area, []), area);
  const left = { x: 40, y: 100, w: 880 / 2 - 6, h: 380 };
  const next = freeFrame(area, [left]);
  assert.ok(next.x >= left.x + left.w && next.x + next.w <= area.x + area.w + 0.01);
  assert.equal(freeFrame(area, [{ x: 480, y: 100, w: 440, h: 380 }]).x, area.x, 'uses the free left half');
  const crowded = freeFrame(area, [area, { x: 0, y: 0, w: 960, h: 540 }]);
  assert.ok(crowded.x > area.x && crowded.w < area.w, 'cascades when there is no free half');
});

test('a chart that fills the slide makes room for a second one', async () => {
  const fake = await createFakePowerPoint([await userSlide()]);
  const host = createHost(fake);
  const first = await host.insertCharts([{ chart: createChart('stacked'), style: {} }]);
  const second = await host.insertCharts([{ chart: createChart('pie'), style: {} }]);
  const charts = (await inspectSlide(fake.slides[0].bytes)).charts;
  assert.equal(charts.length, 2);
  const [a, b] = charts.map((c) => c.box).sort((p, q) => p.x - q.x);
  assert.ok(a.x + a.w <= b.x + 1, 'side by side, not overlapping');
  assert.equal(coversArea(a, { x: a.x, y: a.y, w: a.w, h: a.h }), true);
  assert.equal(sideBySide({ x: 0, y: 0, w: 100, h: 50 }, 10)[1].x, 55);
  assert.ok(first.chartId && second.chartId);
});

test('a new chart takes the rectangle of an empty content placeholder, from the slide or its layout', async () => {
  const empty = await userSlide();
  assert.equal(await placeholderFrame(empty), null, 'a slide with only a title has no placeholder to fill');
  const zip = await unpack(empty);
  const slide = textOf(zip, 'ppt/slides/slide1.xml');
  const ph = (attrs, box) => `<p:sp><p:nvSpPr><p:cNvPr id="90" name="Content"/><p:cNvSpPr/><p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr><p:spPr>${box ? `<a:xfrm><a:off x="${40 * 12700}" y="${120 * 12700}"/><a:ext cx="${700 * 12700}" cy="${300 * 12700}"/></a:xfrm>` : ''}</p:spPr><p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>`;
  const withPh = (xml) => new Map([...zip].map(([n, d]) => [n, n === 'ppt/slides/slide1.xml' ? new TextEncoder().encode(xml) : d]));
  const pack = (files) => createZip([...files].map(([name, data]) => ({ name, data })));
  const own = await placeholderFrame(await pack(withPh(slide.replace('</p:spTree>', `${ph('idx="1"', true)}</p:spTree>`))));
  assert.deepEqual(own, { x: 40, y: 120, w: 700, h: 300 });
  // no position on the slide: it comes from the layout's placeholder with the same index
  const files = withPh(slide.replace('</p:spTree>', `${ph('idx="1"', false)}</p:spTree>`));
  const layoutName = [...files.keys()].find((n) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n));
  const layout = new TextDecoder().decode(files.get(layoutName));
  files.set(layoutName, new TextEncoder().encode(layout.replace('</p:spTree>', `${ph('idx="1"', true)}</p:spTree>`)));
  assert.deepEqual(await placeholderFrame(await pack(files)), { x: 40, y: 120, w: 700, h: 300 });
});

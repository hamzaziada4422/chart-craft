// Dev check: run the PowerPoint pane in Electron against the simulated PowerPoint.
// Usage: electron scripts/pane-check.cjs <outDir>
const { app, BrowserWindow, protocol } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..');
const out = path.resolve(process.argv.at(-1));
protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: { standard: true, secure: true } }]);

const script = `(async () => {
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const until = async (test, label) => { for (let i = 0; i < 100; i++) { if (await test()) return true; await wait(100); } throw new Error('timed out: ' + label); };
  const { createFakePowerPoint } = await import('/tests/helpers/fake-powerpoint.js');
  const { createProject } = await import('/src/core/project.js');
  const { exportPptx } = await import('/src/core/export/pptx.js');
  const { inspectSlide } = await import('/src/core/export/inject.js');
  const blank = createProject('stacked'); blank.slides[0].charts = []; blank.slides[0].title = 'Quarterly review';
  const fake = await createFakePowerPoint([(await exportPptx(blank)).bytes]);
  await wait(600);
  window.PowerPoint = fake.PowerPoint;
  window.Office = { ...fake.Office, context: { ...fake.Office.context } };
  const pane = window.chartCraftPane;
  const chartOn = async () => (await inspectSlide(fake.slides[0].bytes)).charts;
  const checks = {};
  await pane.runCommand('insert_waterfall');
  checks.ribbonInsert = (await chartOn()).length === 1 && fake.slides.length === 1;
  const cell = document.querySelector('#grid input[data-r="1"][data-c="2"]');
  cell.value = '164'; cell.dispatchEvent(new Event('input', { bubbles: true }));
  await until(async () => (await chartOn())[0].payload.chart.sheet[1][2] === '164', 'auto update');
  checks.editRedrawsSlide = true;
  checks.noExtraCharts = (await chartOn()).length === 1 && fake.slides.length === 1;
  await pane.runCommand('annotate_cagr');
  checks.ribbonAnnotate = (await chartOn())[0].payload.chart.options.annotations.length === 1;
  await pane.runCommand('insert_doughnut');
  checks.secondChart = (await chartOn()).length === 2;
  const first = (await chartOn())[0];
  fake.selectedShapes = [first.shapeId];
  await pane.follow();
  await wait(300);
  checks.selectionLoadsData = document.querySelector('#grid input[data-r="1"][data-c="2"]').value === '164';
  // retype a number on the slide, then use the ribbon button
  const { createZip, readZip } = await import('/src/core/zip.js');
  const rewrite = async (change) => {
    const files = [];
    for (const [name, read] of readZip(fake.slides[0].bytes)) {
      let data = await read();
      if (name === 'ppt/slides/slide1.xml') data = new TextEncoder().encode(change(new TextDecoder().decode(data)));
      files.push({ name, data });
    }
    fake.slides[0].bytes = await createZip(files);
  };
  await rewrite((xml) => xml.replace('<a:t>420</a:t>', '<a:t>444</a:t>'));
  await pane.runCommand('apply_slide_edits');
  await wait(300);
  checks.slideEditReachesDatasheet = (await chartOn()).some((c) => c.payload.chart.sheet[1][1] === '444')
    && document.querySelector('#grid input[data-r="1"][data-c="1"]').value === '444';
  await pane.runCommand('element_harvey50');
  checks.ribbonElement = /name="Harvey ball/.test(new TextDecoder().decode(await readZip(fake.slides[0].bytes).get('ppt/slides/slide1.xml')()));
  // the ribbon's Library button must come back at once: its file picker needs a click inside the pane
  checks.ribbonLibraryDoesNotBlock = await Promise.race([pane.runCommand('open_library').then(() => true), wait(2000).then(() => false)]);
  // drag the head of the CAGR arrow onto the third column in the preview
  const { renderSlide } = await import('/src/core/project.js');
  const { state, select, currentChart } = await import('/src/renderer/state.js');
  const chart = currentChart();
  const note = chart.options.annotations.find((a) => a.type === 'cagr');
  select([{ kind: 'annotation', id: note.id, chart: chart.id }], 'annotate');
  await wait(300);
  const handle = document.querySelector('.end-handle[data-end="head"]');
  checks.handlesShown = Boolean(handle) && document.querySelectorAll('.end-handle').length === 2;
  const anchors = renderSlide(state.project, 0).anchors[chart.id];
  const svg = document.querySelector('#canvas > svg');
  const box = svg.getBoundingClientRect();
  const [vx, vy, vw, vh] = svg.getAttribute('viewBox').split(' ').map(Number);
  const to = { clientX: box.left + ((anchors.center(2) - vx) / vw) * box.width, clientY: box.top + ((anchors.plot.y + 40 - vy) / vh) * box.height };
  const at = handle.getBoundingClientRect();
  const fire = (target, type, p) => target.dispatchEvent(new PointerEvent(type, { bubbles: true, button: 0, ...p }));
  fire(handle, 'pointerdown', { clientX: at.left + 6, clientY: at.top + 6 });
  fire(window, 'pointermove', to);
  checks.dropTargetLit = Boolean(document.querySelector('.drop-target'));
  fire(window, 'pointerup', to);
  await until(async () => (await chartOn()).some((c) => c.payload.chart.options.annotations.some((a) => a.type === 'cagr' && a.to === 2)), 'dragged arrow reaches the slide');
  checks.draggedArrowRedrawsSlide = true;
  // clicking away reads the slide once, and later clicks leave it alone
  await wait(1500);
  fake.selectedShapes = [];
  await pane.follow();
  await wait(500);
  const reads = fake.exports;
  for (let i = 0; i < 3; i++) { await pane.follow(); await wait(150); }
  checks.noRepeatedReads = fake.exports === reads;
  // selecting the chart again re-arms it: a later hand edit is still picked up
  fake.selectedShapes = [(await chartOn())[0].shapeId];
  await pane.follow();
  await wait(600);
  await rewrite((xml) => xml.replace('<a:t>444</a:t>', '<a:t>455</a:t>'));
  fake.selectedShapes = [];
  await pane.follow();
  await until(async () => (await chartOn()).some((c) => c.payload.chart.sheet[1][1] === '455'), 'edit applied after leaving the chart');
  checks.editAppliedOnLeaving = true;
  select([{ kind: 'annotation', id: note.id, chart: currentChart().id }], 'annotate');
  await wait(600);
  return checks;
})()`;

app.dock?.hide();
app.whenReady().then(async () => {
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.png': 'image/png' };
  protocol.handle('app', async (request) => {
    const file = path.join(ROOT, decodeURIComponent(new URL(request.url).pathname));
    try { return new Response(await fs.readFile(file), { headers: { 'content-type': types[path.extname(file)] || 'application/octet-stream' } }); }
    catch { return new Response('no', { status: 404 }); }
  });
  await fs.mkdir(out, { recursive: true });
  const win = new BrowserWindow({ width: 380, height: 900, useContentSize: true, show: false });
  const problems = [];
  win.webContents.on('console-message', (e) => { if (e.level === 'error' && !/appsforoffice|oaspapps|office\.js/i.test(e.message)) problems.push(e.message); });
  await win.loadURL('app://bundle/src/addin/taskpane.html');
  try {
    const checks = await win.webContents.executeJavaScript(script);
    await new Promise((r) => setTimeout(r, 600));
    await fs.writeFile(path.join(out, 'pane.png'), (await win.webContents.capturePage()).toPNG());
    console.log(JSON.stringify({ checks, problems }));
    app.exit(problems.length || Object.values(checks).some((v) => !v) ? 1 : 0);
  } catch (error) {
    console.log(JSON.stringify({ error: error.message, problems }));
    app.exit(1);
  }
});

// Dev tool: electron scripts/snapshot.cjs <project.chartcraft> <outDir>  -> one PNG per slide
// (put any Electron switches before the script path)
const { app, BrowserWindow } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

const [input, out] = process.argv.slice(-2);
app.dock?.hide();
app.whenReady().then(async () => {
  const load = (p) => import(pathToFileURL(path.join(__dirname, '..', 'src', 'core', p)).href);
  const { loadProject, renderSlide } = await load('project.js');
  const { sceneToSvg } = await load('export/svg.js');
  const project = loadProject(await fs.readFile(input, 'utf8'));
  await fs.mkdir(out, { recursive: true });
  const win = new BrowserWindow({ width: 960, height: 540, useContentSize: true, show: false, webPreferences: { offscreen: true } });
  for (let i = 0; i < project.slides.length; i++) {
    const page = path.join(out, `slide-${i + 1}.svg`);
    await fs.writeFile(page, sceneToSvg(renderSlide(project, i).scene));
    await win.loadURL(pathToFileURL(page).href);
    await new Promise((r) => setTimeout(r, 250));
    const image = await win.webContents.capturePage();
    await fs.writeFile(path.join(out, `slide-${String(i + 1).padStart(2, '0')}.png`), image.toPNG());
    await fs.rm(page);
  }
  app.exit(0);
}).catch((e) => { console.error(e); app.exit(1); });

#!/usr/bin/env node
// Convert the charts in a folder of presentations into a Chart Craft project.
// Usage: node scripts/import.js <folder|file.pptx> <out.chartcraft>
import { readFile, writeFile, readdir, stat } from 'node:fs/promises';
import path from 'node:path';
import { importLibrary, libraryToSlides } from '../src/core/import/pptx-charts.js';
import { serializeProject, loadProject, renderSlide } from '../src/core/project.js';

const [input, output] = process.argv.slice(2);
if (!input || !output) {
  console.error('Usage: node scripts/import.js <folder|file.pptx> <out.chartcraft>');
  process.exit(2);
}

async function* presentations(target) {
  if ((await stat(target)).isFile()) {
    yield { name: path.basename(target), bytes: await readFile(target) };
    return;
  }
  for (const entry of (await readdir(target, { withFileTypes: true })).sort((a, b) => a.name.localeCompare(b.name))) {
    const full = path.join(target, entry.name);
    if (entry.isDirectory()) yield* presentations(full);
    else if (/\.(pptx|potx)$/i.test(entry.name) && !entry.name.startsWith('~$')) yield { name: entry.name, bytes: await readFile(full) };
  }
}

const { charts, report } = await importLibrary(presentations(input));
if (!charts.length) {
  console.error('No charts found.', report);
  process.exit(1);
}
const project = loadProject({ slides: libraryToSlides(charts) });
const types = {};
const failures = [];
project.slides.forEach((slide, i) => {
  types[slide.charts[0].type] = (types[slide.charts[0].type] || 0) + 1;
  const { errors, scene } = renderSlide(project, i);
  if (errors.length) failures.push(`${slide.title}: ${errors[0].message}`);
  if (scene.items.some((it) => it.chart && it.t === 'text' && /Add data in the datasheet/.test(it.lines?.[0] || ''))) failures.push(`${slide.title}: empty`);
});
await writeFile(output, serializeProject(project));
console.log(JSON.stringify({ ...report, unreadable: report.unreadable.length, unique: charts.length, types, failures: failures.slice(0, 15), failureCount: failures.length }, null, 1));

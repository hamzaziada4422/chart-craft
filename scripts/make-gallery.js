// Build an example deck with every chart type and annotations.
import { writeFile } from 'node:fs/promises';
import { CHART_TYPES } from '../src/core/charts/registry.js';
import { createProject, createSlide, serializeProject } from '../src/core/project.js';

const ann = {
  stacked: [{ type: 'cagr', from: 0, to: 4 }, { type: 'diff', from: { cat: 3 }, to: { cat: 4 } }],
  clustered: [{ type: 'valueline', value: 'mean' }],
  percent: [],
  stackedBar: [{ type: 'diff', from: { cat: 0 }, to: { cat: 4 }, mode: 'abs' }],
  line: [{ type: 'diff', from: { cat: 0, series: 0 }, to: { cat: 4, series: 0 } }],
  combo: [{ type: 'cagr', from: 0, to: 4, series: 0 }],
  waterfall: [{ type: 'diff', from: { cat: 0 }, to: { cat: 7 } }],
  mekko: [],
  football: [{ type: 'valueline', value: '50', label: 'Offer {value}' }],
  doughnut: [{ type: 'harvey', x: 0.05, y: 0.1, r: 14, fraction: 0.75 }, { type: 'text', x: 0.02, y: 0.2, text: 'Cloud leads the mix', box: true }, { type: 'checkbox', x: 0.05, y: 0.4 }],
};

const project = createProject('stacked');
project.slides = CHART_TYPES.map((t) => {
  const slide = createSlide(t.id);
  slide.subtitle = 'Example data';
  slide.source = 'Illustrative figures';
  const chart = slide.charts[0];
  chart.options.annotations = (ann[t.id] || []).map((a, i) => ({ id: `a${i}`, ...a }));
  if (t.id === 'scatter') Object.assign(chart.options, { trendline: true });
  if (t.id === 'gantt') chart.options.gantt = { today: '2026-03-10' };
  if (t.id === 'percent') chart.options.connectors = true;
  if (t.id === 'area') chart.options.legend = 'series';
  return slide;
});
await writeFile(new URL('../examples/all-charts.chartcraft', import.meta.url), serializeProject(project));
console.log('examples/all-charts.chartcraft', project.slides.length, 'slides');

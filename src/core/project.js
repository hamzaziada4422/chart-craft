// Project model: a deck of slides, each holding charts.

import { CHART_TYPES, typeInfo, baseType, layoutFor } from './charts/registry.js';
import { Scene, SLIDE_W, SLIDE_H, wrapText, lineHeight } from './scene.js';
import { resolveStyle, DEFAULT_STYLE } from './theme.js';
import { drawAnnotations } from './annotations.js';
import { normalizeSheet } from './data.js';

export const PROJECT_VERSION = 1;

let counter = 0;
export const uid = (prefix = 'id') => `${prefix}${Date.now().toString(36)}${(counter++).toString(36)}${Math.random().toString(36).slice(2, 5)}`;

const clone = (v) => JSON.parse(JSON.stringify(v));

export const defaultFrame = () => ({ x: 40, y: 96, w: 880, h: 396 });

export function createChart(typeId = 'stacked', frame = defaultFrame()) {
  const info = typeInfo(typeId) || CHART_TYPES[0];
  return {
    id: uid('c'),
    type: baseType(info.id),
    orientation: info.orientation || 'v',
    frame,
    sheet: clone(info.sheet),
    options: { annotations: [], ...clone(info.options || {}) },
  };
}

export function createSlide(typeId = 'stacked') {
  const info = typeInfo(typeId) || CHART_TYPES[0];
  return { id: uid('s'), title: info.label, subtitle: '', source: '', charts: [createChart(typeId)] };
}

export function createProject(typeId = 'stacked') {
  return { app: 'chart-craft', version: PROJECT_VERSION, style: { ...DEFAULT_STYLE }, slides: [createSlide(typeId)] };
}

/**
 * Accept project files and hand-written automation JSON; fill in whatever is missing.
 * Throws with a readable message when the input cannot be a project.
 */
export function loadProject(input) {
  const raw = typeof input === 'string' ? JSON.parse(input) : clone(input);
  if (!raw || typeof raw !== 'object' || !Array.isArray(raw.slides) || !raw.slides.length) {
    throw new Error('Not a Chart Craft project: expected a non-empty "slides" list.');
  }
  if (raw.version > PROJECT_VERSION) throw new Error('This file was created by a newer version of Chart Craft.');
  const slides = raw.slides.map((slide, si) => {
    // shorthand: {type, data, options} directly on the slide
    const charts = slide.charts || (slide.type ? [{ type: slide.type, sheet: slide.data || slide.sheet, options: slide.options, orientation: slide.orientation }] : []);
    return {
      id: slide.id || uid('s'),
      title: slide.title ?? '',
      subtitle: slide.subtitle ?? '',
      source: slide.source ?? '',
      charts: charts.map((c, ci) => {
        const info = typeInfo(c.type);
        if (!info) throw new Error(`Slide ${si + 1}, chart ${ci + 1}: unknown chart type "${c.type}".`);
        const sheet = c.sheet || c.data;
        if (sheet && !(Array.isArray(sheet) && sheet.every(Array.isArray))) {
          throw new Error(`Slide ${si + 1}, chart ${ci + 1}: "sheet" must be a list of rows.`);
        }
        const options = { ...clone(c.options || {}) };
        options.annotations = (options.annotations || []).map((a) => ({ ...a, id: a.id || uid('a') }));
        return {
          id: c.id || uid('c'),
          type: baseType(c.type),
          orientation: c.orientation || info.orientation || 'v',
          frame: { ...defaultFrame(), ...(c.frame || {}) },
          sheet: normalizeSheet(sheet || info.sheet),
          options,
          ...(c.link ? { link: c.link } : {}),
        };
      }),
    };
  });
  return { app: 'chart-craft', version: PROJECT_VERSION, style: { ...DEFAULT_STYLE, ...(raw.style || {}) }, slides };
}

export const serializeProject = (project) => JSON.stringify(project, null, 2);

/**
 * Lay out one slide into a scene. Each chart's items are tagged with its id so the
 * editor can tell charts apart. A broken chart is reported in place, never thrown.
 */
export function renderSlide(project, slideIndex = 0, extra = {}) {
  const style = resolveStyle(project.style);
  const scene = new Scene(style);
  const slide = project.slides[slideIndex];
  const anchors = {};
  const errors = [];
  if (!slide) return { scene, anchors, errors };
  if (slide.title) {
    const size = style.titleSize || 22;
    const lines = wrapText(slide.title, size, SLIDE_W - 80, 2, true);
    scene.text(40, 24, lines.join('\n'), { size, bold: true, align: 'left', valign: 'top', hit: { kind: 'title' } });
    if (slide.subtitle) {
      scene.text(40, 24 + lines.length * lineHeight(size) + 3, slide.subtitle, { size: 13, align: 'left', valign: 'top', color: '#5B626C', hit: { kind: 'subtitle' } });
    }
  } else if (slide.subtitle) {
    scene.text(40, 30, slide.subtitle, { size: 13, align: 'left', valign: 'top', color: '#5B626C', hit: { kind: 'subtitle' } });
  }
  for (const chart of slide.charts) {
    const first = scene.items.length;
    try {
      const ctx = { scene, chart, style, frame: { ...chart.frame }, now: extra.now };
      const result = layoutFor(chart.type)(ctx);
      anchors[chart.id] = result;
      drawAnnotations(ctx, result);
    } catch (error) {
      errors.push({ chart: chart.id, message: error.message });
      scene.items.length = first;
      scene.text(chart.frame.x + chart.frame.w / 2, chart.frame.y + chart.frame.h / 2, `Could not draw this chart: ${error.message}`, { color: style.negative });
    }
    for (let i = first; i < scene.items.length; i++) scene.items[i].chart = chart.id;
  }
  if (slide.source) {
    scene.text(40, SLIDE_H - 16, `Source: ${slide.source}`, { size: 9, align: 'left', color: '#6B7280', hit: { kind: 'source' } });
  }
  return { scene, anchors, errors };
}

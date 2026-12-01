// Application state with undo / redo. Every change goes through mutate().

import { createProject, serializeProject, loadProject } from '../core/project.js';

const LIMIT = 150;
const listeners = new Set();

export const state = {
  project: createProject('stacked'),
  slide: 0,
  chartId: null,
  selection: [], // [{kind, s, c, id, chart}]
  tab: 'chart',
  file: null, // {path, name}
  dirty: false,
};

let undoStack = [];
let redoStack = [];
let snapshot = serializeProject(state.project);
let lastKey = null;
let lastAt = 0;

export const subscribe = (fn) => listeners.add(fn);
export const emit = (change = {}) => listeners.forEach((fn) => fn(change));

export const currentSlide = () => state.project.slides[state.slide];

export function currentChart() {
  const slide = currentSlide();
  if (!slide) return null;
  return slide.charts.find((c) => c.id === state.chartId) || slide.charts[0] || null;
}

/**
 * Apply a change. Consecutive changes with the same key inside two seconds
 * collapse into one undo step (typing, sliders, dragging).
 */
export function mutate(fn, { key = null, change = {} } = {}) {
  fn(state.project);
  const next = serializeProject(state.project);
  if (next === snapshot) return;
  const now = Date.now();
  if (!(key && key === lastKey && now - lastAt < 2000)) {
    undoStack.push(snapshot);
    if (undoStack.length > LIMIT) undoStack.shift();
  }
  lastKey = key;
  lastAt = now;
  redoStack = [];
  snapshot = next;
  state.dirty = true;
  emit(change);
}

function restore(text) {
  snapshot = text;
  state.project = JSON.parse(text);
  state.slide = Math.min(state.slide, state.project.slides.length - 1);
  state.selection = [];
  state.dirty = true;
  lastKey = null;
  emit({});
}

export function undo() {
  if (!undoStack.length) return;
  redoStack.push(snapshot);
  restore(undoStack.pop());
}

export function redo() {
  if (!redoStack.length) return;
  undoStack.push(snapshot);
  restore(redoStack.pop());
}

export const canUndo = () => undoStack.length > 0;
export const canRedo = () => redoStack.length > 0;

/** Replace the whole document (new / open). */
export function replaceProject(project, file = null, { dirty = false } = {}) {
  state.project = loadProject(project);
  state.slide = 0;
  state.chartId = state.project.slides[0].charts[0]?.id || null;
  state.selection = [];
  state.file = file;
  state.dirty = dirty;
  undoStack = [];
  redoStack = [];
  lastKey = null;
  snapshot = serializeProject(state.project);
  emit({});
}

export function select(items, tab) {
  state.selection = items;
  if (items[0]?.chart) state.chartId = items[0].chart;
  if (tab) state.tab = tab;
  emit({ selectionOnly: true });
}

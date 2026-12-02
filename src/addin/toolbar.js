// The small button strip that appears under a selected chart on the slide.
// The buttons are ordinary shapes named "CCUI·action·chartId"; selecting one runs its action.
// They exist only while the chart is selected and are removed before anything is saved or redrawn.

export const UI_PREFIX = 'CCUI';

export const TOOLBAR_BUTTONS = [
  { action: 'data', label: 'Data', width: 34, tip: 'Edit the numbers' },
  { action: 'excel', label: 'Excel', width: 38, tip: 'Edit the numbers in Excel' },
  { action: 'annotate_cagr', label: 'CAGR', width: 38, tip: 'Add a CAGR arrow' },
  { action: 'annotate_diff', label: 'Diff', width: 32, tip: 'Add a difference arrow' },
  { action: 'annotate_mean', label: 'Avg', width: 32, tip: 'Add an average line' },
  { action: 'add_text', label: 'Text', width: 34, tip: 'Add a text box' },
];

/** The labelled buttons shown above a clicked chart. Words, not icons: there are no tooltips on a slide. */
export const RING_BUTTONS = [
  { action: 'excel', label: 'Excel', width: 44, color: '#1D7A3F', tip: 'Edit the numbers in Excel' },
  { action: 'data', label: 'Numbers', width: 58, color: '#17233F', tip: 'Edit the numbers in the Chart Craft pane' },
  { action: 'annotate_cagr', label: '+ CAGR', width: 52, color: '#17233F', tip: 'Add a growth-rate arrow' },
  { action: 'annotate_diff', label: '+ Top change', width: 70, color: '#17233F', tip: 'Add an arrow for the change between two column tops' },
  { action: 'annotate_level', label: '+ Level change', width: 78, color: '#17233F', tip: 'Add an arrow for the change between two levels of a column' },
  { action: 'annotate_mean', label: '+ Average', width: 66, color: '#17233F', tip: 'Add an average line' },
  { action: 'add_text', label: '+ Text', width: 50, color: '#17233F', tip: 'Add a text box' },
  { action: 'delete', label: 'Delete', width: 50, color: '#B3261E', tip: 'Delete the chart' },
];

export const RING_HEIGHT = 22;
export const RING_GAP = 4;

/** A row of labelled buttons just above the chart's top-left corner (below it when there is no room). */
export function ringLayout(box, slide, buttons = RING_BUTTONS) {
  const total = buttons.reduce((sum, b) => sum + b.width, 0) + (buttons.length - 1) * RING_GAP;
  let top = box.top - RING_HEIGHT - 4;
  if (top < 0) top = Math.min(box.top + box.height + 4, slide.height - RING_HEIGHT);
  let left = Math.max(2, Math.min(box.left, slide.width - total - 2));
  return buttons.map((b) => {
    const placed = { ...b, left, top, height: RING_HEIGHT };
    left += b.width + RING_GAP;
    return placed;
  });
}

export const BUTTON_HEIGHT = 18;
export const BUTTON_GAP = 3;

/** Buttons while an arrow's ends are being moved. `end` is the end that the next anchor click moves. */
export const anchorButtons = ({ end, diff, mode }) => [
  { action: 'tail', label: `${end === 'tail' ? '● ' : ''}Start`, width: 44 },
  { action: 'head', label: `${end === 'head' ? '● ' : ''}End`, width: 38 },
  ...(diff ? [
    { action: 'pct', label: `${mode !== 'abs' ? '● ' : ''}%`, width: 32 },
    { action: 'fig', label: `${mode === 'abs' ? '● ' : ''}Figure`, width: 46 },
  ] : []),
  { action: 'done', label: 'Done', width: 34 },
];

const EXTRA_ACTIONS = ['tail', 'head', 'pct', 'fig', 'done', 'delete', 'annotate_level'];

export const uiName = (action, chartId) => `${UI_PREFIX}·${action}·${chartId}`;
export const anchorName = (index, chartId) => `${UI_PREFIX}·anchor:${index}·${chartId}`;
export const ghostName = (index, chartId) => `${UI_PREFIX}·ghost:${index}·${chartId}`;
export const isUiName = (name) => typeof name === 'string' && name.startsWith(`${UI_PREFIX}·`);

export function parseUiName(name) {
  if (!isUiName(name)) return null;
  const [, action, ...rest] = name.split('·');
  const chartId = rest.join('·');
  if (!chartId) return null;
  const anchor = /^anchor:(\d+)$/.exec(action);
  if (anchor) return { action: 'anchor', index: Number(anchor[1]), chartId };
  if (/^ghost:\d+$/.test(action)) return { action: 'ghost', chartId };
  return TOOLBAR_BUTTONS.some((b) => b.action === action) || EXTRA_ACTIONS.includes(action) ? { action, chartId } : null;
}

/**
 * Where the buttons go: in the grey area just below the slide, lined up with the chart's
 * left edge. Shapes outside the slide are never shown in a slide show, printed or exported,
 * even if the chart is still selected at that moment. All in points.
 */
export function toolbarLayout(box, slide, buttons = TOOLBAR_BUTTONS) {
  const total = buttons.reduce((s, b) => s + b.width, 0) + BUTTON_GAP * (buttons.length - 1);
  const top = slide.height + 6;
  let left = Math.max(0, Math.min(box.left, slide.width - total));
  return buttons.map((b) => {
    const placed = { ...b, left, top, height: BUTTON_HEIGHT };
    left += b.width + BUTTON_GAP;
    return placed;
  });
}

export const ANCHOR_SIZE = 10;

/**
 * The dotted preview of an arrow end before it is placed: points along the new arrow, and where its
 * label goes. `line` is [x1, y1, x2, y2] in slide points.
 */
export function ghostPoints(line, spacing = 12) {
  const [x1, y1, x2, y2] = line;
  const n = Math.max(4, Math.min(28, Math.round(Math.hypot(x2 - x1, y2 - y1) / spacing)));
  return Array.from({ length: n + 1 }, (_, i) => ({ x: x1 + ((x2 - x1) * i) / n, y: y1 + ((y2 - y1) * i) / n }));
}

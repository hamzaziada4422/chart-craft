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

const EXTRA_ACTIONS = ['tail', 'head', 'pct', 'fig', 'done'];

export const uiName = (action, chartId) => `${UI_PREFIX}·${action}·${chartId}`;
export const anchorName = (index, chartId) => `${UI_PREFIX}·anchor:${index}·${chartId}`;
export const isUiName = (name) => typeof name === 'string' && name.startsWith(`${UI_PREFIX}·`);

export function parseUiName(name) {
  if (!isUiName(name)) return null;
  const [, action, ...rest] = name.split('·');
  const chartId = rest.join('·');
  if (!chartId) return null;
  const anchor = /^anchor:(\d+)$/.exec(action);
  if (anchor) return { action: 'anchor', index: Number(anchor[1]), chartId };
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

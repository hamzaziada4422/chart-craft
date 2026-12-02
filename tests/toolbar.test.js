import test from 'node:test';
import assert from 'node:assert/strict';
import { toolbarLayout, uiName, parseUiName, isUiName, TOOLBAR_BUTTONS, BUTTON_HEIGHT } from '../src/addin/toolbar.js';
import { allCommands } from '../src/addin/commands.js';
import { parseShapeName } from '../src/core/export/readback.js';

const slide = { width: 960, height: 540 };

test('button names round-trip and never look like chart parts', () => {
  const name = uiName('annotate_cagr', 'c1a-2');
  assert.deepEqual(parseUiName(name), { action: 'annotate_cagr', chartId: 'c1a-2' });
  assert.ok(isUiName(name));
  assert.equal(parseShapeName(name), null);
  assert.equal(parseUiName('CCUI·nonsense·c1'), null);
  assert.equal(parseUiName('Rectangle 4'), null);
});

test('every button either has its own handler or is a ribbon command', () => {
  const ribbon = new Set(allCommands().map((c) => c.id));
  for (const b of TOOLBAR_BUTTONS) assert.ok(['data', 'excel'].includes(b.action) || ribbon.has(b.action), b.action);
});

test('the strip sits in the grey area below the slide, so it can never be shown or printed', () => {
  for (const box of [{ left: 100, top: 100, width: 400, height: 300 }, { left: 0, top: 0, width: 960, height: 540 }, { left: 900, top: 100, width: 60, height: 100 }]) {
    const strip = toolbarLayout(box, slide);
    assert.ok(strip.every((b) => b.top >= slide.height), 'entirely outside the slide');
    assert.ok(strip.every((b, i) => i === 0 || b.left > strip[i - 1].left + strip[i - 1].width - 0.01), 'buttons do not overlap');
    assert.ok(strip.at(-1).left + strip.at(-1).width <= slide.width, 'stays within the slide width');
  }
  assert.equal(toolbarLayout({ left: 100, top: 0, width: 10, height: 10 }, slide)[0].left, 100, 'lines up with the chart');
});

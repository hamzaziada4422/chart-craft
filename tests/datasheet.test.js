import test from 'node:test';
import assert from 'node:assert/strict';

// remapReferences lives in the renderer module, which needs a DOM; pull it out of the source text
import fs from 'node:fs';
const src = fs.readFileSync(new URL('../src/renderer/datasheet.js', import.meta.url), 'utf8');
const body = src.slice(src.indexOf('export function remapReferences'), src.indexOf('export function initSheet'));
const remapReferences = new Function(`${body.replace('export function', 'function')}; return remapReferences;`)();

const chart = () => ({
  type: 'stacked',
  options: {
    annotations: [{ type: 'cagr', from: 0, to: 4 }, { type: 'diff', from: { cat: 3 }, to: { cat: 4 } }],
    pointOpts: { '0:1': { color: '#f00' }, '2:3': { color: '#0f0' } },
    labelOffsets: { 'seg:0:3': [1, 2], 'total:2': [3, 4] },
    categoryGaps: { 2: 5 },
  },
});

test('inserting a column keeps arrows and overrides on the same data', () => {
  const c = chart();
  remapReferences(c, 'category', 2, +1);
  assert.deepEqual(c.options.annotations[0], { type: 'cagr', from: 0, to: 5 });
  assert.equal(c.options.annotations[1].from.cat, 4);
  assert.deepEqual(Object.keys(c.options.pointOpts).sort(), ['0:1', '2:4']);
  assert.deepEqual(Object.keys(c.options.labelOffsets).sort(), ['seg:0:4', 'total:3']);
  assert.deepEqual(Object.keys(c.options.categoryGaps), ['3']);
});

test('deleting a column drops only what pointed at it', () => {
  const c = chart();
  remapReferences(c, 'category', 1, -1);
  assert.deepEqual(Object.keys(c.options.pointOpts), ['2:2']);
  assert.equal(c.options.annotations[0].to, 3);
});

test('deleting a series keeps the other series colours', () => {
  const c = chart();
  remapReferences(c, 'series', 0, -1);
  assert.deepEqual(Object.keys(c.options.pointOpts), ['1:3']);
});

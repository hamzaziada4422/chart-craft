import test from 'node:test';
import assert from 'node:assert/strict';
import { parseNumber, formatNumber, formatPercent, niceTicks } from '../src/core/format.js';
import { cagr, difference, periodsBetween, resolveWaterfall, linearRegression, parseDate, parseYear } from '../src/core/calc.js';
import { parseDelimited, toDelimited, categoryData, pointData, transposeSheet } from '../src/core/data.js';
import { createZip, readZip } from '../src/core/zip.js';
import { sliceRange } from '../src/core/import/xlsx.js';

test('numbers are parsed the way spreadsheets write them', () => {
  assert.equal(parseNumber('1,234.5'), 1234.5);
  assert.equal(parseNumber('(12)'), -12);
  assert.equal(parseNumber('45%'), 0.45);
  assert.equal(parseNumber('12,5'), 12.5);
  assert.equal(parseNumber('$ 1,000'), 1000);
  assert.equal(parseNumber('abc'), null);
  assert.equal(parseNumber(''), null);
});

test('number formatting', () => {
  assert.equal(formatNumber(1234567, { decimals: 0 }), '1,234,567');
  assert.equal(formatNumber(-5, { negativeParens: true, decimals: 0 }), '(5)');
  assert.equal(formatNumber(5, { plusSign: true, decimals: 0 }), '+5');
  assert.equal(formatNumber(2500000, { scale: 1e6, suffix: 'm', decimals: 1 }), '2.5m');
  assert.equal(formatNumber(-0.001, { decimals: 0 }), '0');
  assert.equal(formatPercent(0.1234, 1, true), '+12.3%');
  assert.equal(formatPercent(null), 'n/a');
  assert.deepEqual(niceTicks(0, 97, 5), [0, 20, 40, 60, 80, 100]);
});

test('CAGR and differences', () => {
  assert.ok(Math.abs(cagr(100, 121, 2) - 0.1) < 1e-12);
  assert.equal(cagr(-1, 5, 2), null);
  assert.equal(periodsBetween('2021', '2025E', 1), 4);
  assert.equal(periodsBetween('FY22', 'FY24', 9), 2);
  assert.equal(periodsBetween('North', 'South', 3), 3);
  assert.equal(periodsBetween('2024-01-01', '2025-07-01', 1), 1.5);
  assert.equal(difference(80, 100, 'rel'), 0.25);
  assert.equal(difference(80, 100, 'abs'), 20);
  assert.equal(difference(80, 100, 'relrev'), -0.2);
  assert.equal(difference(0, 1), null);
  assert.equal(parseYear('2024A'), 2024);
  assert.equal(parseDate('31/02/2025'), null);
  assert.equal(parseDate('Q3 2025'), Date.UTC(2025, 6, 1));
});

test('waterfall totals, build-down, backwards totals and breaks', () => {
  const up = resolveWaterfall([['100'], ['20'], ['-50'], ['e']]);
  assert.deepEqual(up.map((c) => c.end), [100, 120, 70, 70]);
  assert.equal(up[3].segments[0].value, 70);
  assert.equal(up[2].segments[0].from, 120);
  const back = resolveWaterfall([['e'], ['20'], ['-5'], ['100']]);
  assert.equal(back[0].segments[0].value, 85);
  assert.equal(back[3].end, 100);
  const broken = resolveWaterfall([['10'], ['5'], ['7'], ['e']], { breaks: [2] });
  assert.deepEqual(broken.map((c) => c.end), [10, 15, 7, 7]);
  const stacked = resolveWaterfall([['10', '5'], ['3', '-1'], ['e', '']]);
  assert.equal(stacked[2].end, 17);
});

test('regression, clipboard text and datasheet views', () => {
  const fit = linearRegression([{ x: 1, y: 3 }, { x: 2, y: 5 }, { x: 3, y: 7 }]);
  assert.equal(fit.slope, 2);
  assert.equal(fit.r2, 1);
  assert.deepEqual(parseDelimited('a\t"b\nc"\n1\t2'), [['a', 'b\nc'], ['1', '2']]);
  assert.deepEqual(parseDelimited('x;y\n1,5;2'), [['x', 'y'], ['1,5', '2']]);
  assert.equal(toDelimited([['a,b', 'c']], ','), '"a,b",c');
  const view = categoryData([['', 'A'], ['100%=', '200'], ['S', '50'], ['', '']]);
  assert.deepEqual([view.hundred, view.series.length], [[200], 1]);
  assert.equal(pointData([['Label', 'X', 'Y'], ['p', '1', '2'], ['bad', '', '2']]).points.length, 1);
  assert.deepEqual(transposeSheet([['a', 'b'], ['c', 'd']]), [['a', 'c'], ['b', 'd']]);
  assert.deepEqual(sliceRange([['a', 'b', 'c'], ['d', 'e', 'f']], 'B1:C2'), [['b', 'c'], ['e', 'f']]);
  assert.throws(() => sliceRange([['a']], 'nonsense'));
});

test('zip round trip', async () => {
  const bytes = await createZip([{ name: 'a.txt', data: 'hello '.repeat(100) }, { name: 'dir/é.bin', data: new Uint8Array([1, 2, 3]) }]);
  const zip = readZip(bytes);
  assert.equal(new TextDecoder().decode(await zip.get('a.txt')()), 'hello '.repeat(100));
  assert.deepEqual([...await zip.get('dir/é.bin')()], [1, 2, 3]);
  assert.throws(() => readZip(new Uint8Array(40)));
});

test('tolerant number parsing and Excel-style rounding', () => {
  assert.equal(parseNumber('€1.2m'), 1200000);
  assert.equal(parseNumber('1.2k'), 1200);
  assert.equal(parseNumber('2bn'), 2e9);
  assert.equal(parseNumber('12x'), 12);
  assert.equal(parseNumber('CHF 12'), 12);
  assert.equal(parseNumber('12 EUR'), 12);
  assert.equal(parseNumber('$(12)'), -12);
  assert.equal(parseNumber('12-'), -12);
  assert.equal(parseNumber('1.234,56'), 1234.56);
  assert.equal(parseNumber('1.234.567,89'), 1234567.89);
  assert.equal(parseNumber('1e400'), null);
  assert.equal(parseNumber('–'), null);
  assert.equal(parseNumber('n/a'), null);
  assert.equal(formatNumber(1.005, { decimals: 2 }), '1.01');
  assert.equal(formatNumber(2.675, { decimals: 2 }), '2.68');
  assert.equal(formatNumber(-1.005, { decimals: 2 }), '-1.01');
  assert.equal(formatNumber(0.004), '0.004');
  assert.equal(formatNumber(1.5), '1.5');
  assert.equal(formatNumber(100), '100');
});

test('number parsing: bracketed negatives with units, European thousands, leading-zero decimal comma', () => {
  assert.equal(parseNumber('€(0.8)m'), -800000);
  assert.equal(parseNumber('(1,200)k'), -1200000);
  assert.equal(parseNumber('1.000.000'), 1000000);
  assert.equal(parseNumber('0,125'), 0.125);
  assert.equal(parseNumber('1,234'), 1234);
  assert.equal(parseNumber('12,5'), 12.5);
});

// The datasheet is a plain grid of strings. Row 0 holds category names, column 0 series names.
// Each chart family interprets the grid through the helpers below.

import { parseNumber } from './format.js';
import { isEquals } from './calc.js';

export function normalizeSheet(sheet) {
  const rows = (sheet?.length ? sheet : [['']]).map((r) => r.map((c) => (c == null ? '' : String(c))));
  const width = Math.max(1, ...rows.map((r) => r.length));
  return rows.map((r) => r.concat(Array(width - r.length).fill('')));
}

/** Drop fully blank trailing rows and columns. */
export function trimSheet(sheet) {
  const rows = normalizeSheet(sheet);
  let h = rows.length;
  while (h > 1 && rows[h - 1].every((c) => !c.trim())) h--;
  let w = rows[0].length;
  while (w > 1 && rows.slice(0, h).every((r) => !r[w - 1].trim())) w--;
  return rows.slice(0, h).map((r) => r.slice(0, w));
}

export const transposeSheet = (sheet) => {
  const s = normalizeSheet(sheet);
  return s[0].map((_, c) => s.map((r) => r[c]));
};

const HUNDRED = /^100\s*%\s*=?$/;

/**
 * Category/series view: {categories, series:[{name, values, raw, index, row}], hundred, widths}
 * "100%=" rows supply the datasheet 100% value; a "Width" row sets unit-Mekko column widths.
 */
export function categoryData(sheet, { widthRow = false } = {}) {
  const s = trimSheet(sheet);
  const header = s[0] || [''];
  const categories = header.slice(1);
  const series = [];
  let hundred = null;
  let widths = null;
  for (let r = 1; r < s.length; r++) {
    const name = s[r][0].trim();
    const raw = s[r].slice(1);
    if (HUNDRED.test(name)) {
      hundred = raw.map(parseNumber);
      continue;
    }
    if (widthRow && /^width$/i.test(name)) {
      widths = raw.map(parseNumber);
      continue;
    }
    if (!name && raw.every((c) => !c.trim())) continue;
    series.push({
      name,
      raw,
      values: raw.map((c) => (isEquals(c) ? null : parseNumber(c))),
      index: series.length,
      row: r,
      // every typed number ends in %: label the series as a percentage
      percent: raw.some((c) => parseNumber(c) != null) && raw.filter((c) => parseNumber(c) != null).every((c) => /%\s*$/.test(String(c))),
    });
  }
  return { categories, series, hundred, widths };
}

/** Scatter view. Header row names the columns: Label | X | Y | Size | Group */
export function pointData(sheet) {
  const s = trimSheet(sheet);
  const head = (s[0] || []).map((c) => c.trim().toLowerCase());
  const find = (names, fallback) => {
    const i = head.findIndex((h) => names.some((n) => h === n || h.startsWith(`${n} `) || h.startsWith(`${n}(`)));
    return i >= 0 ? i : fallback;
  };
  const cols = {
    label: find(['label', 'name'], 0),
    x: find(['x'], 1),
    y: find(['y'], 2),
    size: find(['size', 'bubble'], 3),
    group: find(['group', 'series'], 4),
  };
  const points = [];
  for (let r = 1; r < s.length; r++) {
    const x = parseNumber(s[r][cols.x]);
    const y = parseNumber(s[r][cols.y]);
    if (x == null || y == null) continue;
    points.push({
      row: r,
      label: (s[r][cols.label] || '').trim(),
      x,
      y,
      size: parseNumber(s[r][cols.size]),
      group: (s[r][cols.group] || '').trim(),
    });
  }
  return {
    points,
    xName: s[0]?.[cols.x] || 'X',
    yName: s[0]?.[cols.y] || 'Y',
    sizeName: s[0]?.[cols.size] || 'Size',
  };
}

/** Parse clipboard text (tab separated from Excel, or CSV) into a grid. */
export function parseDelimited(text, delimiter) {
  const src = String(text).replace(/^﻿/, '');
  const firstLine = src.split(/\r?\n/, 1)[0] || '';
  const d = delimiter || (firstLine.includes('\t') ? '\t' : firstLine.split(';').length > firstLine.split(',').length ? ';' : ',');
  const rows = [];
  let row = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (quoted) {
      if (ch === '"' && src[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"' && cell === '') quoted = true;
    else if (ch === d) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && src[i + 1] === '\n') i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
    } else cell += ch;
  }
  if (cell !== '' || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

export function toDelimited(sheet, delimiter = '\t') {
  const quote = (c) => (c.includes(delimiter) || /["\r\n]/.test(c) ? `"${c.replace(/"/g, '""')}"` : c);
  return normalizeSheet(sheet).map((r) => r.map(quote).join(delimiter)).join('\n');
}

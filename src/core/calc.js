// Pure calculations: CAGR, differences, waterfall resolution, regression, dates.

import { parseNumber } from './format.js';

const MS_DAY = 86400000;

/** Parse dates: ISO, d/m/y, "Jan 2025", "Q3 2025", Excel serials. Returns UTC ms or null. */
export function parseDate(raw) {
  if (raw == null) return null;
  const s = String(raw).trim();
  if (!s) return null;
  let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return utc(+m[1], +m[2], +m[3]);
  if ((m = s.match(/^(\d{4})-(\d{1,2})$/))) return utc(+m[1], +m[2], 1);
  if ((m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/))) return utc(+m[1], +m[2], +m[3]);
  const monthNames = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  if ((m = s.match(/^([A-Za-z]{3,9})\.? (\d{1,2})(?:st|nd|rd|th)?,? (\d{4})$/))) { // March 4, 2026
    const mo = monthNames.indexOf(m[1].slice(0, 3).toLowerCase());
    if (mo >= 0) return utc(+m[3], mo + 1, +m[2]);
  }
  if ((m = s.match(/^(\d{1,2}) ([A-Za-z]{3,9})\.?,? (\d{4})$/))) { // 4 March 2026
    const mo = monthNames.indexOf(m[2].slice(0, 3).toLowerCase());
    if (mo >= 0) return utc(+m[3], mo + 1, +m[1]);
  }
  if ((m = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{2,4})$/))) {
    let [, a, b, y] = m.map(Number);
    if (y < 100) y += 2000;
    // Day-first unless the second field can only be a day (US style).
    return b > 12 ? utc(y, a, b) : utc(y, b, a);
  }
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  if ((m = s.match(/^(\d{1,2})[ -]([A-Za-z]{3,9})[ -](\d{2,4})$/))) {
    const mo = months.indexOf(m[2].slice(0, 3).toLowerCase());
    if (mo >= 0) return utc(+m[3] < 100 ? +m[3] + 2000 : +m[3], mo + 1, +m[1]);
  }
  if ((m = s.match(/^([A-Za-z]{3,9})[ '\-]+(\d{2,4})$/))) {
    const mo = months.indexOf(m[1].slice(0, 3).toLowerCase());
    if (mo >= 0) return utc(+m[2] < 100 ? +m[2] + 2000 : +m[2], mo + 1, 1);
  }
  if ((m = s.match(/^Q([1-4])[ '\-]*(\d{2,4})$/i))) {
    return utc(+m[2] < 100 ? +m[2] + 2000 : +m[2], (+m[1] - 1) * 3 + 1, 1);
  }
  if (/^\d{5}$/.test(s)) return Date.UTC(1899, 11, 30) + Number(s) * MS_DAY; // Excel serial
  return null;
}

function utc(y, m, d) {
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  const t = Date.UTC(y, m - 1, d);
  return new Date(t).getUTCDate() === d ? t : null;
}

/** Year number from category labels such as 2024, FY24, 2026E, '25, CY2023. */
export function parseYear(label) {
  const s = String(label ?? '').trim();
  let m = s.match(/^(?:FY|CY)?\s*((?:19|20|21)\d{2})\s*(?:[AEFBP]|PF)?$/i);
  if (m) return Number(m[1]);
  m = s.match(/^(?:(?:FY|CY)\s*'?|')(\d{2})\s*(?:[AEFBP]|PF)?$/i);
  if (m) return 2000 + Number(m[1]);
  return null;
}

/** 30/360 year fraction between two timestamps. */
export function yearFraction360(a, b) {
  const d1 = new Date(a);
  const d2 = new Date(b);
  const day1 = Math.min(d1.getUTCDate(), 30);
  const day2 = Math.min(d2.getUTCDate(), 30);
  return (
    (d2.getUTCFullYear() - d1.getUTCFullYear()) +
    (d2.getUTCMonth() - d1.getUTCMonth()) / 12 +
    (day2 - day1) / 360
  );
}

/** Number of years between two category labels, falling back to the index distance. */
export function periodsBetween(fromLabel, toLabel, indexDistance) {
  const y1 = parseYear(fromLabel);
  const y2 = parseYear(toLabel);
  if (y1 != null && y2 != null && y1 !== y2) return Math.abs(y2 - y1);
  const d1 = parseDate(fromLabel);
  const d2 = parseDate(toLabel);
  if (d1 != null && d2 != null && d1 !== d2) return Math.abs(yearFraction360(d1, d2));
  return Math.abs(indexDistance);
}

/** Compound annual growth rate. null when undefined (non-positive values or zero periods). */
export function cagr(start, end, periods) {
  if (!(start > 0) || !(end >= 0) || !(periods > 0)) return null;
  return (end / start) ** (1 / periods) - 1;
}

/** Difference between two values. mode: 'rel' | 'relrev' | 'abs' */
export function difference(from, to, mode = 'rel') {
  if (from == null || to == null) return null;
  if (mode === 'abs') return to - from;
  if (mode === 'relrev') return to === 0 ? null : (from - to) / Math.abs(to);
  return from === 0 ? null : (to - from) / Math.abs(from);
}

export const isEquals = (cell) => String(cell ?? '').trim().toLowerCase() === 'e';

/**
 * Resolve a waterfall.
 * @param {Array<Array<string|number>>} columns  raw cells per category (one entry per series)
 * @param {{breaks?: number[], from?: Object<number, number>}} opts
 *   breaks: category indices that start a new summation
 *   from: category -> earlier category whose level its connector starts at
 * Returns per category: {segments:[{series,value,from,to,isTotal}], start, end, isTotal}
 */
export function resolveWaterfall(columns, opts = {}) {
  const breaks = new Set(opts.breaks || []);
  const parsed = columns.map((cells) =>
    cells.map((c) => (isEquals(c) ? 'e' : parseNumber(c))),
  );

  // An "e" in the first column is calculated backwards from the right-most explicit column.
  if (parsed.length > 1 && parsed[0].includes('e')) {
    const lastIndex = parsed.length - 1;
    if (!parsed[lastIndex].includes('e')) {
      const target = sum(parsed[lastIndex]);
      let deltas = 0;
      for (let i = 1; i < lastIndex; i++) if (!parsed[i].includes('e')) deltas += sum(parsed[i]);
      const own = sum(parsed[0].filter((v) => v !== 'e'));
      const slot = parsed[0].indexOf('e');
      parsed[0][slot] = target - deltas - own;
      parsed[lastIndex].isClosing = true;
    }
  }

  let running = 0;
  const ends = [];
  return parsed.map((cells, ci) => {
    const source = opts.from?.[ci];
    if (Number.isInteger(source) && source >= 0 && source < ci) running = ends[source];
    if (breaks.has(ci)) running = 0;
    const eSlot = cells.indexOf('e');
    const isTotal = eSlot >= 0;
    const isClosing = Boolean(cells.isClosing);
    const segments = [];
    if (isTotal) {
      const others = sum(cells.filter((v) => v !== 'e'));
      const rest = running - others;
      // Build the total column from the baseline upwards.
      let level = 0;
      cells.forEach((v, si) => {
        const value = v === 'e' ? rest : v;
        if (value == null) return;
        segments.push({ series: si, value, from: level, to: level + value, isTotal: true });
        level += value;
      });
      const end = running;
      ends[ci] = end;
      return { segments, start: 0, end, isTotal: true };
    }
    // Closing column of a backwards calculation, or first column of a new sum: grounded.
    const grounded = isClosing || ci === 0 || breaks.has(ci);
    const start = grounded ? 0 : running;
    let level = start;
    cells.forEach((v, si) => {
      if (v == null) return;
      segments.push({ series: si, value: v, from: level, to: level + v, isTotal: grounded });
      level += v;
    });
    running = level;
    ends[ci] = level;
    return { segments, start, end: level, isTotal: grounded };
  });
}

function sum(values) {
  return values.reduce((a, v) => a + (typeof v === 'number' ? v : 0), 0);
}

/** Least squares regression line, or null if fewer than two distinct x values. */
export function linearRegression(points) {
  const n = points.length;
  if (n < 2) return null;
  const mx = points.reduce((a, p) => a + p.x, 0) / n;
  const my = points.reduce((a, p) => a + p.y, 0) / n;
  let sxx = 0;
  let sxy = 0;
  let syy = 0;
  for (const p of points) {
    sxx += (p.x - mx) ** 2;
    sxy += (p.x - mx) * (p.y - my);
    syy += (p.y - my) ** 2;
  }
  if (sxx === 0) return null;
  const slope = sxy / sxx;
  return { slope, intercept: my - slope * mx, r2: syy === 0 ? 1 : (sxy * sxy) / (sxx * syy) };
}

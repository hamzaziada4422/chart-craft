// Number parsing and formatting shared by the datasheet, labels and annotations.

const MAGNITUDE = { k: 1e3, m: 1e6, mn: 1e6, mm: 1e6, mio: 1e6, million: 1e6, b: 1e9, bn: 1e9, mrd: 1e9, billion: 1e9, t: 1e12, tn: 1e12 };
const CURRENCY_CODE = /\b(USD|EUR|GBP|CHF|JPY|CNY|CAD|AUD|SEK|NOK|DKK|INR|AED|SAR|EGP)\b/gi;

/**
 * Parse a datasheet cell into a number. Returns null for blank / non-numeric cells.
 * Understands 1,234.5 and 1.234,5, brackets and trailing minus for negatives, % (as a
 * ratio), currency symbols and codes, 1.2k / 1.2m / 1.2bn and a trailing x.
 */
export function parseNumber(raw) {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  if (raw == null) return null;
  let s = String(raw).trim().replace(/−|–|—/g, '-')
    .replace(/\s*\((est|e|a|p)\.?\)$/i, '') // "12 (est.)"
    .replace(/^[~≈]\s*|[*†‡]+$/g, ''); // "~12", "12*"
  if (!s || /^-+$/.test(s)) return null;
  if (/^(19|20)\d\d-$/.test(s)) return null; // a year header such as "2024-", not minus 2024
  s = s.replace(CURRENCY_CODE, '').replace(/[$€£¥\s '’]/g, '');
  s = s.replace(/^\(([^()]*)\)(%|[a-z]{1,7})$/i, '($1$2)'); // "(0.8)m" is the same as "(0.8m)"
  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1);
  }
  if (/^[+-]?\(.*\)$/.test(s)) {
    negative = true;
    s = s.replace(/^[+-]?\(/, '').slice(0, -1);
  }
  if (negative && s.startsWith('-')) s = s.slice(1); // "(-5)" is still -5
  if (/-$/.test(s) && !/^-/.test(s)) {
    negative = !negative;
    s = s.slice(0, -1);
  }
  let scale = 1;
  if (s.endsWith('%')) {
    scale = 0.01;
    s = s.slice(0, -1);
  } else {
    const mag = /^(.*?\d\.?)([a-z]{1,7})$/i.exec(s);
    if (mag && MAGNITUDE[mag[2].toLowerCase()]) {
      scale = MAGNITUDE[mag[2].toLowerCase()];
      s = mag[1];
    } else if (/\dx$/i.test(s)) s = s.slice(0, -1);
  }
  // "1,234.5" and "1.234,5" -> thousands separators; "12,5" -> decimal comma
  if (/^[+-]?[1-9]\d{0,2}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
  else if (/^[+-]?[1-9]\d{0,2}(\.\d{3}){2,}$/.test(s)) s = s.replace(/\./g, ''); // 1.000.000
  else if (/^[+-]?\d{1,3}(\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^[+-]?0,\d+$/.test(s) || /^[+-]?\d+,\d+$/.test(s) && !/^[+-]?\d{1,3},\d{3}$/.test(s)) s = s.replace(',', '.');
  else if (/^[+-]?\d{1,3},\d{3}$/.test(s)) s = s.replace(',', '');
  if (!/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(s)) return null;
  const n = Number(s) * scale;
  if (!Number.isFinite(n)) return null;
  return negative ? -n : n;
}

/** Round half away from zero on the decimal value, the way Excel does. */
export function roundTo(value, decimals) {
  if (!Number.isFinite(value)) return value;
  const clean = Number(value.toPrecision(15));
  const factor = 10 ** decimals;
  const scaled = Math.abs(clean) * factor;
  const rounded = Math.round(Number(scaled.toPrecision(15)));
  return Math.sign(clean) * rounded / factor;
}

const toFixedExcel = (value, decimals) => roundTo(Math.abs(value), decimals).toFixed(decimals);

export const DEFAULT_NUMBER_FORMAT = Object.freeze({
  decimals: 'auto',
  thousands: true,
  prefix: '',
  suffix: '',
  scale: 1,
  plusSign: false,
  negativeParens: false,
});

/** Pick enough decimals to show the data without noise (up to 2, or 4 for values below 0.1). */
export function autoDecimals(values, scale = 1) {
  let decimals = 0;
  for (const v of values) {
    if (v == null || !Number.isFinite(v)) continue;
    const x = Math.abs(v / scale);
    const cap = x > 0 && x < 0.1 ? 4 : 2;
    for (let d = decimals; d < cap; d++) {
      if (Math.abs(x - roundTo(x, d)) < 1e-9) break;
      decimals = d + 1;
    }
  }
  return decimals;
}

export function formatNumber(value, fmt = {}) {
  if (value == null || !Number.isFinite(value)) return '';
  const f = { ...DEFAULT_NUMBER_FORMAT, ...fmt };
  const scaled = value / (f.scale || 1);
  const decimals = f.decimals === 'auto' ? autoDecimals([scaled]) : Math.max(0, Number(f.decimals));
  let body = toFixedExcel(scaled, decimals);
  if (f.thousands) {
    const [int, frac] = body.split('.');
    body = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (frac !== undefined ? '.' + frac : '');
  }
  const isZero = Number(body.replace(/,/g, '')) === 0;
  const negative = scaled < 0 && !isZero;
  const text = `${f.prefix}${body}${f.suffix}`;
  if (negative) return f.negativeParens ? `(${text})` : `-${text}`;
  return f.plusSign && !isZero ? `+${text}` : text;
}

export function formatPercent(ratio, decimals = 0, plusSign = false) {
  if (ratio == null || !Number.isFinite(ratio)) return 'n/a';
  const pct = ratio * 100;
  const body = toFixedExcel(pct, decimals);
  const isZero = Number(body) === 0;
  const sign = pct < 0 && !isZero ? '-' : plusSign && !isZero ? '+' : '';
  return `${sign}${body}%`;
}

/** "Nice" axis ticks covering [min, max]. */
export function niceTicks(min, max, count = 5) {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return [0, 1];
  if (min > max) [min, max] = [max, min];
  if (max - min <= Math.abs(max) * 1e-9) max = min + (Math.abs(min) || 1);
  const span = max - min;
  const raw = span / Math.max(1, count);
  const mag = 10 ** Math.floor(Math.log10(raw));
  const norm = raw / mag;
  const step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const start = Math.floor(min / step + 1e-9) * step;
  const end = Math.ceil(max / step - 1e-9) * step;
  const ticks = [];
  for (let t = start; t <= end + step / 2; t += step) ticks.push(Number(t.toPrecision(12)));
  return ticks;
}

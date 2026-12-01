// Number parsing and formatting shared by the datasheet, labels and annotations.

/** Parse a datasheet cell into a number. Returns null for blank / non-numeric cells. */
export function parseNumber(raw) {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  if (raw == null) return null;
  let s = String(raw).trim();
  if (!s) return null;
  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1);
  }
  const percent = s.endsWith('%');
  s = s.replace(/[%$€£¥\s ]/g, '').replace(/−/g, '-');
  // "1,234.5" -> thousands separators; "12,5" -> decimal comma
  if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
  else if (/^[+-]?\d+,\d+$/.test(s)) s = s.replace(',', '.');
  if (!/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(s)) return null;
  const n = Number(s) * (percent ? 0.01 : 1);
  return negative ? -n : n;
}

export const DEFAULT_NUMBER_FORMAT = Object.freeze({
  decimals: 'auto',
  thousands: true,
  prefix: '',
  suffix: '',
  scale: 1,
  plusSign: false,
  negativeParens: false,
});

/** Pick enough decimals to show the data without noise (max 2). */
export function autoDecimals(values, scale = 1) {
  let decimals = 0;
  for (const v of values) {
    if (v == null || !Number.isFinite(v)) continue;
    const x = Math.abs(v / scale);
    for (let d = decimals; d < 2; d++) {
      if (Math.abs(x - Number(x.toFixed(d))) < 1e-9) break;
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
  let body = Math.abs(scaled).toFixed(decimals);
  if (f.thousands) {
    const [int, frac] = body.split('.');
    body = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (frac !== undefined ? '.' + frac : '');
  }
  const isZero = Number(Math.abs(scaled).toFixed(decimals)) === 0;
  const negative = scaled < 0 && !isZero;
  const text = `${f.prefix}${body}${f.suffix}`;
  if (negative) return f.negativeParens ? `(${text})` : `-${text}`;
  return f.plusSign && !isZero ? `+${text}` : text;
}

export function formatPercent(ratio, decimals = 0, plusSign = false) {
  if (ratio == null || !Number.isFinite(ratio)) return 'n/a';
  const pct = ratio * 100;
  const body = Math.abs(pct).toFixed(decimals);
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

// Colour schemes and typography.

export const PALETTES = {
  'Navy': ['#0B2D4F', '#1F5A8F', '#4C8CC4', '#8FBBE0', '#C5DCEF', '#7A808A', '#A9AFB8', '#5B6573'],
  'Teal': ['#0E4C4A', '#17807A', '#2FB3A4', '#82D3C8', '#C3ECE6', '#6B7280', '#9CA3AF', '#4B5563'],
  'Vivid': ['#1D4ED8', '#F97316', '#10B981', '#8B5CF6', '#EF4444', '#06B6D4', '#EAB308', '#64748B'],
  'Slate': ['#1E293B', '#475569', '#64748B', '#94A3B8', '#CBD5E1', '#7D8BA3', '#334155', '#A8B3C4'],
  'Forest': ['#14432A', '#2D6A4F', '#52966F', '#95C5A5', '#D3E9DA', '#8C7B65', '#B5A68F', '#6B5D4A'],
  'Plum': ['#3B1F4E', '#6B3A82', '#9C66B3', '#C79DD6', '#E9D5F0', '#7B7F88', '#A7ABB3', '#585C65'],
};

export const DEFAULT_STYLE = Object.freeze({
  palette: 'Navy',
  colors: null, // custom list overrides palette
  font: 'Arial',
  fontSize: 11,
  textColor: '#1F2328',
  lineColor: '#4B5058',
  gridColor: '#DADDE1',
  positive: '#2E8B57',
  negative: '#C0392B',
  total: '#0B2D4F',
  background: '#FFFFFF',
});

export function resolveStyle(style = {}) {
  const s = { ...DEFAULT_STYLE, ...style };
  const colors = s.colors?.length ? s.colors : PALETTES[s.palette] || PALETTES.Navy;
  return { ...s, colors };
}

const shade = (hex, amount) => {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex || '');
  if (!m) return hex;
  const n = parseInt(m[1], 16);
  const mix = (c) => Math.round(amount < 0 ? c * (1 + amount) : c + (255 - c) * amount);
  return `#${[(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => mix(c).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
};

/** Series colours repeat after the palette ends, each lap a little darker so series stay apart. */
export function seriesColor(style, i) {
  const n = style.colors.length;
  const lap = Math.floor(Math.max(0, i) / n);
  const base = style.colors[((i % n) + n) % n];
  return lap ? shade(base, -0.28 * Math.min(lap, 2)) : base;
}

const luminanceOf = (hex) => {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex || '');
  if (!m) return null;
  const n = parseInt(m[1], 16);
  const lin = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => {
    const x = c / 255;
    return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2];
};

/** The dark text colour or white, whichever has the higher contrast ratio on the fill. */
export function contrastText(hex, dark = '#1F2328') {
  const fill = luminanceOf(hex);
  if (fill == null) return dark;
  const ratio = (a, b) => (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
  return ratio(fill, luminanceOf(dark) ?? 0) >= ratio(fill, 1) ? dark : '#FFFFFF';
}

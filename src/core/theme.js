// Colour schemes and typography.

export const PALETTES = {
  'Navy': ['#0B2D4F', '#1F5A8F', '#4C8CC4', '#8FBBE0', '#C5DCEF', '#8A8F98', '#C4C8CE', '#E3E5E8'],
  'Teal': ['#0E4C4A', '#17807A', '#2FB3A4', '#82D3C8', '#C3ECE6', '#6B7280', '#B4BAC3', '#E2E5E9'],
  'Vivid': ['#1D4ED8', '#F97316', '#10B981', '#8B5CF6', '#EF4444', '#06B6D4', '#EAB308', '#64748B'],
  'Slate': ['#1E293B', '#475569', '#64748B', '#94A3B8', '#CBD5E1', '#E2E8F0', '#334155', '#A8B3C4'],
  'Forest': ['#14432A', '#2D6A4F', '#52966F', '#95C5A5', '#D3E9DA', '#8C7B65', '#C7BBA9', '#EAE4DA'],
  'Plum': ['#3B1F4E', '#6B3A82', '#9C66B3', '#C79DD6', '#E9D5F0', '#7B7F88', '#BEC1C7', '#E4E5E9'],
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

export const seriesColor = (style, i) => style.colors[((i % style.colors.length) + style.colors.length) % style.colors.length];

/** Black or white text, whichever reads better on the fill. */
export function contrastText(hex, dark = '#1F2328') {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex || '');
  if (!m) return dark;
  const n = parseInt(m[1], 16);
  const lin = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => {
    const x = c / 255;
    return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4;
  });
  const luminance = 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2];
  return luminance > 0.36 ? dark : '#FFFFFF';
}

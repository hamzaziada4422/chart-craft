// Draw the app icon and every ribbon icon (all original artwork) as PNG files.
import { writeFile, mkdir, rm } from 'node:fs/promises';
import { deflateSync } from 'node:zlib';
import { crc32 } from '../src/core/zip.js';
import { ribbon } from '../src/addin/commands.js';

function png(size, pixel) {
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      // 4 x 4 supersampling for smooth edges
      const sum = [0, 0, 0, 0];
      for (let sy = 0; sy < 4; sy++) {
        for (let sx = 0; sx < 4; sx++) {
          const c = pixel((x + (sx + 0.5) / 4) / size, (y + (sy + 0.5) / 4) / size);
          for (let k = 0; k < 3; k++) sum[k] += c[k] * c[3];
          sum[3] += c[3];
        }
      }
      const at = y * (size * 4 + 1) + 1 + x * 4;
      for (let k = 0; k < 3; k++) raw[at + k] = sum[3] ? Math.round(sum[k] / sum[3]) : 0;
      raw[at + 3] = Math.round((sum[3] / 16) * 255);
    }
  }
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type), data]);
    const out = Buffer.alloc(body.length + 8);
    out.writeUInt32BE(data.length, 0);
    body.copy(out, 4);
    out.writeUInt32BE(crc32(body), body.length + 4);
    return out;
  };
  const head = Buffer.alloc(13);
  head.writeUInt32BE(size, 0);
  head.writeUInt32BE(size, 4);
  head.set([8, 6, 0, 0, 0], 8);
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', head), chunk('IDAT', deflateSync(raw, { level: 9 })), chunk('IEND', Buffer.alloc(0))]);
}

// ---- tiny shape toolkit: each shape is a test (x, y) -> inside ----
const rect = (x0, y0, x1, y1, r = 0) => (x, y) => {
  if (x < x0 || x > x1 || y < y0 || y > y1) return false;
  const dx = Math.max(x0 + r - x, 0, x - (x1 - r));
  const dy = Math.max(y0 + r - y, 0, y - (y1 - r));
  return dx * dx + dy * dy <= r * r + 1e-9;
};
const frame = (x0, y0, x1, y1, t = 0.07, r = 0) => (x, y) => rect(x0, y0, x1, y1, r)(x, y) && !rect(x0 + t, y0 + t, x1 - t, y1 - t, Math.max(0, r - t))(x, y);
const disc = (cx, cy, r) => (x, y) => (x - cx) ** 2 + (y - cy) ** 2 <= r * r;
const ring = (cx, cy, r, t) => (x, y) => disc(cx, cy, r)(x, y) && !disc(cx, cy, r - t)(x, y);
const line = (x0, y0, x1, y1, t = 0.08) => (x, y) => {
  const dx = x1 - x0;
  const dy = y1 - y0;
  const k = Math.max(0, Math.min(1, ((x - x0) * dx + (y - y0) * dy) / (dx * dx + dy * dy || 1)));
  return Math.hypot(x - x0 - k * dx, y - y0 - k * dy) <= t / 2;
};
const poly = (...p) => (x, y) => {
  let inside = false;
  for (let i = 0, j = p.length - 1; i < p.length; j = i++) {
    if ((p[i][1] > y) !== (p[j][1] > y) && x < ((p[j][0] - p[i][0]) * (y - p[i][1])) / (p[j][1] - p[i][1]) + p[i][0]) inside = !inside;
  }
  return inside;
};

const BLUE = [46, 124, 214];
const DEEP = [31, 90, 143];
const GREY = [138, 147, 158];
const TEAL = [32, 168, 150];
const RED = [204, 72, 58];

const GLYPHS = {
  library: [[frame(0.08, 0.14, 0.7, 0.88, 0.08, 0.06), GREY], [ring(0.6, 0.56, 0.24, 0.09), BLUE], [line(0.75, 0.73, 0.93, 0.92, 0.12), BLUE]],
  column: [[rect(0.1, 0.5, 0.3, 0.88), BLUE], [rect(0.4, 0.3, 0.6, 0.88), DEEP], [rect(0.7, 0.12, 0.9, 0.88), BLUE]],
  line: [[line(0.1, 0.78, 0.38, 0.45, 0.1), BLUE], [line(0.38, 0.45, 0.62, 0.6, 0.1), BLUE], [line(0.62, 0.6, 0.9, 0.2, 0.1), BLUE], [disc(0.38, 0.45, 0.09), DEEP], [disc(0.62, 0.6, 0.09), DEEP], [disc(0.9, 0.2, 0.09), DEEP]],
  waterfall: [[rect(0.06, 0.55, 0.24, 0.9), DEEP], [rect(0.3, 0.34, 0.48, 0.55), TEAL], [rect(0.54, 0.2, 0.72, 0.34), TEAL], [rect(0.78, 0.2, 0.95, 0.9), DEEP]],
  pie: [[disc(0.5, 0.5, 0.42), BLUE], [(x, y) => disc(0.5, 0.5, 0.42)(x, y) && x > 0.5 && y < 0.5, TEAL]],
  gantt: [[rect(0.08, 0.16, 0.52, 0.3, 0.04), BLUE], [rect(0.32, 0.43, 0.76, 0.57, 0.04), DEEP], [rect(0.56, 0.7, 0.92, 0.84, 0.04), TEAL]],
  textbox: [[frame(0.08, 0.14, 0.92, 0.86, 0.07), GREY], [rect(0.26, 0.32, 0.74, 0.42), BLUE], [rect(0.45, 0.32, 0.55, 0.74), BLUE]],
  roundbox: [[rect(0.08, 0.24, 0.92, 0.76, 0.18), BLUE]],
  process: [[poly([0.05, 0.28], [0.34, 0.28], [0.5, 0.5], [0.34, 0.72], [0.05, 0.72]), DEEP], [poly([0.44, 0.28], [0.74, 0.28], [0.92, 0.5], [0.74, 0.72], [0.44, 0.72], [0.6, 0.5]), BLUE]],
  harvey: [[ring(0.5, 0.5, 0.42, 0.08), DEEP], [(x, y) => disc(0.5, 0.5, 0.38)(x, y) && (x > 0.5 || y > 0.5), DEEP]],
  checkbox: [[frame(0.12, 0.12, 0.88, 0.88, 0.08, 0.1), GREY], [line(0.28, 0.52, 0.44, 0.68, 0.12), TEAL], [line(0.44, 0.68, 0.74, 0.32, 0.12), TEAL]],
  connector: [[rect(0.06, 0.66, 0.28, 0.88), GREY], [rect(0.72, 0.12, 0.94, 0.34), GREY], [line(0.28, 0.72, 0.66, 0.34, 0.08), BLUE], [poly([0.72, 0.28], [0.52, 0.32], [0.68, 0.48]), BLUE]],
  table: [[frame(0.08, 0.14, 0.92, 0.86, 0.06), GREY], [rect(0.08, 0.14, 0.92, 0.34), BLUE], [rect(0.08, 0.56, 0.92, 0.62), GREY], [rect(0.36, 0.34, 0.42, 0.86), GREY], [rect(0.62, 0.34, 0.68, 0.86), GREY]],
  agenda: [0, 1, 2].flatMap((i) => [[rect(0.1, 0.16 + i * 0.27, 0.26, 0.32 + i * 0.27, 0.04), BLUE], [rect(0.36, 0.2 + i * 0.27, 0.92, 0.28 + i * 0.27), GREY]]),
  shapes: [[frame(0.1, 0.44, 0.56, 0.9, 0.08), GREY], [disc(0.68, 0.38, 0.28), BLUE]],
  datasheet: [[frame(0.08, 0.1, 0.92, 0.9, 0.07, 0.05), TEAL], [rect(0.08, 0.34, 0.92, 0.4), TEAL], [rect(0.08, 0.6, 0.92, 0.66), TEAL], [rect(0.38, 0.1, 0.44, 0.9), TEAL]],
  apply: [[(x, y) => ring(0.5, 0.52, 0.38, 0.1)(x, y) && !(x > 0.5 && y < 0.5), BLUE], [poly([0.5, 0.0], [0.76, 0.17], [0.5, 0.34]), BLUE], [line(0.34, 0.54, 0.46, 0.66, 0.1), TEAL], [line(0.46, 0.66, 0.68, 0.42, 0.1), TEAL]],
  cagr: [[rect(0.1, 0.62, 0.3, 0.9), GREY], [rect(0.4, 0.5, 0.6, 0.9), GREY], [rect(0.7, 0.38, 0.9, 0.9), GREY], [line(0.12, 0.4, 0.74, 0.14, 0.09), RED], [poly([0.9, 0.08], [0.66, 0.06], [0.76, 0.3]), RED]],
  import: [[frame(0.1, 0.5, 0.9, 0.92, 0.08), GREY], [rect(0.43, 0.08, 0.57, 0.5), TEAL], [poly([0.26, 0.42], [0.74, 0.42], [0.5, 0.72]), TEAL]],
  align: [[rect(0.1, 0.08, 0.18, 0.92), DEEP], [rect(0.26, 0.22, 0.88, 0.42), BLUE], [rect(0.26, 0.58, 0.62, 0.78), GREY]],
  distribute: [[rect(0.08, 0.18, 0.22, 0.82), BLUE], [rect(0.43, 0.18, 0.57, 0.82), GREY], [rect(0.78, 0.18, 0.92, 0.82), BLUE]],
  size: [[frame(0.08, 0.3, 0.46, 0.7, 0.08), BLUE], [frame(0.54, 0.3, 0.92, 0.7, 0.08), BLUE], [rect(0.2, 0.84, 0.8, 0.9), GREY], [rect(0.2, 0.1, 0.8, 0.16), GREY]],
  swap: [[line(0.14, 0.34, 0.72, 0.34, 0.1), BLUE], [poly([0.94, 0.34], [0.68, 0.16], [0.68, 0.52]), BLUE], [line(0.28, 0.68, 0.86, 0.68, 0.1), DEEP], [poly([0.06, 0.68], [0.32, 0.5], [0.32, 0.86]), DEEP]],
  decimals: [[disc(0.24, 0.7, 0.11), BLUE], [disc(0.72, 0.64, 0.11), DEEP], [line(0.76, 0.68, 0.62, 0.9, 0.1), DEEP], [line(0.24, 0.24, 0.72, 0.24, 0.08), GREY], [poly([0.86, 0.24], [0.66, 0.1], [0.66, 0.38]), GREY]],
};

const glyph = (layers) => (x, y) => {
  for (let i = layers.length - 1; i >= 0; i--) if (layers[i][0](x, y)) return [...layers[i][1], 1];
  return [0, 0, 0, 0];
};

function mark(inset) {
  return (u, v) => {
    if (!rect(inset, inset, 1 - inset, 1 - inset, (1 - 2 * inset) * 0.225)(u, v)) return [0, 0, 0, 0];
    const x = (u - inset) / (1 - 2 * inset);
    const y = (v - inset) / (1 - 2 * inset);
    for (const [left, top, color] of [[0.19, 0.55, [143, 187, 224]], [0.42, 0.4, [197, 220, 239]], [0.65, 0.22, [255, 255, 255]]]) {
      if (rect(left, top, left + 0.16, 0.79, 0.025)(x, y)) return [...color, 1];
    }
    const t = (x + y) / 2;
    return [11 + t * 20, 45 + t * 55, 79 + t * 70, 1];
  };
}

// one drawing per alignment button: a guide line and two bars against it
const bars = (guide, one, two) => [[rect(...guide), DEEP], [rect(...one), BLUE], [rect(...two), GREY]];
Object.assign(GLYPHS, {
  alignleft: bars([0.08, 0.06, 0.17, 0.94], [0.24, 0.2, 0.92, 0.43], [0.24, 0.57, 0.62, 0.8]),
  aligncenter: [[rect(0.14, 0.2, 0.86, 0.43), BLUE], [rect(0.28, 0.57, 0.72, 0.8), GREY], [rect(0.455, 0.04, 0.545, 0.96), DEEP]],
  alignright: bars([0.83, 0.06, 0.92, 0.94], [0.08, 0.2, 0.76, 0.43], [0.38, 0.57, 0.76, 0.8]),
  aligntop: bars([0.06, 0.08, 0.94, 0.17], [0.2, 0.24, 0.43, 0.92], [0.57, 0.24, 0.8, 0.62]),
  alignmiddle: [[rect(0.2, 0.14, 0.43, 0.86), BLUE], [rect(0.57, 0.28, 0.8, 0.72), GREY], [rect(0.04, 0.455, 0.96, 0.545), DEEP]],
  alignbottom: bars([0.06, 0.83, 0.94, 0.92], [0.2, 0.08, 0.43, 0.76], [0.57, 0.38, 0.8, 0.76]),
  onslide: [[frame(0.06, 0.14, 0.94, 0.86, 0.07, 0.04), GREY], [rect(0.3, 0.36, 0.7, 0.64), BLUE]],
  order: [[rect(0.1, 0.1, 0.58, 0.58, 0.05), GREY], [rect(0.34, 0.34, 0.9, 0.9, 0.05), BLUE]],
  group: [[frame(0.06, 0.06, 0.94, 0.94, 0.06, 0.06), GREY], [rect(0.2, 0.2, 0.52, 0.52), BLUE], [disc(0.66, 0.66, 0.18), DEEP]],
  fill: [[poly([0.14, 0.42], [0.46, 0.1], [0.78, 0.42], [0.46, 0.74]), BLUE], [disc(0.85, 0.62, 0.09), BLUE], [rect(0.08, 0.82, 0.92, 0.96), TEAL]],
  outline: [[line(0.24, 0.62, 0.72, 0.14, 0.16), GREY], [poly([0.14, 0.74], [0.2, 0.52], [0.36, 0.68]), DEEP], [rect(0.08, 0.82, 0.92, 0.96), BLUE]],
  fontcolor: [[line(0.5, 0.08, 0.22, 0.72, 0.12), DEEP], [line(0.5, 0.08, 0.78, 0.72, 0.12), DEEP], [rect(0.34, 0.45, 0.66, 0.54), DEEP], [rect(0.08, 0.82, 0.92, 0.96), RED]],
  textformat: [[rect(0.1, 0.14, 0.9, 0.24), DEEP], [rect(0.1, 0.38, 0.7, 0.46), GREY], [rect(0.1, 0.58, 0.9, 0.66), GREY], [rect(0.1, 0.78, 0.56, 0.86), GREY]],
  slides: [[frame(0.06, 0.2, 0.74, 0.76, 0.07, 0.04), GREY], [rect(0.72, 0.52, 0.82, 0.94), TEAL], [rect(0.56, 0.68, 0.98, 0.78), TEAL]],
});

const used = new Set(ribbon().flatMap((g) => g.controls.map((c) => c.icon)));
const missing = [...used].filter((name) => !GLYPHS[name]);
if (missing.length) throw new Error(`No drawing for: ${missing.join(', ')}`);

const addin = new URL('../src/addin/', import.meta.url);
await mkdir(new URL('../build/', import.meta.url), { recursive: true });
await rm(new URL('icons/', addin), { recursive: true, force: true });
await mkdir(new URL('icons/', addin), { recursive: true });
await writeFile(new URL('../build/icon.png', import.meta.url), png(1024, mark(0.085)));
for (const size of [16, 32, 80]) {
  await writeFile(new URL(`icons/app-${size}.png`, addin), png(size, mark(0)));
  for (const name of used) await writeFile(new URL(`icons/${name}-${size}.png`, addin), png(size, glyph(GLYPHS[name])));
}
console.log(`icons written: ${used.size + 1} drawings`);

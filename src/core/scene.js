// A tiny scene graph in slide points (960 x 540). Every renderer (screen, SVG,
// PNG, PDF, PowerPoint) consumes the same primitives, so exports match the screen.

export const SLIDE_W = 960;
export const SLIDE_H = 540;

// Advance widths (1/1000 em) of Arial for printable ASCII, used for label fitting.
const WIDTHS = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];

export function textWidth(text, size, bold = false) {
  let units = 0;
  for (const ch of String(text)) {
    const code = ch.codePointAt(0);
    if (code >= 32 && code <= 126) units += WIDTHS[code - 32];
    else units += code > 0x2e7f ? 1000 : 600;
  }
  return (units / 1000) * size * (bold ? 1.07 : 1);
}

export const lineHeight = (size) => size * 1.2;

/** Greedy word wrap into at most maxLines lines. */
export function wrapText(text, size, maxWidth, maxLines = 3, bold = false) {
  const out = [];
  for (const para of String(text).split('\n')) {
    let line = '';
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const next = line ? `${line} ${word}` : word;
      if (line && textWidth(next, size, bold) > maxWidth) {
        out.push(line);
        line = word;
      } else line = next;
    }
    out.push(line);
  }
  if (out.length > maxLines) {
    const kept = out.slice(0, maxLines);
    kept[maxLines - 1] = `${kept[maxLines - 1]}…`;
    return kept;
  }
  return out;
}

export class Scene {
  constructor(style) {
    this.style = style;
    this.items = [];
  }

  push(item) {
    this.items.push(item);
    return item;
  }

  rect(x, y, w, h, props = {}) {
    if (w < 0) { x += w; w = -w; }
    if (h < 0) { y += h; h = -h; }
    return this.push({ t: 'rect', x, y, w, h, ...props });
  }

  line(x1, y1, x2, y2, props = {}) {
    return this.push({ t: 'line', x1, y1, x2, y2, stroke: this.style.lineColor, sw: 0.75, ...props });
  }

  /** cmds: [['M',x,y], ['L',x,y], ['C',x1,y1,x2,y2,x,y], ['Z']] */
  path(cmds, props = {}) {
    return this.push({ t: 'path', cmds, ...props });
  }

  polygon(points, props = {}) {
    const cmds = points.map((p, i) => [i ? 'L' : 'M', p[0], p[1]]);
    cmds.push(['Z']);
    return this.path(cmds, props);
  }

  ellipse(cx, cy, rx, ry, props = {}) {
    return this.push({ t: 'ellipse', cx, cy, rx, ry, ...props });
  }

  /**
   * Text anchored at (x, y): align controls horizontal anchoring, valign vertical.
   * Returns the item, whose x/y/w/h describe the resulting box.
   */
  text(x, y, text, props = {}) {
    const size = props.size ?? this.style.fontSize;
    const lines = String(text).split('\n');
    const bold = Boolean(props.bold);
    const pad = props.pad ?? 1.5;
    const w = props.w ?? Math.max(...lines.map((l) => textWidth(l, size, bold))) + pad * 2;
    const h = props.h ?? lines.length * lineHeight(size);
    const align = props.align ?? 'center';
    const valign = props.valign ?? 'middle';
    const bx = align === 'left' ? x : align === 'right' ? x - w : x - w / 2;
    const by = valign === 'top' ? y : valign === 'bottom' ? y - h : y - h / 2;
    return this.push({
      ...props,
      t: 'text', x: bx, y: by, w, h, lines, size, bold, align, pad,
      color: props.color ?? this.style.textColor,
    });
  }
}

/** Circle arc as cubic Bezier commands (angles in radians, clockwise from 12 o'clock). */
export function arcCommands(cx, cy, r, a0, a1) {
  const steps = Math.max(1, Math.ceil(Math.abs(a1 - a0) / (Math.PI / 2) - 1e-9));
  const delta = (a1 - a0) / steps;
  const k = (4 / 3) * Math.tan(delta / 4);
  const point = (a) => [cx + r * Math.sin(a), cy - r * Math.cos(a)];
  const tangent = (a) => [r * Math.cos(a), r * Math.sin(a)];
  const cmds = [];
  let a = a0;
  for (let i = 0; i < steps; i++) {
    const b = a + delta;
    const p0 = point(a);
    const p1 = point(b);
    const t0 = tangent(a);
    const t1 = tangent(b);
    cmds.push(['C', p0[0] + k * t0[0], p0[1] + k * t0[1], p1[0] - k * t1[0], p1[1] - k * t1[1], p1[0], p1[1]]);
    a = b;
  }
  return { start: point(a0), end: point(a1), cmds };
}

/** Catmull-Rom smoothing through the points, as Bezier commands (excluding the initial M). */
export function smoothCommands(points) {
  const cmds = [];
  for (let i = 0; i < points.length - 1; i++) {
    const p0 = points[i - 1] || points[i];
    const p1 = points[i];
    const p2 = points[i + 1];
    const p3 = points[i + 2] || p2;
    cmds.push([
      'C',
      p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6,
      p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6,
      p2[0], p2[1],
    ]);
  }
  return cmds;
}

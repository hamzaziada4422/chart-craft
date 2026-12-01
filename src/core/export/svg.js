// Scene -> SVG, used on screen and for SVG / PNG / PDF export.

import { SLIDE_W, SLIDE_H, lineHeight } from '../scene.js';

export const escapeXml = (s) => String(s)
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const n = (v) => Math.round(v * 100) / 100;

// Colours can come from project files, so only plain colour syntax is passed through.
export const safeColor = (c, fallback = 'none') => (typeof c === 'string' && /^(#[0-9a-fA-F]{3}|#[0-9a-fA-F]{6}|none)$/.test(c) ? c : fallback);

// Only self-contained bitmap data may be drawn: no remote or script-capable sources.
export const safeImage = (href) => typeof href === 'string' && /^data:image\/(png|jpeg);base64,[A-Za-z0-9+/]+=*$/.test(href);

function paint(item) {
  let a = ` fill="${safeColor(item.fill)}"`;
  if (item.stroke) {
    a += ` stroke="${safeColor(item.stroke, '#000000')}" stroke-width="${n(item.sw ?? 0.75)}"`;
    if (item.dash) a += ` stroke-dasharray="${item.dash.map(Number).join(' ')}"`;
  }
  if (item.opacity != null && item.opacity < 1) a += ` opacity="${n(item.opacity)}"`;
  return a;
}

export function arrowHead(x1, y1, x2, y2, sw) {
  const angle = Math.atan2(y2 - y1, x2 - x1);
  const len = 4 + sw * 2.2;
  const half = len * 0.45;
  const bx = x2 - len * Math.cos(angle);
  const by = y2 - len * Math.sin(angle);
  return {
    base: [bx, by],
    points: [[x2, y2], [bx + half * Math.sin(angle), by - half * Math.cos(angle)], [bx - half * Math.sin(angle), by + half * Math.cos(angle)]],
  };
}

const pathData = (cmds) => cmds.map(([c, ...v]) => c + v.map(n).join(' ')).join(' ');

function element(item, interactive) {
  const meta = interactive
    ? `${item.hit ? ` data-hit="${escapeXml(JSON.stringify(item.hit))}"` : ''}${item.chart ? ` data-chart="${escapeXml(item.chart)}"` : ''}${item.labelKey ? ` data-label="${escapeXml(item.labelKey)}"` : ''}`
    : '';
  switch (item.t) {
    case 'rect':
      return `<rect x="${n(item.x)}" y="${n(item.y)}" width="${n(item.w)}" height="${n(item.h)}"${item.radius ? ` rx="${n(Math.min(item.radius, item.h / 2))}"` : ''}${paint(item)}${meta}/>`;
    case 'ellipse':
      return `<ellipse cx="${n(item.cx)}" cy="${n(item.cy)}" rx="${n(item.rx)}" ry="${n(item.ry)}"${paint(item)}${meta}/>`;
    case 'path': {
      const hitPad = interactive && item.hit && !item.fill ? `<path d="${pathData(item.cmds)}" fill="none" stroke="transparent" stroke-width="9"${meta}/>` : '';
      return `<path d="${pathData(item.cmds)}" fill-rule="evenodd" stroke-linejoin="round"${paint(item)}${meta}/>${hitPad}`;
    }
    case 'line': {
      let { x1, y1, x2, y2 } = item;
      const color = safeColor(item.stroke, '#000000');
      let heads = '';
      const sw = item.sw ?? 0.75;
      if (item.arrowEnd) {
        const h = arrowHead(item.x1, item.y1, item.x2, item.y2, sw);
        heads += `<polygon points="${h.points.map((p) => p.map(n).join(',')).join(' ')}" fill="${color}"${meta}/>`;
        [x2, y2] = h.base;
      }
      if (item.arrowStart) {
        const h = arrowHead(item.x2, item.y2, item.x1, item.y1, sw);
        heads += `<polygon points="${h.points.map((p) => p.map(n).join(',')).join(' ')}" fill="${color}"${meta}/>`;
        [x1, y1] = h.base;
      }
      const dash = item.dash ? ` stroke-dasharray="${item.dash.map(Number).join(' ')}"` : '';
      const hitPad = interactive && item.hit ? `<line x1="${n(item.x1)}" y1="${n(item.y1)}" x2="${n(item.x2)}" y2="${n(item.y2)}" stroke="transparent" stroke-width="9"${meta}/>` : '';
      return `<line x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(y2)}" stroke="${color}" stroke-width="${n(sw)}"${dash}${meta}/>${heads}${hitPad}`;
    }
    case 'text': {
      const anchor = item.align === 'left' ? 'start' : item.align === 'right' ? 'end' : 'middle';
      const tx = item.align === 'left' ? item.x + item.pad : item.align === 'right' ? item.x + item.w - item.pad : item.x + item.w / 2;
      const lh = lineHeight(item.size);
      const first = item.y + (item.h - lh * item.lines.length) / 2 + lh / 2 + item.size * 0.35;
      const bg = item.bg ? `<rect x="${n(item.x)}" y="${n(item.y)}" width="${n(item.w)}" height="${n(item.h)}" fill="${safeColor(item.bg)}"${meta}/>` : '';
      const spans = item.lines.map((l, i) => `<tspan x="${n(tx)}" y="${n(first + i * lh)}">${escapeXml(l)}</tspan>`).join('');
      return `${bg}<text font-size="${n(item.size)}" text-anchor="${anchor}" fill="${safeColor(item.color, '#000000')}"${item.bold ? ' font-weight="bold"' : ''}${meta} xml:space="preserve">${spans}</text>`;
    }
    case 'image':
      return safeImage(item.href) ? `<image x="${n(item.x)}" y="${n(item.y)}" width="${n(item.w)}" height="${n(item.h)}" href="${item.href}" preserveAspectRatio="xMidYMid meet"${meta}/>` : '';
    default:
      return '';
  }
}

export function sceneToSvg(scene, { interactive = false, width = SLIDE_W, height = SLIDE_H, background = true } = {}) {
  const font = escapeXml(scene.style.font || 'Arial');
  const body = scene.items.map((i) => element(i, interactive)).join('\n');
  const bg = background ? `<rect x="0" y="0" width="${SLIDE_W}" height="${SLIDE_H}" fill="${safeColor(scene.style.background, '#FFFFFF')}"/>` : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${SLIDE_W} ${SLIDE_H}" font-family="${font}, Helvetica, sans-serif">
${bg}
${body}
</svg>`;
}

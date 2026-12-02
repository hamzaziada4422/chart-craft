// Align, distribute, size and swap, as pure geometry on shape boxes.

export const ARRANGE = {
  align_left: 'Align left', align_center: 'Align centre', align_right: 'Align right',
  align_top: 'Align top', align_middle: 'Align middle', align_bottom: 'Align bottom',
  distribute_h: 'Distribute horizontally', distribute_v: 'Distribute vertically',
  same_width: 'Same width', same_height: 'Same height', same_size: 'Same size',
  swap: 'Swap positions',
  stack_h: 'Place side by side', stack_v: 'Stack on top of each other',
  slide_center: 'Centre across slide', slide_middle: 'Centre down slide', slide_fill: 'Fit to slide width',
  scale_up: 'Scale up 10%', scale_down: 'Scale down 10%',
};

/** boxes: [{left, top, width, height}] in selection order; returns new boxes. */
export function arrange(boxes, op, slide) {
  const out = boxes.map((b) => ({ left: b.left, top: b.top, width: b.width, height: b.height }));
  // one shape aligns to the slide, as PowerPoint's own Align does
  const toSlide = op.startsWith('align_') && out.length === 1;
  const alone = op.startsWith('slide_') || op.startsWith('scale_') || toSlide;
  const need = alone ? 1 : op.startsWith('distribute') ? 3 : 2;
  if (out.length < need) throw new Error(`Select at least ${need} shape${need > 1 ? 's' : ''} first.`);
  if ((op.startsWith('slide_') || toSlide) && !slide) throw new Error('The slide size is not available.');
  const left = toSlide ? 0 : Math.min(...out.map((b) => b.left));
  const top = toSlide ? 0 : Math.min(...out.map((b) => b.top));
  const right = toSlide ? slide.width : Math.max(...out.map((b) => b.left + b.width));
  const bottom = toSlide ? slide.height : Math.max(...out.map((b) => b.top + b.height));
  const spread = (pos, size, start, end) => {
    const order = out.map((_, i) => i).sort((a, b) => out[a][pos] - out[b][pos]);
    const gap = (end - start - out.reduce((s, b) => s + b[size], 0)) / (out.length - 1);
    let at = start;
    for (const i of order) { out[i][pos] = at; at += out[i][size] + gap; }
  };
  switch (op) {
    case 'align_left': out.forEach((b) => { b.left = left; }); break;
    case 'align_center': out.forEach((b) => { b.left = (left + right - b.width) / 2; }); break;
    case 'align_right': out.forEach((b) => { b.left = right - b.width; }); break;
    case 'align_top': out.forEach((b) => { b.top = top; }); break;
    case 'align_middle': out.forEach((b) => { b.top = (top + bottom - b.height) / 2; }); break;
    case 'align_bottom': out.forEach((b) => { b.top = bottom - b.height; }); break;
    case 'distribute_h': spread('left', 'width', left, right); break;
    case 'distribute_v': spread('top', 'height', top, bottom); break;
    // sizes follow the shape selected first
    case 'same_width': out.forEach((b) => { b.width = boxes[0].width; }); break;
    case 'same_height': out.forEach((b) => { b.height = boxes[0].height; }); break;
    case 'same_size': out.forEach((b) => { b.width = boxes[0].width; b.height = boxes[0].height; }); break;
    case 'swap': {
      if (out.length !== 2) throw new Error('Select exactly two shapes to swap.');
      const [a, b] = boxes;
      const centre = (s) => [s.left + s.width / 2, s.top + s.height / 2];
      const [ax, ay] = centre(a);
      const [bx, by] = centre(b);
      Object.assign(out[0], { left: bx - a.width / 2, top: by - a.height / 2 });
      Object.assign(out[1], { left: ax - b.width / 2, top: ay - b.height / 2 });
      break;
    }
    case 'stack_h':
    case 'stack_v': {
      // butt shapes together in their current order
      const [pos, size] = op === 'stack_h' ? ['left', 'width'] : ['top', 'height'];
      let at = Math.min(...out.map((b) => b[pos]));
      for (const b of [...out].sort((x, y) => x[pos] - y[pos])) { b[pos] = at; at += b[size]; }
      break;
    }
    // the selection moves as one block, keeping its own spacing
    case 'slide_center': out.forEach((b) => { b.left += (slide.width - (right + left)) / 2; }); break;
    case 'slide_middle': out.forEach((b) => { b.top += (slide.height - (bottom + top)) / 2; }); break;
    case 'slide_fill': {
      const margin = slide.width * 0.045;
      const k = (slide.width - 2 * margin) / (right - left || 1);
      out.forEach((b) => { b.left = margin + (b.left - left) * k; b.width *= k; });
      break;
    }
    case 'scale_up':
    case 'scale_down': {
      const k = op === 'scale_up' ? 1.1 : 1 / 1.1;
      out.forEach((b) => {
        b.left = left + (b.left - left) * k; b.top = top + (b.top - top) * k;
        b.width *= k; b.height *= k;
      });
      break;
    }
    default: throw new Error(`Unknown arrangement ${op}`);
  }
  return out;
}

/** 1,234.5 <-> 1.234,5 wherever the separators sit between digits. */
export const switchDecimals = (text) => String(text).replace(/\d(?:[\d.,]*\d)?/g, (n) => n.replace(/[.,]/g, (c) => (c === '.' ? ',' : '.')));

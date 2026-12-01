// Formatting commands for the selected shapes, expressed against Office.js shapes.

export const COLORS = [
  ['0B2D4F', 'Navy'], ['1F5A8F', 'Blue'], ['4C8CC4', 'Light blue'], ['17807A', 'Teal'], ['2E8B57', 'Green'],
  ['F97316', 'Orange'], ['C0392B', 'Red'], ['8A8F98', 'Grey'], ['E3E5E8', 'Light grey'], ['000000', 'Black'], ['FFFFFF', 'White'],
];

const font = (s) => s.textFrame.textRange.font;
const paragraph = (s) => s.textFrame.textRange.paragraphFormat;

export const TEXT_ACTIONS = {
  bold: { label: 'Bold on / off', load: 'textFrame/textRange/font/bold', apply: (s, all) => { font(s).bold = !all.every((x) => font(x).bold === true); } },
  bigger: { label: 'Larger text', load: 'textFrame/textRange/font/size', apply: (s) => { font(s).size = (font(s).size || 14) + 1; } },
  smaller: { label: 'Smaller text', load: 'textFrame/textRange/font/size', apply: (s) => { font(s).size = Math.max(6, (font(s).size || 14) - 1); } },
  left: { label: 'Align text left', apply: (s) => { paragraph(s).horizontalAlignment = 'Left'; } },
  center: { label: 'Centre text', apply: (s) => { paragraph(s).horizontalAlignment = 'Center'; } },
  right: { label: 'Align text right', apply: (s) => { paragraph(s).horizontalAlignment = 'Right'; } },
  bullets: { label: 'Bullets on / off', load: 'textFrame/textRange/paragraphFormat/bulletFormat/visible', apply: (s, all) => { paragraph(s).bulletFormat.visible = !all.every((x) => paragraph(x).bulletFormat.visible === true); } },
};

/** action: {kind: 'fill'|'outline'|'font'|'text', value} */
export function formatShape(shape, { kind, value }, all) {
  if (kind === 'fill') {
    if (value === 'none') shape.fill.clear();
    else shape.fill.setSolidColor(`#${value}`);
  } else if (kind === 'outline') {
    if (value === 'none') shape.lineFormat.visible = false;
    else { shape.lineFormat.visible = true; shape.lineFormat.color = `#${value}`; }
  } else if (kind === 'font') font(shape).color = `#${value}`;
  else if (kind === 'text' && TEXT_ACTIONS[value]) TEXT_ACTIONS[value].apply(shape, all);
  else throw new Error(`Unknown format ${kind} ${value}`);
}

export const ORDER = { front: 'BringToFront', forward: 'BringForward', backward: 'SendBackward', back: 'SendToBack' };

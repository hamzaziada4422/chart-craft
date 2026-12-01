// Slide elements from the ribbon: text boxes, process arrows, Harvey balls,
// checkboxes, connectors, tables, agendas and basic shapes, all native.

const EMU = 12700;
const emu = (v) => Math.round(v * EMU);

const xfrm = (x, y, w, h) => `<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`;
const scheme = (slot, extra = '') => `<a:solidFill><a:schemeClr val="${slot}">${extra}</a:schemeClr></a:solidFill>`;
const outline = (slot, width = 1) => `<a:ln w="${emu(width)}">${scheme(slot)}</a:ln>`;
const NO_LINE = '<a:ln><a:noFill/></a:ln>';

function body(paragraphs, { color = 'tx1', size = 14, align = 'ctr', anchor = 'ctr', numbered = false, bold = false } = {}) {
  const ps = paragraphs.map((t) => `<a:p><a:pPr algn="${align}"${numbered ? ' marL="342900" indent="-342900"' : ''}>${numbered ? '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>' : '<a:buNone/>'}</a:pPr><a:r><a:rPr lang="en-US" sz="${size * 100}" b="${bold ? 1 : 0}" dirty="0">${scheme(color)}</a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('');
  return `<p:txBody><a:bodyPr wrap="square" anchor="${anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${ps}</p:txBody>`;
}

const sp = (id, name, spPr, text = '', textBox = false) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name} ${id}"/><p:cNvSpPr${textBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${text}</p:sp>`;

const preset = (geometry, adjust = '') => `<a:prstGeom prst="${geometry}"><a:avLst>${adjust}</a:avLst></a:prstGeom>`;

const group = (id, name, x, y, w, h, inner) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name} ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/><a:chOff x="${emu(x)}" y="${emu(y)}"/><a:chExt cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;

const plain = (geometry, w, h, label) => ({
  label, size: [w, h],
  xml: (id, x, y) => sp(id(), label, `${xfrm(x, y, w, h)}${preset(geometry)}${scheme('accent1')}${NO_LINE}`),
});

/** Harvey ball filled to `fraction`. Its yellow handles still work in PowerPoint. */
function harvey(fraction) {
  return {
    label: 'Harvey ball', size: [28, 28],
    xml: (id, x, y) => {
      const groupId = id();
      const ring = sp(id(), 'Ring', `${xfrm(x, y, 28, 28)}${preset('ellipse')}${scheme('bg1')}${outline('accent1', 1.5)}`);
      const end = ((270 + 360 * fraction) % 360) * 60000;
      const fill = fraction >= 1 ? preset('ellipse') : preset('pie', `<a:gd name="adj1" fmla="val 16200000"/><a:gd name="adj2" fmla="val ${Math.round(end)}"/>`);
      const slice = fraction > 0 ? sp(id(), 'Fill', `${xfrm(x, y, 28, 28)}${fill}${scheme('accent1')}${NO_LINE}`) : '';
      return group(groupId, 'Harvey ball', x, y, 28, 28, ring + slice);
    },
  };
}

function table(rows, cols) {
  const w = 600;
  const rowH = 28;
  return {
    label: 'Table', size: [w, rows * rowH],
    xml: (id, x, y) => {
      const grid = Array.from({ length: cols }, () => `<a:gridCol w="${emu(w / cols)}"/>`).join('');
      const tr = Array.from({ length: rows }, (_, r) => `<a:tr h="${emu(rowH)}">${Array.from({ length: cols }, (__, c) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200" dirty="0"/><a:t>${r ? '' : `Column ${c + 1}`}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`).join('')}</a:tr>`).join('');
      const tableId = id();
      return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${tableId}" name="Table ${tableId}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(rows * rowH)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${grid}</a:tblGrid>${tr}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    },
  };
}

export const ELEMENTS = {
  textbox: { label: 'Text box', size: [220, 30], xml: (id, x, y) => sp(id(), 'Text box', `${xfrm(x, y, 220, 30)}${preset('rect')}<a:noFill/>`, body(['Text'], { align: 'l' }), true) },
  roundbox: { label: 'Rounded box', size: [180, 70], xml: (id, x, y) => sp(id(), 'Rounded box', `${xfrm(x, y, 180, 70)}${preset('roundRect')}${scheme('accent1')}${NO_LINE}`, body(['Text'], { color: 'bg1' })) },
  process: {
    label: 'Process flow', size: [600, 44],
    xml: (id, x, y) => {
      const groupId = id();
      const steps = [0, 1, 2, 3].map((i) => sp(id(), 'Step', `${xfrm(x + i * 150, y, 156, 44)}${preset(i ? 'chevron' : 'homePlate')}${scheme('accent1')}${NO_LINE}`, body([`Step ${i + 1}`], { color: 'bg1', size: 12 }))).join('');
      return group(groupId, 'Process flow', x, y, 606, 44, steps);
    },
  },
  harvey0: harvey(0), harvey25: harvey(0.25), harvey50: harvey(0.5), harvey75: harvey(0.75), harvey100: harvey(1),
  tick: { label: 'Checkbox (tick)', size: [22, 22], xml: (id, x, y) => sp(id(), 'Checkbox', `${xfrm(x, y, 22, 22)}${preset('rect')}${scheme('bg1')}${outline('tx1')}`, body(['✓'], { size: 14, bold: true })) },
  cross: { label: 'Checkbox (cross)', size: [22, 22], xml: (id, x, y) => sp(id(), 'Checkbox', `${xfrm(x, y, 22, 22)}${preset('rect')}${scheme('bg1')}${outline('tx1')}`, body(['✗'], { size: 14, bold: true })) },
  emptybox: { label: 'Checkbox (empty)', size: [22, 22], xml: (id, x, y) => sp(id(), 'Checkbox', `${xfrm(x, y, 22, 22)}${preset('rect')}${scheme('bg1')}${outline('tx1')}`) },
  connector: {
    label: 'Connector', size: [180, 0],
    xml: (id, x, y) => {
      const lineId = id();
      return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${lineId}" name="Connector ${lineId}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(x, y, 180, 0)}${preset('straightConnector1')}<a:ln w="${emu(1.25)}">${scheme('tx1')}<a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>`;
    },
  },
  table: table(4, 4),
  agenda: {
    label: 'Agenda', size: [520, 220],
    xml: (id, x, y) => sp(id(), 'Agenda', `${xfrm(x, y, 520, 220)}${preset('rect')}<a:noFill/>`, body(['Introduction', 'Current situation', 'Options', 'Recommendation', 'Next steps'], { align: 'l', anchor: 't', numbered: true, size: 18 }), true),
  },
  rect: plain('rect', 140, 80, 'Rectangle'),
  ellipse: plain('ellipse', 100, 100, 'Oval'),
  triangle: plain('triangle', 100, 86, 'Triangle'),
  diamond: plain('diamond', 100, 100, 'Diamond'),
  chevron: plain('chevron', 140, 60, 'Chevron'),
  blockarrow: plain('rightArrow', 140, 70, 'Block arrow'),
  callout: { label: 'Callout', size: [180, 60], xml: (id, x, y) => sp(id(), 'Callout', `${xfrm(x, y, 180, 60)}${preset('wedgeRectCallout')}${scheme('bg1')}${outline('accent1', 1.25)}`, body(['Comment'], { size: 12 })) },
};

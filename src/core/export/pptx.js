// Scene -> PowerPoint (.pptx). Every element becomes a native, editable shape,
// each chart is one group, palette colours map to theme accents, and the project
// is embedded so Chart Craft can reopen the presentation.

import { createZip, readZip } from '../zip.js';
import { renderSlide, loadProject } from '../project.js';
import { resolveStyle } from '../theme.js';
import { escapeXml, safeImage } from './svg.js';

const EMU = 12700;
const emu = (pt) => Math.round(pt * EMU);
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CUSTOM_NS = 'urn:chartcraft:project:1';

const hex = (c, fallback = '000000') => {
  const m = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(c || '');
  if (!m) return fallback;
  const v = m[1].length === 3 ? [...m[1]].map((x) => x + x).join('') : m[1];
  return v.toUpperCase();
};

function color(value, accents, opacity) {
  const h = hex(value);
  const alpha = opacity != null && opacity < 1 ? `<a:alpha val="${Math.round(opacity * 100000)}"/>` : '';
  const slot = accents.indexOf(h);
  return slot >= 0
    ? `<a:schemeClr val="accent${slot + 1}">${alpha}</a:schemeClr>`
    : `<a:srgbClr val="${h}">${alpha}</a:srgbClr>`;
}

const fillXml = (item, accents) => (item.fill && item.fill !== 'none'
  ? `<a:solidFill>${color(item.fill, accents, item.opacity)}</a:solidFill>`
  : '<a:noFill/>');

function lineXml(item, accents) {
  if (!item.stroke || item.stroke === 'none') return '<a:ln><a:noFill/></a:ln>';
  const sw = item.sw ?? 0.75;
  let dash = '';
  if (item.dash) {
    const [on, off] = item.dash;
    dash = `<a:custDash><a:ds d="${Math.round((on / sw) * 100000)}" sp="${Math.round(((off ?? on) / sw) * 100000)}"/></a:custDash>`;
  }
  const head = item.arrowStart ? '<a:headEnd type="triangle" w="med" len="med"/>' : '';
  const tail = item.arrowEnd ? '<a:tailEnd type="triangle" w="med" len="med"/>' : '';
  return `<a:ln w="${emu(sw)}"><a:solidFill>${color(item.stroke, accents, item.opacity)}</a:solidFill>${dash}<a:round/>${head}${tail}</a:ln>`;
}

const xfrm = (x, y, w, h, extra = '') => `<a:xfrm${extra}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${Math.max(0, emu(w))}" cy="${Math.max(0, emu(h))}"/></a:xfrm>`;

function shape(id, name, geometry, item, accents) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${geometry}${fillXml(item, accents)}${lineXml(item, accents)}</p:spPr></p:sp>`;
}

function customGeometry(cmds) {
  const xs = [];
  const ys = [];
  for (const [, ...v] of cmds) for (let i = 0; i < v.length; i += 2) { xs.push(v[i]); ys.push(v[i + 1]); }
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  const w = Math.max(Math.max(...xs) - x, 0.01);
  const h = Math.max(Math.max(...ys) - y, 0.01);
  const pt = (px, py) => `<a:pt x="${emu(px - x)}" y="${emu(py - y)}"/>`;
  const body = cmds.map(([c, ...v]) => {
    if (c === 'M') return `<a:moveTo>${pt(v[0], v[1])}</a:moveTo>`;
    if (c === 'L') return `<a:lnTo>${pt(v[0], v[1])}</a:lnTo>`;
    if (c === 'C') return `<a:cubicBezTo>${pt(v[0], v[1])}${pt(v[2], v[3])}${pt(v[4], v[5])}</a:cubicBezTo>`;
    return '<a:close/>';
  }).join('');
  return `${xfrm(x, y, w, h)}<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${emu(w)}" h="${emu(h)}">${body}</a:path></a:pathLst></a:custGeom>`;
}

function textBody(item, accents, font) {
  const algn = item.align === 'left' ? 'l' : item.align === 'right' ? 'r' : 'ctr';
  const rPr = `lang="en-US" sz="${Math.round(item.size * 100)}" b="${item.bold ? 1 : 0}" dirty="0"`;
  const props = `<a:solidFill>${color(item.color, accents)}</a:solidFill><a:latin typeface="${escapeXml(font)}"/><a:cs typeface="${escapeXml(font)}"/>`;
  const paragraphs = item.lines.map((line) => `<a:p><a:pPr algn="${algn}"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:buNone/></a:pPr>${line ? `<a:r><a:rPr ${rPr}>${props}</a:rPr><a:t>${escapeXml(line)}</a:t></a:r>` : `<a:endParaRPr ${rPr}/>`}</a:p>`).join('');
  const inset = emu(item.pad);
  return `<p:txBody><a:bodyPr wrap="none" lIns="${inset}" tIns="0" rIns="${inset}" bIns="0" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody>`;
}

function nameFor(item, chart) {
  const hit = item.hit;
  if (!hit) return item.t === 'text' ? 'Label' : 'Chart element';
  const sheet = chart?.sheet;
  const series = sheet?.[(hit.s ?? 0) + 1]?.[0];
  const category = sheet?.[0]?.[(hit.c ?? 0) + 1];
  if (hit.kind === 'segment') return `${item.t === 'text' ? 'Label' : 'Segment'} ${[series, category].filter(Boolean).join(' ')}`.trim();
  return `${hit.kind[0].toUpperCase()}${hit.kind.slice(1)}${item.t === 'text' ? ' label' : ''}`;
}

export function itemXml(item, id, accents, font, chart, addMedia) {
  const name = nameFor(item, chart);
  switch (item.t) {
    case 'image': {
      if (!safeImage(item.href)) return '';
      const [, type, data] = /^data:image\/(png|jpeg);base64,(.+)$/.exec(item.href);
      const relId = addMedia({ ext: type, data: Uint8Array.from(atob(data), (c) => c.charCodeAt(0)) });
      return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${escapeXml(item.name || 'Picture')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(item.x, item.y, item.w, item.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    }
    case 'rect': {
      const geom = item.radius
        ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.min(50000, Math.round((item.radius / Math.max(1, Math.min(item.w, item.h))) * 100000))}"/></a:avLst></a:prstGeom>`
        : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      return shape(id, name, `${xfrm(item.x, item.y, item.w, item.h)}${geom}`, item, accents);
    }
    case 'ellipse':
      return shape(id, name, `${xfrm(item.cx - item.rx, item.cy - item.ry, item.rx * 2, item.ry * 2)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>`, item, accents);
    case 'path':
      return shape(id, name, customGeometry(item.cmds), item, accents);
    case 'line': {
      const flip = `${item.x2 < item.x1 ? ' flipH="1"' : ''}${item.y2 < item.y1 ? ' flipV="1"' : ''}`;
      const box = xfrm(Math.min(item.x1, item.x2), Math.min(item.y1, item.y2), Math.abs(item.x2 - item.x1), Math.abs(item.y2 - item.y1), flip);
      return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${box}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${lineXml(item, accents)}</p:spPr></p:cxnSp>`;
    }
    case 'text': {
      // a little slack so PowerPoint's font metrics never clip a label
      const slack = Math.max(4, item.w * 0.08);
      const x = item.align === 'left' ? item.x : item.align === 'right' ? item.x - slack : item.x - slack / 2;
      const fill = item.bg ? `<a:solidFill>${color(item.bg, accents)}</a:solidFill>` : '<a:noFill/>';
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, item.y, item.w + slack, item.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>${textBody(item, accents, font)}</p:sp>`;
    }
    default:
      return '';
  }
}

export function bounds(items) {
  let x0 = Infinity; let y0 = Infinity; let x1 = -Infinity; let y1 = -Infinity;
  const add = (x, y) => { x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y); };
  for (const i of items) {
    if (i.t === 'rect' || i.t === 'text' || i.t === 'image') { add(i.x, i.y); add(i.x + i.w, i.y + i.h); }
    else if (i.t === 'ellipse') { add(i.cx - i.rx, i.cy - i.ry); add(i.cx + i.rx, i.cy + i.ry); }
    else if (i.t === 'line') { add(i.x1, i.y1); add(i.x2, i.y2); }
    else for (const [, ...v] of i.cmds) for (let k = 0; k < v.length; k += 2) add(v[k], v[k + 1]);
  }
  return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
}

/** One chart as a native PowerPoint group. Shape ids are handed out from nextId(). */
export function groupXml(members, { chart, name, groupId, nextId, accents, font, addMedia, nvPr = '<p:nvPr/>', mark }) {
  const b = bounds(members);
  const body = members.map((m, i) => {
    const xml = itemXml(m, nextId(), accents, font, chart, addMedia);
    // mark() lets the caller tag each shape's name so it can be recognised later
    return mark ? xml.replace(/(<p:cNvPr id="\d+" name="[^"]*)"/, (_, head) => `${head}${escapeXml(mark(m, i))}"`) : xml;
  }).join('');
  const box = `<a:off x="${emu(b.x)}" y="${emu(b.y)}"/><a:ext cx="${emu(b.w)}" cy="${emu(b.h)}"/>`;
  const xml = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${groupId}" name="${escapeXml(name)}"/><p:cNvGrpSpPr/>${nvPr}</p:nvGrpSpPr><p:grpSpPr><a:xfrm>${box}<a:chOff x="${emu(b.x)}" y="${emu(b.y)}"/><a:chExt cx="${emu(b.w)}" cy="${emu(b.h)}"/></a:xfrm></p:grpSpPr>${body}</p:grpSp>`;
  return { xml, bounds: b };
}

function slideXml(project, index, accents, extra) {
  const { scene, errors } = renderSlide(project, index, extra);
  const slide = project.slides[index];
  const font = scene.style.font;
  let id = 2;
  let tree = '';
  const title = scene.items.find((i) => i.hit?.kind === 'title' && !i.chart);
  if (title) {
    tree += `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(title.x, title.y, 960 - 2 * title.x, title.h)}</p:spPr>${textBody({ ...title, lines: [title.lines.join(' ')] }, accents, font).replace('wrap="none"', 'wrap="square"')}</p:sp>`;
  }
  const seen = new Set();
  const media = [];
  const addMedia = (m) => `rId${media.push(m) + 1}`;
  for (const item of scene.items) {
    if (item === title) continue;
    if (!item.chart) {
      tree += itemXml(item, id++, accents, font, null, addMedia);
      continue;
    }
    if (seen.has(item.chart)) continue;
    seen.add(item.chart);
    const chart = slide.charts.find((c) => c.id === item.chart);
    const members = scene.items.filter((i) => i.chart === item.chart);
    const groupId = id++;
    tree += groupXml(members, {
      chart, groupId, name: `Chart Craft ${chart?.type || 'chart'} ${groupId}`, nextId: () => id++, accents, font, addMedia,
    }).xml;
  }
  const background = hex(scene.style.background, 'FFFFFF');
  const xml = `${HEAD}<p:sld ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${background}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  return { xml, errors, media };
}

function themeXml(style, accents) {
  const c = (name, value) => `<a:${name}><a:srgbClr val="${value}"/></a:${name}>`;
  const accentXml = Array.from({ length: 6 }, (_, i) => c(`accent${i + 1}`, accents[i] || '808080')).join('');
  const font = escapeXml(style.font);
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const ln = (w) => `<a:ln w="${w}">${fill}<a:prstDash val="solid"/></a:ln>`;
  const effect = '<a:effectStyle><a:effectLst/></a:effectStyle>';
  return `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Chart Craft"><a:themeElements><a:clrScheme name="Chart Craft">${c('dk1', '000000')}${c('lt1', 'FFFFFF')}${c('dk2', hex(style.textColor))}${c('lt2', 'EEEEEE')}${accentXml}${c('hlink', '0563C1')}${c('folHlink', '954F72')}</a:clrScheme><a:fontScheme name="Chart Craft"><a:majorFont><a:latin typeface="${font}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${font}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Chart Craft"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${ln(6350)}${ln(12700)}${ln(19050)}</a:lnStyleLst><a:effectStyleLst>${effect.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}

const emptyTree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const titlePlaceholder = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(40, 24, 880, 54)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;

const level = (size) => `<a:lvl1pPr algn="l"><a:defRPr sz="${size}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;

const masterXml = `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${emptyTree}${titlePlaceholder}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle>${level(2200)}</p:titleStyle><p:bodyStyle>${level(1400)}</p:bodyStyle><p:otherStyle>${level(1100)}</p:otherStyle></p:txStyles></p:sldMaster>`;

const layoutXml = `${HEAD}<p:sldLayout ${NS} type="titleOnly" preserve="1"><p:cSld name="Title Only">${emptyTree}${titlePlaceholder}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

const rels = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;

function toBase64(text) {
  const bytes = new TextEncoder().encode(text);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

const fromBase64 = (b64) => new TextDecoder().decode(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));

/**
 * @returns {Promise<{bytes: Uint8Array, errors: Array}>}
 * options.slides: indices to export (default all). options.embed=false omits the project data.
 */
export async function exportPptx(project, options = {}) {
  const indices = options.slides || project.slides.map((_, i) => i);
  const style = resolveStyle(project.style);
  const accents = style.colors.slice(0, 6).map((c) => hex(c));
  const errors = [];
  const pictures = [];
  const slideImages = [];
  const slides = indices.map((index) => {
    const result = slideXml(project, index, accents, options);
    errors.push(...result.errors);
    slideImages.push(result.media.map((m, k) => {
      const name = `image${pictures.length + 1}.${m.ext}`;
      pictures.push({ name: `ppt/media/${name}`, data: m.data });
      return [`rId${k + 2}`, `${REL}/image`, `../media/${name}`];
    }));
    return result.xml;
  });
  const embed = options.embed !== false;
  const exported = { ...project, slides: indices.map((i) => project.slides[i]) };
  // links point at files on this computer, which should not travel inside the deck
  exported.slides = exported.slides.map((s) => ({ ...s, charts: s.charts.map(({ link, ...c }) => c) }));

  const ct = (part, type) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;
  const contentTypes = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>${ct('ppt/presentation.xml', 'presentationml.presentation.main')}${ct('ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster')}${ct('ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout')}${ct('ppt/theme/theme1.xml', 'theme')}${ct('ppt/presProps.xml', 'presentationml.presProps')}${ct('ppt/viewProps.xml', 'presentationml.viewProps')}${ct('ppt/tableStyles.xml', 'presentationml.tableStyles')}${slides.map((_, i) => ct(`ppt/slides/slide${i + 1}.xml`, 'presentationml.slide')).join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${ct('docProps/app.xml', 'extended-properties')}${embed ? ct('customXml/itemProps1.xml', 'customXmlProperties') : ''}</Types>`;

  const presentationRels = [
    ['rId1', `${REL}/slideMaster`, 'slideMasters/slideMaster1.xml'],
    ['rId2', `${REL}/theme`, 'theme/theme1.xml'],
    ['rId3', `${REL}/presProps`, 'presProps.xml'],
    ['rId4', `${REL}/viewProps`, 'viewProps.xml'],
    ['rId5', `${REL}/tableStyles`, 'tableStyles.xml'],
    ...slides.map((_, i) => [`rId${10 + i}`, `${REL}/slide`, `slides/slide${i + 1}.xml`]),
    ...(embed ? [['rId6', `${REL}/customXml`, '../customXml/item1.xml']] : []),
  ];
  const presentation = `${HEAD}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${10 + i}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${emu(960)}" cy="${emu(540)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;

  const files = [
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: rels([
      ['rId1', `${REL}/officeDocument`, 'ppt/presentation.xml'],
      ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'],
      ['rId3', `${REL}/extended-properties`, 'docProps/app.xml'],
    ]) },
    { name: 'docProps/core.xml', data: `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${escapeXml(exported.slides[0]?.title || 'Charts')}</dc:title><dc:creator>Chart Craft</dc:creator></cp:coreProperties>` },
    { name: 'docProps/app.xml', data: `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Chart Craft</Application></Properties>` },
    { name: 'ppt/presentation.xml', data: presentation },
    { name: 'ppt/_rels/presentation.xml.rels', data: rels(presentationRels) },
    { name: 'ppt/presProps.xml', data: `${HEAD}<p:presentationPr ${NS}/>` },
    { name: 'ppt/viewProps.xml', data: `${HEAD}<p:viewPr ${NS}/>` },
    { name: 'ppt/tableStyles.xml', data: `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>` },
    { name: 'ppt/theme/theme1.xml', data: themeXml(style, accents) },
    { name: 'ppt/slideMasters/slideMaster1.xml', data: masterXml },
    { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: rels([['rId1', `${REL}/slideLayout`, '../slideLayouts/slideLayout1.xml'], ['rId2', `${REL}/theme`, '../theme/theme1.xml']]) },
    { name: 'ppt/slideLayouts/slideLayout1.xml', data: layoutXml },
    { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: rels([['rId1', `${REL}/slideMaster`, '../slideMasters/slideMaster1.xml']]) },
    ...slides.flatMap((xml, i) => [
      { name: `ppt/slides/slide${i + 1}.xml`, data: xml },
      { name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, data: rels([['rId1', `${REL}/slideLayout`, '../slideLayouts/slideLayout1.xml'], ...slideImages[i]]) },
    ]),
  ];
  files.push(...pictures);
  if (embed) {
    files.push(
      { name: 'customXml/item1.xml', data: `${HEAD}<cc:project xmlns:cc="${CUSTOM_NS}">${toBase64(JSON.stringify(exported))}</cc:project>` },
      { name: 'customXml/itemProps1.xml', data: `${HEAD}<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{7B1E6C52-3A4D-4F0B-9C3E-2C9A1D5E8F40}"><ds:schemaRefs><ds:schemaRef ds:uri="${CUSTOM_NS}"/></ds:schemaRefs></ds:datastoreItem>` },
      { name: 'customXml/_rels/item1.xml.rels', data: rels([['rId1', `${REL}/customXmlProps`, 'itemProps1.xml']]) },
    );
  }
  return { bytes: await createZip(files), errors };
}

/** Reopen a presentation exported by Chart Craft. */
export async function readProjectFromPptx(bytes) {
  const zip = readZip(bytes);
  const decoder = new TextDecoder();
  for (const [name, read] of zip) {
    if (!/^customXml\/item\d+\.xml$/.test(name)) continue;
    const xml = decoder.decode(await read());
    if (!xml.includes(CUSTOM_NS)) continue;
    // PowerPoint may rewrite the namespace prefix when it saves
    const match = /<(?:[\w-]+:)?project\b[^>]*>([A-Za-z0-9+/=\s]+)</.exec(xml);
    if (match) return loadProject(fromBase64(match[1].replace(/\s+/g, '')));
  }
  throw new Error('This presentation has no Chart Craft data. Only decks exported by Chart Craft can be reopened.');
}

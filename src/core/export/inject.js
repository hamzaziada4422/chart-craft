// Draw a chart onto an existing PowerPoint slide.
//
// PowerPoint can hand an add-in the current slide as a one-slide .pptx. We add
// (or redraw) a chart as a native group inside that slide, keep everything else
// untouched, and store the chart's data in PowerPoint shape tags on the group.

import { createZip, readZip } from '../zip.js';
import { parseXml, find, children, child } from '../import/xml.js';
import { renderSlide } from '../project.js';
import { resolveStyle } from '../theme.js';
import { groupXml } from './pptx.js';
import { escapeXml } from './svg.js';
import { typeInfo } from '../charts/registry.js';
import { ELEMENTS } from './elements.js';
import { shapeFacts, describeParts, partSuffix } from './readback.js';

export const TAG = 'CHARTCRAFT';
const EMU = 12700;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TAGS_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml';

const decoder = new TextDecoder();

async function unpack(bytes) {
  const files = new Map();
  for (const [name, read] of readZip(bytes)) files.set(name, await read());
  return files;
}

const text = (files, name) => (files.has(name) ? decoder.decode(files.get(name)) : '');

const resolve = (from, target) => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.') parts.push(p);
  }
  return parts.join('/');
};

const relsPath = (part) => part.replace(/([^/]+)$/, '_rels/$1.rels');

function relationships(files, part) {
  const doc = parseXml(text(files, relsPath(part)));
  return new Map(children(child(doc, 'Relationships'), 'Relationship').map((r) => [r.attrs.Id, {
    type: r.attrs.Type.split('/').pop(), target: r.attrs.TargetMode === 'External' ? null : resolve(part, r.attrs.Target),
  }]));
}

/** Locate the slide, its size and its theme inside a one-slide package. */
function describe(files) {
  const presentation = parseXml(text(files, 'ppt/presentation.xml'));
  const first = find(presentation, 'sldId');
  const rel = first && relationships(files, 'ppt/presentation.xml').get(first.attrs['r:id']);
  const slide = rel?.target;
  if (!slide || !files.has(slide)) throw new Error('PowerPoint returned a slide that could not be read.');
  const size = find(presentation, 'sldSz');
  const related = (part, type) => [...relationships(files, part).values()].find((r) => r.type === type)?.target;
  const layout = related(slide, 'slideLayout');
  const master = layout && related(layout, 'slideMaster');
  const themePart = master && related(master, 'theme');
  let theme = null;
  if (themePart) {
    const doc = parseXml(text(files, themePart));
    const scheme = find(doc, 'clrScheme');
    const colors = [1, 2, 3, 4, 5, 6].map((i) => {
      const c = child(scheme, `accent${i}`)?.children[0];
      const v = c?.name === 'sysClr' ? c.attrs.lastClr : c?.attrs.val;
      return /^[0-9a-f]{6}$/i.test(v || '') ? `#${v.toUpperCase()}` : null;
    });
    const font = find(find(doc, 'minorFont'), 'latin')?.attrs.typeface;
    if (colors.every(Boolean)) theme = { colors, font: font || null };
  }
  return {
    slide, theme,
    width: Number(size?.attrs.cx || 960 * EMU) / EMU,
    height: Number(size?.attrs.cy || 540 * EMU) / EMU,
  };
}

/** Byte ranges of the direct children of <p:spTree>. */
export function treeChildren(xml) {
  const out = [];
  const tag = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<(\/?)([^\s/>!?]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;
  let depth = -1; // -1: outside spTree
  let current = null;
  let end = -1;
  for (const m of xml.matchAll(tag)) {
    const [whole, closing, name, , selfClosing] = m;
    if (name === undefined) continue;
    if (depth < 0) {
      if (!closing && name === 'p:spTree') depth = 0;
      continue;
    }
    if (closing) {
      if (depth === 0) { end = m.index; break; }
      depth--;
      if (depth === 0 && current) {
        out.push({ ...current, end: m.index + whole.length });
        current = null;
      }
    } else {
      if (depth === 0) current = { name, start: m.index };
      if (selfClosing) {
        if (depth === 0) { out.push({ ...current, end: m.index + whole.length }); current = null; }
      } else depth++;
    }
  }
  if (end < 0) throw new Error('The slide has no shape tree.');
  return { children: out, end };
}

function parseGroup(files, info, rels, source) {
  const head = /<p:nvGrpSpPr>[\s\S]*?<\/p:nvGrpSpPr>/.exec(source)?.[0] || '';
  const shapeId = /<p:cNvPr[^>]*?\sid="(\d+)"/.exec(head)?.[1];
  const tagRef = /<p:tags[^>]*?r:id="([^"]+)"/.exec(head)?.[1];
  const tagPart = tagRef && rels.get(tagRef)?.target;
  if (!tagPart || !files.has(tagPart)) return null;
  const tag = children(child(parseXml(text(files, tagPart)), 'tagLst'), 'tag').find((t) => t.attrs.name?.toUpperCase() === TAG);
  if (!tag) return null;
  let payload;
  try { payload = JSON.parse(tag.attrs.val); } catch { return null; }
  if (!payload?.chart?.id) return null;
  const own = /<p:grpSpPr[^>]*>[\s\S]*?<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(source)?.[1] || '';
  const rect = (offset, extent) => {
    const o = new RegExp(`<a:${offset} x="(-?\\d+)" y="(-?\\d+)"`).exec(own);
    const e = new RegExp(`<a:${extent} cx="(\\d+)" cy="(\\d+)"`).exec(own);
    return o && e ? { x: o[1] / EMU, y: o[2] / EMU, w: e[1] / EMU, h: e[2] / EMU } : null;
  };
  // `box` is where the group sits on the slide, `inner` the space its shapes use
  return { shapeId, tagRef, tagPart, payload, box: rect('off', 'ext'), inner: rect('chOff', 'chExt'), source };
}

function charts(files, info) {
  const xml = text(files, info.slide);
  const rels = relationships(files, info.slide);
  return treeChildren(xml).children
    .filter((c) => c.name === 'p:grpSp')
    .map((range) => {
      const group = parseGroup(files, info, rels, xml.slice(range.start, range.end));
      return group && { ...group, range };
    })
    .filter(Boolean);
}

/** Size, theme and Chart Craft charts of a one-slide package. */
export async function inspectSlide(bytes) {
  const files = await unpack(bytes);
  const info = describe(files);
  return {
    width: info.width, height: info.height, theme: info.theme,
    charts: charts(files, info).map(({ shapeId, payload, box, inner, source }) => ({ shapeId, payload, box, inner, shapes: shapeFacts(source) })),
  };
}

export const defaultSlideFrame = (width, height) => ({
  x: Math.round(width * 0.045), y: Math.round(height * 0.2), w: Math.round(width * 0.91), h: Math.round(height * 0.72),
});

/** Where the chart belongs after the user moved or resized its group in PowerPoint. */
export function followShape(frame, drawn, now) {
  if (!drawn || !now || !(drawn.w > 0) || !(drawn.h > 0)) return frame;
  const moved = ['x', 'y', 'w', 'h'].some((k) => Math.abs(drawn[k] - now[k]) > 0.6);
  if (!moved) return frame;
  const sx = now.w / drawn.w;
  const sy = now.h / drawn.h;
  const round = (v) => Math.round(v * 100) / 100;
  return {
    x: round(now.x + (frame.x - drawn.x) * sx), y: round(now.y + (frame.y - drawn.y) * sy),
    w: round(Math.max(60, frame.w * sx)), h: round(Math.max(40, frame.h * sy)),
  };
}

/**
 * Add `chart` to the slide, or redraw it if it is already there.
 * @param {{chart, style, useTheme?: boolean, shapeId?: string, frame?: object, follow?: boolean}} request
 *   chart.frame is in slide points. `frame` overrides it. With follow (default) a
 *   redraw respects how the group was moved or resized in PowerPoint.
 * @returns {Promise<{bytes: Uint8Array, shapeName: string, payload: object}>}
 */
export async function drawOnSlide(bytes, request) {
  const files = await unpack(bytes);
  const info = describe(files);
  const present = charts(files, info);
  const sameId = present.filter((c) => c.payload.chart.id === request.chart.id);
  const old = sameId.find((c) => c.shapeId === String(request.shapeId)) || (request.shapeId != null || !request.insert ? sameId[0] : null);

  const { link, ...chart } = JSON.parse(JSON.stringify(request.chart));
  if (request.insert && sameId.length) chart.id = `${chart.id}-${present.length + 1}`;
  if (request.frame) chart.frame = { ...request.frame };
  if (old && request.follow !== false) chart.frame = followShape(chart.frame, old.inner, old.box);

  let style = resolveStyle(request.style);
  const themed = Boolean(request.useTheme && info.theme);
  if (themed) style = { ...style, colors: info.theme.colors, font: info.theme.font || style.font };
  const project = { style: themed ? style : { ...request.style }, slides: [{ id: 's', title: '', subtitle: '', source: '', charts: [chart] }] };
  const { scene, errors } = renderSlide(project, 0);
  if (errors.length) throw new Error(errors[0].message);
  const members = scene.items.filter((i) => i.chart === chart.id);
  if (!members.length) throw new Error('This chart has nothing to draw yet.');

  let xml = text(files, info.slide);
  const relsName = relsPath(info.slide);
  let rels = text(files, relsName) || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  let types = text(files, '[Content_Types].xml');

  // forget the previous drawing's tag part and pictures
  if (old) {
    const previous = xml.slice(old.range.start, old.range.end);
    const stale = new Set([old.tagRef, ...[...previous.matchAll(/r:embed="([^"]+)"/g)].map((m) => m[1])]);
    const elsewhere = xml.slice(0, old.range.start) + xml.slice(old.range.end);
    for (const id of stale) {
      if (elsewhere.includes(`"${id}"`)) continue;
      rels = rels.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*/>`), '');
    }
    files.delete(old.tagPart);
    types = types.replace(new RegExp(`<Override\\b[^>]*PartName="/${old.tagPart}"[^>]*/>`), '');
  }

  const usedIds = new Set([...rels.matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]));
  let relCounter = 1;
  const addRel = (type, target) => {
    while (usedIds.has(`rId${relCounter}`)) relCounter++;
    const id = `rId${relCounter}`;
    usedIds.add(id);
    rels = rels.replace('</Relationships>', `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/></Relationships>`);
    return id;
  };
  const unique = (pattern) => {
    let n = 1;
    while (files.has(pattern(n))) n++;
    return pattern(n);
  };
  const addMedia = ({ ext, data }) => {
    const part = unique((n) => `ppt/media/chartcraft${n}.${ext}`);
    files.set(part, data);
    if (!new RegExp(`Extension="${ext}"`, 'i').test(types)) types = types.replace('</Types>', `<Default Extension="${ext}" ContentType="image/${ext}"/></Types>`);
    return addRel('image', `../media/${part.split('/').pop()}`);
  };

  const ids = [...xml.matchAll(/<p:cNvPr[^>]*?\sid="(\d+)"/g)].map((m) => Number(m[1]));
  let next = Math.max(1, ...ids) + 1;
  // keeping the group's id keeps animations that point at it
  const groupId = old ? Number(old.shapeId) : next++;
  const tagPart = unique((n) => `ppt/tags/chartcraft${n}.xml`);
  const tagRel = addRel('tags', `../tags/${tagPart.split('/').pop()}`);
  const label = typeInfo(chart.type)?.label || chart.type;
  const shapeName = `Chart Craft ${label} [${chart.id}]`;
  const accents = style.colors.slice(0, 6).map((c) => c.replace('#', '').toUpperCase());
  const group = groupXml(members, {
    chart, name: shapeName, groupId, nextId: () => next++, addMedia,
    // without "follow theme" colours are written literally so the slide matches the preview
    accents: themed ? accents : [],
    font: themed ? '+mn-lt' : style.font,
    nvPr: `<p:nvPr><p:custDataLst><p:tags r:id="${tagRel}"/></p:custDataLst></p:nvPr>`,
    mark: (_item, index) => partSuffix(chart.id, index),
  });
  const round = (v) => Math.round(v * 100) / 100;
  const payload = {
    v: 1, chart, style: request.style, useTheme: themed,
    drawn: { x: round(group.bounds.x), y: round(group.bounds.y), w: round(group.bounds.w), h: round(group.bounds.h) },
    // what we drew, so later changes made on the slide can be recognised
    parts: describeParts(members, shapeFacts(group.xml)),
  };
  const attribute = escapeXml(JSON.stringify(payload)).replace(/\n/g, '&#10;');
  files.set(tagPart, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:tagLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tag name="${TAG}" val="${attribute}"/></p:tagLst>`);
  types = types.replace('</Types>', `<Override PartName="/${tagPart}" ContentType="${TAGS_TYPE}"/></Types>`);

  if (old) xml = xml.slice(0, old.range.start) + group.xml + xml.slice(old.range.end);
  else {
    xml = withoutEmptyPlaceholders(xml, payload.drawn);
    const { end } = treeChildren(xml);
    // extension lists must stay the last child of the tree
    const ext = treeChildren(xml).children.find((c) => c.name === 'p:extLst');
    const at = ext ? ext.start : end;
    xml = xml.slice(0, at) + group.xml + xml.slice(at);
  }
  if (!/<p:sld\b[^>]*xmlns:r=/.test(xml)) xml = xml.replace('<p:sld ', `<p:sld xmlns:r="${REL}" `);

  files.set(info.slide, xml);
  files.set(relsName, rels);
  files.set('[Content_Types].xml', types);
  return { bytes: await createZip([...files].map(([name, data]) => ({ name, data }))), shapeName, payload };
}


const CONTENT_PLACEHOLDER = /^(?:body|obj|chart|tbl|dgm|media|clipArt|pic)$/;

/**
 * Empty "Click to add text" boxes under a new chart swallow its clicks and show their
 * icons through it, so the ones the chart covers go. Titles and anything with text stay.
 */
export function withoutEmptyPlaceholders(xml, area) {
  const { children } = treeChildren(xml);
  let out = xml;
  for (const child of [...children].reverse()) {
    if (child.name !== 'p:sp') continue;
    const shape = out.slice(child.start, child.end);
    const ph = shape.match(/<p:ph\b([^>]*)\/?>/);
    if (!ph || /<a:t>[^<]*\S/.test(shape)) continue;
    const type = ph[1].match(/\btype="([^"]+)"/)?.[1];
    if (type && !CONTENT_PLACEHOLDER.test(type)) continue;
    const o = shape.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/);
    const e = shape.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
    if (o && e) {
      const box = { x: o[1] / EMU, y: o[2] / EMU, w: e[1] / EMU, h: e[2] / EMU };
      const w = Math.min(box.x + box.w, area.x + area.w) - Math.max(box.x, area.x);
      const h = Math.min(box.y + box.h, area.y + area.h) - Math.max(box.y, area.y);
      if (w <= 0 || h <= 0 || (w * h) / (box.w * box.h) < 0.25) continue;
    }
    out = out.slice(0, child.start) + out.slice(child.end);
  }
  return out;
}

/** Add one ribbon element to the slide, centred unless `at` gives its top-left corner. */
export async function addElement(bytes, key, at) {
  const element = ELEMENTS[key];
  if (!element) throw new Error(`Unknown element ${key}`);
  const files = await unpack(bytes);
  const info = describe(files);
  let xml = text(files, info.slide);
  const existing = [...xml.matchAll(/<p:cNvPr[^>]*?\sid="(\d+)"/g)].map((m) => Number(m[1]));
  let next = Math.max(1, ...existing) + 1;
  const [w, h] = element.size;
  // repeated inserts step down and right so they do not hide each other
  const step = (existing.length % 6) * 8;
  const x = at?.x ?? (info.width - w) / 2 + step;
  const y = at?.y ?? (info.height - h) / 2 + step;
  let first = null;
  const shape = element.xml(() => { first ??= next; return next++; }, x, y);
  const tree = treeChildren(xml);
  const ext = tree.children.find((c) => c.name === 'p:extLst');
  const where = ext ? ext.start : tree.end;
  xml = xml.slice(0, where) + shape + xml.slice(where);
  files.set(info.slide, xml);
  const shapeName = /name="([^"]*)"/.exec(shape)[1];
  return { bytes: await createZip([...files].map(([name, data]) => ({ name, data }))), shapeName, shapeId: String(first) };
}

const overlap = (a, b) => Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1 && Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1;

/**
 * Room for a new chart that does not cover the ones already on the slide: the whole area if
 * it is free, otherwise the half beside them (or above/below), otherwise the area cascaded.
 */
export function freeFrame(area, taken) {
  const boxes = taken.filter(Boolean);
  if (!boxes.some((b) => overlap(area, b))) return area;
  const gap = 12;
  const halves = [
    { x: area.x + area.w / 2 + gap / 2, y: area.y, w: area.w / 2 - gap / 2, h: area.h },
    { x: area.x, y: area.y, w: area.w / 2 - gap / 2, h: area.h },
    { x: area.x, y: area.y + area.h / 2 + gap / 2, w: area.w, h: area.h / 2 - gap / 2 },
    { x: area.x, y: area.y, w: area.w, h: area.h / 2 - gap / 2 },
  ];
  const free = halves.find((half) => !boxes.some((b) => overlap(half, b)));
  if (free) return free;
  const step = 24 * boxes.length;
  return { ...area, x: area.x + step, y: area.y + step, w: area.w - step, h: area.h - step };
}

/** Does an existing chart take up (nearly) all of the area a new one would go in? */
export function coversArea(box, area) {
  if (!box) return false;
  const w = Math.min(box.x + box.w, area.x + area.w) - Math.max(box.x, area.x);
  const h = Math.min(box.y + box.h, area.y + area.h) - Math.max(box.y, area.y);
  return w > 0 && h > 0 && (w * h) / (area.w * area.h) > 0.7;
}

/** Left and right halves of an area, for a chart that makes room for a new one. */
export function sideBySide(area, gap = 12) {
  const w = (area.w - gap) / 2;
  return [{ ...area, w }, { ...area, x: area.x + w + gap, w }];
}

const xfrmOf = (shape) => {
  const o = shape.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/);
  const e = shape.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
  return o && e ? { x: o[1] / EMU, y: o[2] / EMU, w: e[1] / EMU, h: e[2] / EMU } : null;
};

/** The placeholder in a layout or master that a slide placeholder inherits its position from. */
function inheritedFrame(xml, ph) {
  const idx = ph.match(/\bidx="(\d+)"/)?.[1];
  const type = ph.match(/\btype="([^"]+)"/)?.[1];
  for (const child of treeChildren(xml).children) {
    if (child.name !== 'p:sp') continue;
    const shape = xml.slice(child.start, child.end);
    const mine = shape.match(/<p:ph\b([^>]*)\/?>/)?.[1];
    if (mine == null) continue;
    const sameIdx = idx != null && mine.match(/\bidx="(\d+)"/)?.[1] === idx;
    const sameType = idx == null && type && mine.match(/\btype="([^"]+)"/)?.[1] === type;
    if ((sameIdx || sameType) && xfrmOf(shape)) return xfrmOf(shape);
  }
  return null;
}

/**
 * Where an empty content placeholder ("Click to add text") sits on the slide, so a new chart can take
 * its place exactly like think-cell does. The largest one wins; null if the slide has none.
 */
export async function placeholderFrame(bytes) {
  const files = await unpack(bytes);
  const info = describe(files);
  const xml = text(files, info.slide);
  const layout = [...relationships(files, info.slide).values()].find((r) => r.type === 'slideLayout')?.target;
  const master = layout && [...relationships(files, layout).values()].find((r) => r.type === 'slideMaster')?.target;
  let best = null;
  for (const child of treeChildren(xml).children) {
    if (child.name !== 'p:sp') continue;
    const shape = xml.slice(child.start, child.end);
    const ph = shape.match(/<p:ph\b([^>]*)\/?>/)?.[1];
    if (ph == null || /<a:t>[^<]*\S/.test(shape)) continue;
    const type = ph.match(/\btype="([^"]+)"/)?.[1];
    if (type && !CONTENT_PLACEHOLDER.test(type)) continue;
    const frame = xfrmOf(shape) || (layout && inheritedFrame(text(files, layout), ph)) || (master && inheritedFrame(text(files, master), ph));
    if (frame && frame.w >= 120 && frame.h >= 80 && (!best || frame.w * frame.h > best.w * best.h)) best = frame;
  }
  return best;
}

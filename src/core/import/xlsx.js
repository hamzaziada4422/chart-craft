// Read cell values from .xlsx workbooks for import and linked data.

import { readZip } from '../zip.js';

const decodeXml = (s) => s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (_, e) => {
  if (e[0] === '#') return String.fromCodePoint(parseInt(e.slice(e[1] === 'x' ? 2 : 1), e[1] === 'x' ? 16 : 10));
  return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e];
});

const attrs = (tag) => Object.fromEntries([...tag.matchAll(/([\w:]+)="([^"]*)"/g)].map((m) => [m[1], decodeXml(m[2])]));
const texts = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => decodeXml(m[1])).join('');

export function columnIndex(ref) {
  let n = 0;
  for (const ch of ref.replace(/[^A-Za-z]/g, '').toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function formatKind(id, code) {
  if (id === 9 || id === 10 || /%/.test(code || '')) return 'percent';
  if ((id >= 14 && id <= 17) || id === 22) return 'date';
  const bare = (code || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
  return /[yd]/i.test(bare) ? 'date' : 'number';
}

function cellText(raw, kind, date1904) {
  const n = Number(raw);
  if (!Number.isFinite(n)) return raw;
  if (kind === 'date') {
    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    return new Date(epoch + Math.floor(n) * 86400000).toISOString().slice(0, 10);
  }
  const clean = String(Number(n.toPrecision(12)));
  return kind === 'percent' ? `${Number((n * 100).toPrecision(12))}%` : clean;
}

/** @returns {Promise<Array<{name: string, rows: string[][]}>>} */
export async function readXlsx(bytes) {
  const zip = readZip(bytes);
  const decoder = new TextDecoder();
  const read = async (name) => (zip.has(name) ? decoder.decode(await zip.get(name)()) : '');
  const workbook = await read('xl/workbook.xml');
  if (!workbook) throw new Error('Not an Excel .xlsx workbook.');
  const relsXml = await read('xl/_rels/workbook.xml.rels');
  const rels = new Map([...relsXml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => {
    const a = attrs(m[0]);
    return [a.Id, a.Target];
  }));
  const shared = [...(await read('xl/sharedStrings.xml')).matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)].map((m) => texts(m[1] || ''));
  const styles = await read('xl/styles.xml');
  const codes = new Map([...styles.matchAll(/<numFmt\b[^>]*>/g)].map((m) => {
    const a = attrs(m[0]);
    return [Number(a.numFmtId), a.formatCode];
  }));
  const xfBlock = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] || '';
  const kinds = [...xfBlock.matchAll(/<xf\b[^>]*>/g)].map((m) => {
    const id = Number(attrs(m[0]).numFmtId || 0);
    return formatKind(id, codes.get(id));
  });
  const date1904 = /<workbookPr\b[^>]*date1904="(1|true)"/.test(workbook);

  const sheets = [];
  for (const match of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const a = attrs(match[0]);
    const target = rels.get(a['r:id']);
    if (!target) continue;
    const path = target.startsWith('/') ? target.slice(1) : `xl/${target}`;
    const xml = await read(path);
    const rows = [];
    for (const cell of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const c = attrs(cell[1]);
      const body = cell[2] || '';
      if (!c.r) continue;
      const row = Number(c.r.replace(/\D/g, '')) - 1;
      const col = columnIndex(c.r);
      if (row < 0 || col < 0 || row > 5000 || col > 200) continue;
      const v = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1];
      let value = '';
      if (c.t === 's') value = shared[Number(v)] ?? '';
      else if (c.t === 'inlineStr') value = texts(body);
      else if (c.t === 'str' || c.t === 'e') value = decodeXml(v ?? '');
      else if (c.t === 'b') value = v === '1' ? 'TRUE' : 'FALSE';
      else if (v != null) value = cellText(v, kinds[Number(c.s || 0)], date1904);
      while (rows.length <= row) rows.push([]);
      while (rows[row].length < col) rows[row].push('');
      rows[row][col] = value;
    }
    const width = Math.max(1, ...rows.map((r) => r.length));
    sheets.push({ name: a.name, rows: rows.map((r) => r.concat(Array(width - r.length).fill(''))) });
  }
  return sheets;
}

/** Cut an "A1:F6" range out of a grid. An empty range returns the used area. */
export function sliceRange(rows, range) {
  if (!range?.trim()) {
    const used = rows.filter((r) => r.some((c) => String(c).trim()));
    if (!used.length) return [['']];
    const first = Math.min(...used.map((r) => r.findIndex((c) => String(c).trim())));
    return used.map((r) => r.slice(first));
  }
  const m = /^\$?([A-Z]+)\$?(\d+)\s*:\s*\$?([A-Z]+)\$?(\d+)$/i.exec(range.trim());
  if (!m) throw new Error(`"${range}" is not a cell range such as A1:F6.`);
  const c0 = columnIndex(m[1]);
  const c1 = columnIndex(m[3]);
  const r0 = Number(m[2]) - 1;
  const r1 = Number(m[4]) - 1;
  const out = [];
  for (let r = Math.min(r0, r1); r <= Math.max(r0, r1); r++) {
    const line = [];
    for (let c = Math.min(c0, c1); c <= Math.max(c0, c1); c++) line.push(rows[r]?.[c] ?? '');
    out.push(line);
  }
  return out;
}

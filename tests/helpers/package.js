// Checks that a generated Office package is internally consistent.
import assert from 'node:assert/strict';
import { readZip } from '../../src/core/zip.js';
import { assertWellFormed } from './xml.js';

export async function unpack(bytes) {
  const files = new Map();
  for (const [name, read] of readZip(bytes)) files.set(name, await read());
  return files;
}

export const textOf = (files, name) => new TextDecoder().decode(files.get(name));

export async function checkPackage(bytes) {
  const files = await unpack(bytes);
  const types = textOf(files, '[Content_Types].xml');
  for (const [name] of files) {
    if (!/\.(xml|rels)$/.test(name)) continue;
    assertWellFormed(textOf(files, name), name);
    if (name.endsWith('.rels')) {
      const base = name.replace(/_rels\/[^/]*\.rels$/, '');
      const rels = textOf(files, name);
      const ids = [...rels.matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]);
      assert.equal(new Set(ids).size, ids.length, `${name}: duplicate relationship ids`);
      for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
        if (/TargetMode="External"/.test(m[0])) continue;
        const target = /Target="([^"]+)"/.exec(m[0])[1];
        const resolved = target.startsWith('/') ? target.slice(1) : new URL(target, `file:///${base}`).pathname.slice(1);
        assert.ok(files.has(resolved), `${name}: missing target ${resolved}`);
      }
    }
  }
  for (const m of types.matchAll(/PartName="\/([^"]+)"/g)) assert.ok(files.has(m[1]), `content type for missing part ${m[1]}`);
  for (const [name] of files) {
    if (/^ppt\/slides\/slide\d+\.xml$/.test(name)) {
      const xml = textOf(files, name);
      const ids = [...xml.matchAll(/<p:cNvPr[^>]*?\sid="(\d+)"/g)].map((m) => m[1]);
      assert.equal(new Set(ids).size, ids.length, `${name}: duplicate shape ids`);
      const rels = textOf(files, name.replace(/([^/]+)$/, '_rels/$1.rels'));
      for (const r of xml.matchAll(/r:(?:id|embed)="([^"]+)"/g)) assert.ok(rels.includes(`Id="${r[1]}"`), `${name}: dangling ${r[1]}`);
      assert.ok(!/="(NaN|-?Infinity|undefined)"/.test(xml), `${name}: bad number`);
    }
  }
  return files;
}

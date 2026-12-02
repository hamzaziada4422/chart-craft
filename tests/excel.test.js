import test from 'node:test';
import fs from 'node:fs';
import assert from 'node:assert/strict';
import https from 'node:https';
import { mkdtemp, mkdir, utimes, writeFile } from 'node:fs/promises';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { writeXlsx, columnName } from '../src/core/export/xlsx.js';
import { readXlsx } from '../src/core/import/xlsx.js';
import { createExcelBridge } from '../src/main/excel.js';
import { createAddin, startServer } from '../src/main/powerpoint.js';

const SRC = fileURLToPath(new URL('../src', import.meta.url));

test('a written workbook reads back unchanged', async () => {
  const rows = [['', '2021', '2022'], ['Hardware', '42', '48.5'], ['R&D <x>', '-3', '1e3'], ['Empty', '', '7']];
  const sheets = await readXlsx(await writeXlsx(rows, 'Data'));
  assert.equal(sheets[0].name, 'Data');
  assert.deepEqual(sheets[0].rows, rows.map((r) => r.map((v) => (v === '1e3' ? '1000' : v))));
  assert.deepEqual([0, 25, 26, 701].map(columnName), ['A', 'Z', 'AA', 'ZZ']);
});

test('Excel bridge opens the workbook and reports each save once', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'cc-excel-'));
  const opened = [];
  const bridge = createExcelBridge({ dir, open: async (file) => { opened.push(file); } });
  await assert.rejects(bridge.start({ id: '../evil', name: 'x', rows: [] }), /Bad chart id/);
  await bridge.start({ id: 'c1', name: 'Sales: 2026/Q1', rows: [['', 'A'], ['x', 1]] });
  assert.equal(opened.length, 1);
  assert.ok(opened[0].startsWith(dir) && opened[0].endsWith('(c1).xlsx'), opened[0]);
  assert.deepEqual(await bridge.poll('c1'), { open: true, changed: false });
  assert.deepEqual(await bridge.poll('nope'), { open: false });
  // the user saves in Excel
  const later = new Date(Date.now() + 5000);
  await writeFile(opened[0], await writeXlsx([['', 'A'], ['x', 9]]));
  await utimes(opened[0], later, later);
  const changed = await bridge.poll('c1');
  assert.equal(changed.changed, true);
  assert.equal((await readXlsx(Buffer.from(changed.data, 'base64')))[0].rows[1][1], '9');
  assert.equal((await bridge.poll('c1')).changed, false);
});

test('the add-in server exposes the Excel bridge only to requests that carry the header', { skip: !fs.existsSync('/usr/bin/openssl') && 'needs /usr/bin/openssl (macOS/Linux)' }, async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'cc-excel-'));
  const home = path.join(dir, 'home');
  await mkdir(path.join(home, 'Library/Containers/com.microsoft.Powerpoint'), { recursive: true });
  // only certificate creation really runs; trust changes are ignored
  const exec = async (command, args) => (command.endsWith('openssl') ? (await promisify(execFile)(command, args)).stdout : '');
  const addin = createAddin({ dir: path.join(dir, 'pp'), platform: 'darwin', home, exec });
  await addin.install();
  const credentials = await addin.credentials();
  const bridge = createExcelBridge({ dir: path.join(dir, 'x'), open: async () => {} });
  const server = await startServer(SRC, credentials, 0, { excel: bridge });
  const call = (method, url, { body, headers = {} } = {}) => new Promise((resolve, reject) => {
    const req = https.request({ host: '127.0.0.1', port: server.port, path: url, method, ca: credentials.cert, servername: 'localhost', headers: { host: `localhost:${server.port}`, ...headers } }, (res) => {
      let text = '';
      res.on('data', (d) => { text += d; });
      res.on('end', () => resolve({ status: res.statusCode, text }));
    });
    req.on('error', reject);
    req.end(body);
  });
  const header = { 'x-chartcraft': '1' };
  try {
    assert.equal((await call('POST', '/api/excel/start', { body: '{}' })).status, 403);
    const ok = await call('POST', '/api/excel/start', { body: JSON.stringify({ id: 'c9', name: 'T', rows: [['a']] }), headers: header });
    assert.equal(ok.status, 200, ok.text);
    assert.equal(JSON.parse((await call('GET', '/api/excel/poll?id=c9', { headers: header })).text).open, true);
    assert.equal((await call('POST', '/api/excel/start', { body: 'nope', headers: header })).status, 400);
    assert.equal((await call('POST', '/addin/taskpane.html')).status, 405);
  } finally {
    server.close();
  }
});

import { shouldOfferSetup } from '../src/main/powerpoint.js';

test('first launch offers PowerPoint setup once, and never while testing or when already set up', () => {
  assert.equal(shouldOfferSetup({ installed: false, offered: false }), true);
  assert.equal(shouldOfferSetup({ installed: true, offered: false }), false, 'already set up');
  assert.equal(shouldOfferSetup({ installed: false, offered: true }), false, 'asked before');
  assert.equal(shouldOfferSetup({ installed: false, offered: false, smoke: true }), false, 'smoke test');
  assert.equal(shouldOfferSetup({ installed: false, offered: false, env: { CI: 'true' } }), false, 'continuous integration');
  assert.equal(shouldOfferSetup({ installed: false, offered: false, env: { CHARTCRAFT_NO_PROMPT: '1' } }), false);
});

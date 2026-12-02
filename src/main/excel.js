// "Edit in Excel": write the chart's data to a workbook, open it in the user's spreadsheet
// app, and report each time it is saved so the pane can pull the new numbers in.

import { mkdir, writeFile, readFile, stat } from 'node:fs/promises';
import path from 'node:path';
import { writeXlsx } from '../core/export/xlsx.js';

const SAFE_ID = /^[A-Za-z0-9_-]{1,64}$/;

export function createExcelBridge({ dir, open }) {
  const sessions = new Map();

  return {
    async start({ id, name, rows }) {
      if (!SAFE_ID.test(String(id))) throw new Error('Bad chart id.');
      if (!Array.isArray(rows) || rows.length > 5000 || rows.some((r) => !Array.isArray(r) || r.length > 200)) throw new Error('Bad data.');
      await mkdir(dir, { recursive: true });
      const label = String(name || 'Chart').replace(/[^\p{L}\p{N} _-]/gu, '').trim().slice(0, 40) || 'Chart';
      const file = path.join(dir, `${label} (${id}).xlsx`);
      await writeFile(file, await writeXlsx(rows.map((r) => r.map((v) => String(v ?? ''))), label));
      sessions.set(id, { file, seen: (await stat(file)).mtimeMs });
      await open(file);
      return { file };
    },

    /** The workbook as base64 when it was saved since the last look, else null. */
    async poll(id) {
      const session = sessions.get(id);
      if (!session) return { open: false };
      let info;
      try { info = await stat(session.file); } catch { sessions.delete(id); return { open: false }; }
      if (info.mtimeMs <= session.seen) return { open: true, changed: false };
      session.seen = info.mtimeMs;
      return { open: true, changed: true, data: (await readFile(session.file)).toString('base64') };
    },
  };
}

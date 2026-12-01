#!/usr/bin/env node
// Headless rendering: node scripts/render.js input.json out.pptx|out.svg
import { readFile, writeFile } from 'node:fs/promises';
import { renderFile } from '../src/main/headless.js';

const [input, output] = process.argv.slice(2);
if (!input || !output) {
  console.error('Usage: node scripts/render.js <project.json|.chartcraft> <out.pptx|out.svg>');
  process.exit(2);
}
try {
  const written = await renderFile(input, output, { readFile, writeFile });
  console.log(written.join('\n'));
} catch (error) {
  console.error(error.message);
  process.exit(1);
}

// Minimal ZIP reader and writer (deflate), enough for .pptx and .xlsx files.
// Uses the platform's CompressionStream, so it runs in Node and in the app alike.

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

const MAX_ENTRY = 64 * 1024 * 1024; // guards against decompression bombs

async function pipe(bytes, stream, limit = Infinity) {
  const reader = new Blob([bytes]).stream().pipeThrough(stream).getReader();
  const chunks = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > limit) throw new Error('File inside the archive is too large.');
    chunks.push(value);
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of chunks) { out.set(c, at); at += c.length; }
  return out;
}

export async function createZip(files) {
  const encoder = new TextEncoder();
  const parts = [];
  const central = [];
  let offset = 0;
  for (const file of files) {
    const name = encoder.encode(file.name);
    const data = typeof file.data === 'string' ? encoder.encode(file.data) : file.data;
    const packed = await pipe(data, new CompressionStream('deflate-raw'));
    const crc = crc32(data);
    const header = (signature, size, fill) => {
      const buf = new Uint8Array(size);
      const view = new DataView(buf.buffer);
      view.setUint32(0, signature, true);
      fill(view);
      return buf;
    };
    // fixed DOS date 2026-01-01 keeps output reproducible
    const date = ((2026 - 1980) << 9) | (1 << 5) | 1;
    const local = header(0x04034b50, 30, (v) => {
      v.setUint16(4, 20, true); v.setUint16(6, 0x0800, true); v.setUint16(8, 8, true);
      v.setUint16(12, date, true); v.setUint32(14, crc, true); v.setUint32(18, packed.length, true);
      v.setUint32(22, data.length, true); v.setUint16(26, name.length, true);
    });
    const dir = header(0x02014b50, 46, (v) => {
      v.setUint16(4, 20, true); v.setUint16(6, 20, true); v.setUint16(8, 0x0800, true); v.setUint16(10, 8, true);
      v.setUint16(14, date, true); v.setUint32(16, crc, true); v.setUint32(20, packed.length, true);
      v.setUint32(24, data.length, true); v.setUint16(28, name.length, true); v.setUint32(42, offset, true);
    });
    parts.push(local, name, packed);
    central.push(dir, name);
    offset += local.length + name.length + packed.length;
  }
  const centralSize = central.reduce((a, c) => a + c.length, 0);
  const end = new Uint8Array(22);
  const view = new DataView(end.buffer);
  view.setUint32(0, 0x06054b50, true);
  view.setUint16(8, files.length, true);
  view.setUint16(10, files.length, true);
  view.setUint32(12, centralSize, true);
  view.setUint32(16, offset, true);
  const all = [...parts, ...central, end];
  const out = new Uint8Array(all.reduce((a, p) => a + p.length, 0));
  let at = 0;
  for (const p of all) { out.set(p, at); at += p.length; }
  return out;
}

/** Returns Map(name -> async () => Uint8Array). */
export function readZip(input) {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { end = i; break; }
  }
  if (end < 0) throw new Error('Not a ZIP-based Office file.');
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const decoder = new TextDecoder();
  const entries = new Map();
  for (let i = 0; i < count; i++) {
    if (at + 46 > bytes.length || view.getUint32(at, true) !== 0x02014b50) throw new Error('Damaged ZIP directory.');
    const method = view.getUint16(at + 10, true);
    const packedSize = view.getUint32(at + 20, true);
    const nameLen = view.getUint16(at + 28, true);
    const extraLen = view.getUint16(at + 30, true);
    const commentLen = view.getUint16(at + 32, true);
    const local = view.getUint32(at + 42, true);
    const name = decoder.decode(bytes.subarray(at + 46, at + 46 + nameLen));
    entries.set(name, async () => {
      const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
      const packed = bytes.subarray(start, start + packedSize);
      if (method === 0) return packed;
      if (method !== 8) throw new Error(`Unsupported compression in ${name}.`);
      return pipe(packed, new DecompressionStream('deflate-raw'), MAX_ENTRY);
    });
    at += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

// Reads files out of a zip (which is what .xlsx and .docx files are), using the browser's own decompression.
export function openZip(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer), view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) if (view.getUint32(i, true) === 0x06054b50) { end = i; break; }
  if (end < 0) return null;
  const entries = new Map(), text = new TextDecoder();
  for (let n = view.getUint16(end + 10, true), p = view.getUint32(end + 16, true); n > 0 && p + 46 <= bytes.length && view.getUint32(p, true) === 0x02014b50; n--) {
    const [nameLen, extraLen, noteLen] = [28, 30, 32].map((o) => view.getUint16(p + o, true));
    entries.set(text.decode(bytes.subarray(p + 46, p + 46 + nameLen)), { method: view.getUint16(p + 10, true), crc: view.getUint32(p + 16, true), size: view.getUint32(p + 20, true), full: view.getUint32(p + 24, true), at: view.getUint32(p + 42, true) });
    p += 46 + nameLen + extraLen + noteLen;
  }
  /** One file's bytes, or null. `limit` stops early, for when only the start is needed. */
  async function get(name, limit = 256 << 20) {
    const e = entries.get(name); if (!e) return null;
    const { raw } = copy(name);
    if (e.method === 0) return raw.slice(0, limit);
    if (e.method !== 8) throw new Error('This file is compressed in a way this browser can\'t read.');
    const reader = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(), parts = [];
    let size = 0;
    for (;;) { const { done, value } = await reader.read(); if (done) break; parts.push(value); size += value.length; if (size >= limit) { reader.cancel().catch(() => {}); break; } }
    const out = new Uint8Array(size); let o = 0; for (const x of parts) { out.set(x, o); o += x.length; }
    return out;
  }
  const start = (e) => e.at + 30 + view.getUint16(e.at + 26, true) + view.getUint16(e.at + 28, true);
  /** A file as it is stored, for copying into another zip. */
  const copy = (name) => { const e = entries.get(name); return { name, method: e.method, crc: e.crc, full: e.full, raw: bytes.subarray(start(e), start(e) + e.size) }; };
  return { names: [...entries.keys()], get, raw: copy, text: async (name, limit) => { const b = await get(name, limit); return b && new TextDecoder().decode(b); } };
}

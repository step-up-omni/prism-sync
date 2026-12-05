// Prism Sync · minimal ZIP reader/writer for .xlsx (OOXML) — runs in the browser and in Node 18+.
// No third-party code. Untouched parts are copied byte-for-byte (raw compressed data), so everything the
// migration does not deliberately change stays exactly as Excel wrote it.
const td = new TextDecoder(), te = new TextEncoder();
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
export function crc32(u8) { let c = 0xffffffff; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
async function pipe(u8, Stream, fmt) { const s = new Blob([u8]).stream().pipeThrough(new Stream(fmt)); return new Uint8Array(await new Response(s).arrayBuffer()); }
export const inflate = (u8) => pipe(u8, DecompressionStream, "deflate-raw");
export const deflate = (u8) => pipe(u8, CompressionStream, "deflate-raw");

export class ZipError extends Error {}
export function readZip(buf) {
  const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf); const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  if (u8.length < 22 || dv.getUint32(0, true) !== 0x04034b50) throw new ZipError("NOT_ZIP");
  let e = -1; for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) throw new ZipError("NO_EOCD");
  const count = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const entries = new Map();
  for (let k = 0; k < count; k++) {
    if (p + 46 > u8.length || dv.getUint32(p, true) !== 0x02014b50) throw new ZipError("BAD_CENTRAL_DIR");
    const method = dv.getUint16(p + 10, true), crc = dv.getUint32(p + 16, true), csize = dv.getUint32(p + 20, true), size = dv.getUint32(p + 24, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = td.decode(u8.subarray(p + 46, p + 46 + nl));
    if (dv.getUint32(off, true) !== 0x04034b50) throw new ZipError("BAD_LOCAL_HEADER");
    const ds = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true);
    if (ds + csize > u8.length) throw new ZipError("TRUNCATED");
    entries.set(name, { name, method, crc, csize, size, raw: u8.subarray(ds, ds + csize) });
    p += 46 + nl + xl + cl;
  }
  return entries;
}
export async function entryBytes(en) {
  const out = en.method === 0 ? en.raw : en.method === 8 ? await inflate(en.raw) : null;
  if (!out) throw new ZipError("UNSUPPORTED_METHOD");
  if (out.length !== en.size || crc32(out) !== en.crc) throw new ZipError("CRC_MISMATCH:" + en.name);
  return out;
}
export const entryText = async (en) => td.decode(await entryBytes(en));

// entries: [{name, raw, method, crc, csize, size}] (copied as-is) or {name, data:Uint8Array|string} (new content)
export async function writeZip(list) {
  const parts = []; const central = []; let off = 0;
  for (const it of list) {
    let { name, raw, method, crc, csize, size } = it;
    if (it.data !== undefined) {
      const data = typeof it.data === "string" ? te.encode(it.data) : it.data;
      crc = crc32(data); size = data.length; raw = await deflate(data); method = 8; csize = raw.length;
    }
    const nb = te.encode(name), lh = new Uint8Array(30), d = new DataView(lh.buffer);
    d.setUint32(0, 0x04034b50, true); d.setUint16(4, 20, true); d.setUint16(6, 0x0800, true); d.setUint16(8, method, true);
    d.setUint16(10, 0, true); d.setUint16(12, 0x21, true); d.setUint32(14, crc, true); d.setUint32(18, csize, true); d.setUint32(22, size, true);
    d.setUint16(26, nb.length, true); d.setUint16(28, 0, true);
    const ch = new Uint8Array(46), c = new DataView(ch.buffer);
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, method, true);
    c.setUint16(12, 0, true); c.setUint16(14, 0x21, true); c.setUint32(16, crc, true); c.setUint32(20, csize, true); c.setUint32(24, size, true);
    c.setUint16(28, nb.length, true); c.setUint32(42, off, true);
    parts.push(lh, nb, raw); central.push(ch, nb); off += 30 + nb.length + raw.length;
  }
  const cdSize = central.reduce((a, b) => a + b.length, 0), eo = new Uint8Array(22), e = new DataView(eo.buffer);
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, list.length, true); e.setUint16(10, list.length, true); e.setUint32(12, cdSize, true); e.setUint32(16, off, true);
  const all = [...parts, ...central, eo]; const total = all.reduce((a, b) => a + b.length, 0); const out = new Uint8Array(total); let q = 0;
  for (const a of all) { out.set(a, q); q += a.length; }
  return out;
}

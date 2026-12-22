// Small ZIP writer (for building .xlsx downloads) using the browser's
// built-in CompressionStream. Parts can be strings or async iterables of
// strings, so a sheet with a million rows is generated and compressed in
// pieces. Writes ZIP64 records automatically when a part or the archive
// passes 4 GB.

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32Update(crc, bytes) {
  let c = crc ^ 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

const encoder = new TextEncoder();
const MAX32 = 0xffffffff;

async function* asChunks(data) {
  if (typeof data === "string") yield data;
  else yield* data;
}

async function deflatePart(data) {
  const cs = new CompressionStream("deflate-raw");
  const writer = cs.writable.getWriter();
  const reader = cs.readable.getReader();
  const out = [];
  let compressedSize = 0;
  const drain = (async () => {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return;
      out.push(value);
      compressedSize += value.byteLength;
    }
  })();
  let crc = 0;
  let size = 0;
  for await (const str of asChunks(data)) {
    const bytes = encoder.encode(str);
    crc = crc32Update(crc, bytes);
    size += bytes.length;
    await writer.write(bytes);
  }
  await writer.close();
  await drain;
  return { out, compressedSize, crc, size };
}

function u16(v) { const b = new Uint8Array(2); new DataView(b.buffer).setUint16(0, v, true); return b; }
function u32(v) { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, v >>> 0, true); return b; }
function u64(v) { const b = new Uint8Array(8); new DataView(b.buffer).setBigUint64(0, BigInt(v), true); return b; }
function cat(...arrs) {
  const n = arrs.reduce((s, a) => s + a.length, 0);
  const out = new Uint8Array(n);
  let o = 0;
  for (const a of arrs) { out.set(a, o); o += a.length; }
  return out;
}

/**
 * Build a zip Blob. parts: [{ name, data }] where data is a string or an
 * (async) iterable of strings. onPart(name) is called as each part starts.
 */
export async function buildZip(parts, { onPart } = {}) {
  const blobParts = [];
  const central = [];
  let offset = 0;
  // DOS date/time for "now" (any valid value works; Excel ignores it).
  const d = new Date();
  const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();

  for (const part of parts) {
    onPart?.(part.name);
    const name = encoder.encode(part.name);
    const { out, compressedSize, crc, size } = await deflatePart(part.data);
    const zip64 = size >= MAX32 || compressedSize >= MAX32 || offset >= MAX32;
    const localExtra = zip64 ? cat(u16(1), u16(16), u64(size), u64(compressedSize)) : new Uint8Array(0);
    const local = cat(
      u32(0x04034b50), u16(zip64 ? 45 : 20), u16(0x800), u16(8), u16(dosTime), u16(dosDate),
      u32(crc), u32(zip64 ? MAX32 : compressedSize), u32(zip64 ? MAX32 : size),
      u16(name.length), u16(localExtra.length), name, localExtra
    );
    blobParts.push(local, ...out);
    central.push({ name, crc, size, compressedSize, offset, zip64, dosTime, dosDate });
    offset += local.length + compressedSize;
  }

  const cdStart = offset;
  let cdSize = 0;
  for (const e of central) {
    const extra = e.zip64 ? cat(u16(1), u16(24), u64(e.size), u64(e.compressedSize), u64(e.offset)) : new Uint8Array(0);
    const rec = cat(
      u32(0x02014b50), u16(e.zip64 ? 45 : 20), u16(e.zip64 ? 45 : 20), u16(0x800), u16(8), u16(e.dosTime), u16(e.dosDate),
      u32(e.crc), u32(e.zip64 ? MAX32 : e.compressedSize), u32(e.zip64 ? MAX32 : e.size),
      u16(e.name.length), u16(extra.length), u16(0), u16(0), u16(0), u32(0), u32(e.zip64 ? MAX32 : e.offset),
      e.name, extra
    );
    blobParts.push(rec);
    cdSize += rec.length;
  }
  const needs64 = central.some((e) => e.zip64) || cdStart >= MAX32 || central.length >= 0xffff;
  if (needs64) {
    const eocd64At = cdStart + cdSize;
    blobParts.push(
      cat(u32(0x06064b50), u64(44), u16(45), u16(45), u32(0), u32(0), u64(central.length), u64(central.length), u64(cdSize), u64(cdStart)),
      cat(u32(0x07064b50), u32(0), u64(eocd64At), u32(1))
    );
  }
  blobParts.push(
    cat(
      u32(0x06054b50), u16(0), u16(0),
      u16(needs64 ? 0xffff : central.length), u16(needs64 ? 0xffff : central.length),
      u32(needs64 ? MAX32 : cdSize), u32(needs64 ? MAX32 : cdStart), u16(0)
    )
  );
  return new Blob(blobParts, { type: "application/zip" });
}

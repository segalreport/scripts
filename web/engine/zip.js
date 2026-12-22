// Minimal streaming ZIP reader for very large archives.
//
// Reads the central directory from the end of the Blob, then hands out each
// entry as a ReadableStream that is decompressed on the fly with the
// built-in DecompressionStream. Nothing is loaded into memory whole, so a
// multi-gigabyte zip works the same as a small one. Supports ZIP64 (archives
// or members over 4 GB, or more than 65,535 entries), stored and deflated
// members. Encrypted members and exotic compression methods (Deflate64,
// bzip2, LZMA, zstd) are reported as errors with a plain-language fix.

export class ZipError extends Error {}

const SIG_EOCD = 0x06054b50;
const SIG_EOCD64_LOCATOR = 0x07064b50;
const SIG_EOCD64 = 0x06064b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_LOCAL = 0x04034b50;

const METHOD_NAMES = { 9: "Deflate64", 12: "bzip2", 14: "LZMA", 93: "Zstandard", 95: "XZ", 98: "PPMd" };

async function readBytes(blob, start, end) {
  return new Uint8Array(await blob.slice(start, end).arrayBuffer());
}

function u64(view, off) {
  const n = view.getBigUint64(off, true);
  if (n > BigInt(Number.MAX_SAFE_INTEGER)) throw new ZipError("ZIP64 value too large");
  return Number(n);
}

const utf8 = new TextDecoder("utf-8");
const utf8Strict = new TextDecoder("utf-8", { fatal: true });
const latin = new TextDecoder("windows-1252");

function decodeName(bytes, utf8Flag) {
  if (utf8Flag) return utf8.decode(bytes);
  try {
    return utf8Strict.decode(bytes);
  } catch {
    return latin.decode(bytes);
  }
}

/** True if the first bytes of a Blob look like a ZIP archive. */
export async function looksLikeZip(blob) {
  if (blob.size < 22) return false;
  const b = await readBytes(blob, 0, 4);
  return b[0] === 0x50 && b[1] === 0x4b && (b[2] === 3 || b[2] === 5 || b[2] === 7);
}

/**
 * List the entries of a ZIP stored in a Blob/File.
 * Returns [{ name, isDir, method, encrypted, compressedSize, size, crc, localOffset }].
 */
export async function listZip(blob) {
  const size = blob.size;
  if (size < 22) throw new ZipError("File is too small to be a zip archive");
  const tailLen = Math.min(size, 22 + 65535 + 20);
  const tailStart = size - tailLen;
  const tail = await readBytes(blob, tailStart, size);
  const tv = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);

  let eocd = -1;
  for (let i = tail.length - 22; i >= 0; i--) {
    if (tv.getUint32(i, true) === SIG_EOCD) { eocd = i; break; }
  }
  if (eocd < 0) throw new ZipError("Not a zip archive, or the archive is damaged or incomplete (no end-of-archive record)");

  let total = tv.getUint16(eocd + 10, true);
  let cdSize = tv.getUint32(eocd + 12, true);
  let cdOffset = tv.getUint32(eocd + 16, true);

  // ZIP64: a locator sits right before the classic end record.
  const loc = eocd - 20;
  if (loc >= 0 && tv.getUint32(loc, true) === SIG_EOCD64_LOCATOR) {
    const eocd64Offset = u64(tv, loc + 8);
    const rec = await readBytes(blob, eocd64Offset, eocd64Offset + 56);
    const rv = new DataView(rec.buffer, rec.byteOffset, rec.byteLength);
    if (rv.getUint32(0, true) !== SIG_EOCD64) throw new ZipError("Damaged ZIP64 end-of-archive record");
    total = u64(rv, 32);
    cdSize = u64(rv, 40);
    cdOffset = u64(rv, 48);
  }

  if (cdOffset + cdSize > size) throw new ZipError("The zip archive looks truncated (it may not have finished downloading)");
  const cd = await readBytes(blob, cdOffset, cdOffset + cdSize);
  const cv = new DataView(cd.buffer, cd.byteOffset, cd.byteLength);
  const entries = [];
  let p = 0;
  for (let n = 0; n < total && p + 46 <= cd.length; n++) {
    if (cv.getUint32(p, true) !== SIG_CENTRAL) throw new ZipError("Damaged zip directory");
    const flags = cv.getUint16(p + 8, true);
    const method = cv.getUint16(p + 10, true);
    const crc = cv.getUint32(p + 16, true);
    let compressedSize = cv.getUint32(p + 20, true);
    let uncompressedSize = cv.getUint32(p + 24, true);
    const nameLen = cv.getUint16(p + 28, true);
    const extraLen = cv.getUint16(p + 30, true);
    const commentLen = cv.getUint16(p + 32, true);
    let localOffset = cv.getUint32(p + 42, true);
    const name = decodeName(cd.subarray(p + 46, p + 46 + nameLen), (flags & 0x800) !== 0);

    // ZIP64 extended information: only the fields that overflowed are present.
    let e = p + 46 + nameLen;
    const extraEnd = e + extraLen;
    while (e + 4 <= extraEnd) {
      const id = cv.getUint16(e, true);
      const len = cv.getUint16(e + 2, true);
      if (id === 0x0001) {
        let q = e + 4;
        if (uncompressedSize === 0xffffffff) { uncompressedSize = u64(cv, q); q += 8; }
        if (compressedSize === 0xffffffff) { compressedSize = u64(cv, q); q += 8; }
        if (localOffset === 0xffffffff) { localOffset = u64(cv, q); q += 8; }
      }
      e += 4 + len;
    }

    entries.push({
      name,
      isDir: name.endsWith("/"),
      method,
      encrypted: (flags & 0x1) !== 0,
      compressedSize,
      size: uncompressedSize,
      crc,
      localOffset,
    });
    p = extraEnd + commentLen;
  }
  return entries;
}

async function dataStart(blob, entry) {
  const h = await readBytes(blob, entry.localOffset, entry.localOffset + 30);
  const hv = new DataView(h.buffer, h.byteOffset, h.byteLength);
  if (hv.getUint32(0, true) !== SIG_LOCAL) throw new ZipError(`Damaged zip entry: ${entry.name}`);
  return entry.localOffset + 30 + hv.getUint16(26, true) + hv.getUint16(28, true);
}

function checkSupported(entry) {
  if (entry.encrypted) {
    throw new ZipError(`${entry.name} is password-protected. Unzip it with the password, then add the files directly.`);
  }
  if (entry.method !== 0 && entry.method !== 8) {
    const what = METHOD_NAMES[entry.method] || `method ${entry.method}`;
    throw new ZipError(
      `${entry.name} uses ${what} compression, which browsers can't read. Unzip it and add the files directly, or re-zip with standard compression.`
    );
  }
}

/**
 * Open one entry as a stream of decompressed bytes.
 * onCompressedBytes(n) is called as compressed bytes are consumed (for progress).
 */
export async function openEntry(blob, entry, onCompressedBytes) {
  checkSupported(entry);
  const start = await dataStart(blob, entry);
  let stream = blob.slice(start, start + entry.compressedSize).stream();
  if (onCompressedBytes) stream = stream.pipeThrough(countBytes(onCompressedBytes));
  if (entry.method === 8) stream = stream.pipeThrough(new DecompressionStream("deflate-raw"));
  return stream;
}

/**
 * Get an entry as a random-access Blob (needed for an .xlsx or a zip inside
 * a zip). Stored entries are a zero-copy slice of the outer file; deflated
 * ones are decompressed into a new Blob.
 */
export async function entryBlob(blob, entry, onCompressedBytes) {
  checkSupported(entry);
  const start = await dataStart(blob, entry);
  if (entry.method === 0) {
    if (onCompressedBytes) onCompressedBytes(entry.compressedSize);
    return blob.slice(start, start + entry.compressedSize);
  }
  const stream = await openEntry(blob, entry, onCompressedBytes);
  const parts = [];
  const reader = stream.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    parts.push(value);
  }
  return new Blob(parts);
}

/** A pass-through TransformStream that reports how many bytes flowed through. */
export function countBytes(onBytes) {
  return new TransformStream({
    transform(chunk, controller) {
      onBytes(chunk.byteLength);
      controller.enqueue(chunk);
    },
  });
}

/** Entries that are never data: folders and macOS / Windows metadata. */
export function isJunkEntry(name) {
  const base = name.split("/").pop();
  return (
    name.endsWith("/") ||
    name.startsWith("__MACOSX/") ||
    name.includes("/__MACOSX/") ||
    base.startsWith("._") ||
    base === ".DS_Store" ||
    base === "Thumbs.db" ||
    base.startsWith("~$")
  );
}

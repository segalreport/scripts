// Turning inputs into scan jobs, and running one job.
//
// A job is one file to read: a top-level file the user added, or one member
// of a zip. Zips themselves are expanded into jobs by the coordinator (the
// page), so a zip of 40 exports is spread across all worker threads. Runs in
// a Web Worker in the browser and directly under Node in the tests.

import { listZip, openEntry, entryBlob, isJunkEntry } from "./zip.js";
import { scanCsvBlob, scanCsvStream, scanXlsxBlob } from "./scanner.js";

/** File name -> "csv" | "csvgz" | "xlsx" | "zip" | "xls" | null (ignored). */
export function formatFromName(name) {
  const n = name.toLowerCase();
  if (n.endsWith(".csv")) return "csv";
  if (n.endsWith(".csv.gz")) return "csvgz";
  if (n.endsWith(".xlsx") || n.endsWith(".xlsm")) return "xlsx";
  if (n.endsWith(".zip")) return "zip";
  if (n.endsWith(".xls")) return "xls";
  return null;
}

/**
 * Check a top-level file's first bytes and correct its format if the name
 * lies (records portals sometimes send an .xlsx named .csv, or the reverse).
 * Returns { format, note } where note explains any correction.
 */
export async function sniffFormat(blob, format) {
  const head = new Uint8Array(await blob.slice(0, 8).arrayBuffer());
  const isZip = head[0] === 0x50 && head[1] === 0x4b;
  const isOle = head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0;
  const isGzip = head[0] === 0x1f && head[1] === 0x8b;
  if (isOle) return { format: "xls" };
  if (format === "csv" && isZip) return { format: "xlsx", note: "is named .csv but is an Excel workbook; read it as Excel" };
  if (format === "csv" && isGzip) return { format: "csvgz", note: "is gzip-compressed; decompressed it" };
  if (format === "xlsx" && !isZip && blob.size > 0) return { format: "csv", note: "is named .xlsx but is plain text; read it as CSV" };
  return { format };
}

export const XLS_MESSAGE =
  "Old Excel format (.xls). Open it in Excel, LibreOffice or Google Sheets and save it as .xlsx or .csv, then add it again.";

/**
 * List a zip's scannable members as job descriptions.
 * Returns { jobs: [{ entry, name, format }], ignored: [names], unsupported: [{name, reason}] }.
 */
export async function expandZip(blob) {
  const entries = await listZip(blob);
  const jobs = [];
  const ignored = [];
  const unsupported = [];
  for (const entry of entries) {
    if (isJunkEntry(entry.name)) continue;
    const format = formatFromName(entry.name);
    if (!format) { ignored.push(entry.name); continue; }
    if (format === "xls") { unsupported.push({ name: entry.name, reason: XLS_MESSAGE }); continue; }
    jobs.push({ entry, name: entry.name, format });
  }
  return { jobs, ignored, unsupported };
}

/**
 * Run one job.
 *   job   = { blob, entry?, name, format }
 *   hooks = { newScanner(name), onBytes(n), addTotal(n), onPhase(text) }
 * Returns { scanners, sheetNames?, extracted? } - "extracted" is a Blob for
 * a zip found inside a zip, which the coordinator expands into more jobs.
 */
export async function runJob(job, hooks) {
  const { format, entry } = job;
  let blob = job.blob;

  if (entry) {
    hooks.addTotal(entry.compressedSize);
    if (format === "csv" || format === "csvgz") {
      const scanner = hooks.newScanner(job.name);
      let stream = await openEntry(blob, entry, hooks.onBytes);
      if (format === "csvgz") stream = stream.pipeThrough(new DecompressionStream("gzip"));
      hooks.onPhase?.("Reading");
      await scanCsvStream(stream, scanner);
      return { scanners: [scanner] };
    }
    hooks.onPhase?.("Unpacking");
    blob = await entryBlob(blob, entry, hooks.onBytes);
    if (format === "zip") return { scanners: [], extracted: blob };
  } else if (format === "csv" || format === "csvgz") {
    hooks.addTotal(blob.size);
  }

  if (format === "csv" || format === "csvgz") {
    hooks.onPhase?.("Reading");
    return { scanners: await scanCsvBlob(blob, { ...hooks }, job.name, { gzip: format === "csvgz" }) };
  }
  if (format === "xlsx") {
    hooks.onPhase?.("Reading");
    const { scanners, sheetNames } = await scanXlsxBlob(blob, { ...hooks, setTotal: hooks.addTotal }, job.name);
    return { scanners, sheetNames };
  }
  if (format === "zip") return { scanners: [], extracted: blob };
  throw new Error(`Unsupported file type: ${job.name}`);
}

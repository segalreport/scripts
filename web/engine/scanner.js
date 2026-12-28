// The scan loop: the JavaScript twin of main() in flock_flag.py, applied to
// one table (a CSV file, or one worksheet of a workbook) at a time.
//
// TableScanner mirrors the Python per-row logic exactly (header detection,
// blank/redacted reasons, Case # and Moderation handling) and also keeps a
// few running tallies the website shows live: per-category and per-agency
// counts, the date range of the searches, and a short feed of recent hits.
// The source drivers below feed it rows from CSV, gzipped CSV, and .xlsx.

import { createCategorizer } from "./classify.js";
import { CsvParser } from "./csv.js";
import { openWorkbook } from "./xlsx.js";
import { countBytes } from "./zip.js";

const CASE_HEADERS = ["case #", "case#", "case number", "case no", "case no.", "case"];

/** Index of the first header equal to name (case-insensitive), or -1. */
export function colIndex(headers, name) {
  const want = name.toLowerCase();
  for (let i = 0; i < headers.length; i++) if (headers[i].trim().toLowerCase() === want) return i;
  return -1;
}

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);

/** Search Time cell -> epoch ms, or NaN. Handles ISO, US dates, Excel serials. */
export function parseWhen(v) {
  if (!v) return NaN;
  if (/^\d{5}(\.\d+)?$/.test(v)) {
    const serial = parseFloat(v);
    if (serial > 20000 && serial < 80000) return EXCEL_EPOCH_MS + serial * 86400000;
  }
  return Date.parse(v.replace(/(\d)\s+(UTC|GMT)$/i, "$1Z"));
}

class StopReading extends Error {}

// Default classifier (every category on), shared per thread: reasons repeat
// across files. A scan with some categories turned off passes its own.
const defaultCategorize = createCategorizer();

// Strings cut from a big text chunk keep the whole chunk alive in memory (a
// V8 detail). Anything kept past the current chunk - flagged rows, agency
// names - is copied first so a multi-gigabyte scan doesn't pin its input.
function own(s) {
  return s.length > 12 ? (" " + s).slice(1) : s;
}

export class TableScanner {
  constructor(name, categorize = defaultCategorize) {
    this.name = name;
    this.categorize = categorize;
    this.status = "pending";
    this.error = null;
    this.headers = null;
    this.rows = 0;
    this.flagged = 0;
    this.catCounts = Object.create(null);
    this.agencies = new Map(); // agency -> { rows, flagged }
    this.timeMin = Infinity;
    this.timeMax = -Infinity;
    this.pending = []; // flagged rows not yet handed off: [categoryString, rowArray]
    this.recent = []; // last few hits for the live feed
  }

  /** First row of the table. Returns true if the table should be scanned. */
  header(raw) {
    if (!raw) {
      this.status = "skipped (empty)";
      return false;
    }
    const headers = raw.map((h) => h.trim());
    this.headers = headers;
    if (colIndex(headers, "Flag_Category") !== -1) {
      this.status = "skipped (scanner output)";
      return false;
    }
    this.reasonCol = colIndex(headers, "reason");
    if (this.reasonCol === -1) {
      this.status = "skipped (no Reason col)";
      return false;
    }
    this.modCol = colIndex(headers, "moderation");
    this.caseCol = -1;
    for (const name of CASE_HEADERS) {
      const i = colIndex(headers, name);
      if (i !== -1) { this.caseCol = i; break; }
    }
    this.orgCol = colIndex(headers, "org name");
    this.timeCol = colIndex(headers, "search time");
    this.isoTimes = null;
    this.status = "scanning";
    return true;
  }

  row(r) {
    this.rows++;
    const rc = this.reasonCol;
    if (r.length <= rc) return;
    const reason = r[rc].trim();
    const moderation = this.modCol !== -1 && r.length > this.modCol ? r[this.modCol].trim() : null;
    const caseNumber = this.caseCol !== -1 && r.length > this.caseCol ? r[this.caseCol].trim() : "";

    const agency = this.orgCol !== -1 && r.length > this.orgCol ? r[this.orgCol].trim() : "";
    let a = this.agencies.get(agency);
    if (!a) this.agencies.set(own(agency), (a = { rows: 0, flagged: 0 }));
    a.rows++;
    if (this.timeCol !== -1 && r.length > this.timeCol) this._time(r[this.timeCol]);

    const hasReason = reason !== "" && reason !== "***";
    const hasMod = !!moderation;
    const hasCase = caseNumber !== "" && caseNumber !== "***";
    if (!hasReason && !hasMod && !hasCase) return;

    const cats = this.categorize(hasReason ? reason : "", moderation, hasCase ? caseNumber : null);
    if (!cats.length) return;
    this.flagged++;
    a.flagged++;
    for (const c of cats) this.catCounts[c] = (this.catCounts[c] || 0) + 1;
    this.pending.push([cats.join(" | "), r.map(own)]);
    this.recent.push({ reason: reason.length > 160 ? reason.slice(0, 157) + "..." : reason, cats, agency });
    if (this.recent.length > 12) this.recent.shift();
  }

  _time(v) {
    v = v.trim();
    if (!v) return;
    if (this.isoTimes === null) this.isoTimes = /^\d{4}-\d{2}-\d{2}/.test(v);
    let t;
    if (this.isoTimes && /^\d{4}-\d{2}-\d{2}/.test(v)) t = Date.parse(v.slice(0, 19).replace(" ", "T") + "Z");
    else t = parseWhen(v);
    if (t === t) {
      if (t < this.timeMin) this.timeMin = t;
      if (t > this.timeMax) this.timeMax = t;
    }
  }

  /** Hand off flagged rows collected since the last call. */
  takePending() {
    const p = this.pending;
    this.pending = [];
    return p;
  }

  finish() {
    if (this.status === "scanning") this.status = "ok";
  }

  fail(err) {
    this.status = "error";
    this.error = err && err.message ? err.message : String(err);
  }

  summary() {
    return {
      name: this.name,
      status: this.status,
      error: this.error,
      headers: this.headers,
      rows: this.rows,
      flagged: this.flagged,
      catCounts: { ...this.catCounts },
      agencies: Object.fromEntries(this.agencies),
      timeMin: Number.isFinite(this.timeMin) ? this.timeMin : null,
      timeMax: Number.isFinite(this.timeMax) ? this.timeMax : null,
    };
  }
}

// --------------------------------------------------------------------------
// Source drivers
// ctx = { newScanner(name) -> TableScanner, onBytes(n), onPhase(text) }
// --------------------------------------------------------------------------

/** Scan a byte stream of CSV text. The caller does any decompression. */
export async function scanCsvStream(byteStream, scanner) {
  let started = false;
  let stop = false;
  const parser = new CsvParser((row) => {
    if (stop) return;
    if (!started) {
      started = true;
      if (!scanner.header(row)) {
        stop = true;
        throw new StopReading();
      }
      return;
    }
    scanner.row(row);
  });
  const reader = byteStream.pipeThrough(new TextDecoderStream("utf-8")).getReader();
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      parser.push(value);
    }
    parser.end();
    if (!started) scanner.header(null);
    scanner.finish();
  } catch (err) {
    if (err instanceof StopReading) {
      reader.cancel().catch(() => {});
      return;
    }
    reader.cancel().catch(() => {});
    scanner.fail(err);
  }
}

/** A plain or gzipped CSV file (Blob). */
export async function scanCsvBlob(blob, ctx, name, { gzip = false } = {}) {
  const scanner = ctx.newScanner(name);
  let stream = blob.stream().pipeThrough(countBytes(ctx.onBytes));
  if (gzip) stream = stream.pipeThrough(new DecompressionStream("gzip"));
  await scanCsvStream(stream, scanner);
  return [scanner];
}

/**
 * An .xlsx workbook (Blob). Every worksheet is scanned as its own table.
 * Returns { scanners, sheetNames }.
 */
export async function scanXlsxBlob(blob, ctx, name) {
  const wb = await openWorkbook(blob);
  const sheetNames = wb.sheets.map((s) => s.name);
  const worksheets = wb.sheets.filter((s) => s.kind === "worksheet");
  ctx.setTotal?.(
    worksheets.reduce((n, s) => n + (s.entry ? s.entry.compressedSize : 0), 0) +
      (wb.sharedStringsEntry ? wb.sharedStringsEntry.compressedSize : 0)
  );
  const scanners = [];
  for (const sheet of worksheets) {
    const label = sheetNames.length > 1 ? `${name} › ${sheet.name}` : name;
    const scanner = ctx.newScanner(label);
    scanner.sheet = sheet.name;
    scanners.push(scanner);
    let started = false;
    try {
      ctx.onPhase?.(sheetNames.length > 1 ? `Reading sheet "${sheet.name}"` : "Reading");
      await wb.read(
        sheet,
        (row) => {
          if (!started) {
            started = true;
            if (!scanner.header(row)) throw new StopReading();
            return;
          }
          scanner.row(row);
        },
        ctx.onBytes
      );
      if (!started) scanner.header(null);
      scanner.finish();
    } catch (err) {
      if (!(err instanceof StopReading)) scanner.fail(err);
    }
  }
  return { scanners, sheetNames };
}

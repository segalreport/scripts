// Coordinator: turns the user's files into scan jobs, runs them through a
// runner (a pool of Web Workers in the browser, a direct call in tests),
// expands zips (including zips inside zips), skips duplicates, and keeps the
// live totals the page draws: bytes done, rows, flags, per-category counts,
// per-file progress, and a feed of recent hits.
//
// runner = {
//   capacity: number of jobs to run at once,
//   run(job, events) -> Promise<{ sources: [summary + flaggedRows], extracted?: Blob, sheetNames? }>
//      where events = { progress(p), flags(sourceKey, rows), recent(items) }
//   cancel()
// }

import { formatFromName, sniffFormat, expandZip, XLS_MESSAGE } from "./jobs.js";
import { buildResults } from "./results.js";
import { executeJob } from "./execute.js";

let nextId = 1;

export class Coordinator {
  /** enabled: labels to flag (array), or null for every category. */
  constructor({ runner, onUpdate = () => {}, onLog = () => {}, enabled = null }) {
    this.runner = runner;
    this.enabled = enabled;
    this.onUpdate = onUpdate;
    this.onLog = onLog;
    this.jobs = []; // display list: every file/member we will read
    this.queue = [];
    this.sources = [];
    this.flagBuffers = new Map(); // sourceKey -> flagged rows
    this.notes = [];
    this.warnings = [];
    this.errors = [];
    this.ignored = [];
    this.seen = new Map();
    this.totalWeight = 0;
    this.recent = [];
    this.totals = { rows: 0, flagged: 0, cats: Object.create(null) };
    this.cancelled = false;
    this.startTime = 0;
  }

  _dedupe(key, label) {
    const prev = this.seen.get(key);
    if (prev) {
      this.notes.push(`Skipped ${label}: it has the same name and size as ${prev}, which was already scanned.`);
      return true;
    }
    this.seen.set(key, label);
    return false;
  }

  _addJob(spec) {
    const job = {
      id: nextId++,
      phase: "Waiting",
      status: "queued",
      done: 0,
      total: 0,
      rows: 0,
      flagged: 0,
      cats: Object.create(null),
      enabled: this.enabled,
      ...spec,
    };
    this.jobs.push(job);
    this.queue.push(job);
    return job;
  }

  /** files: [{ blob, path }] - path is what the user sees (folder/name). */
  async addInputs(files) {
    for (const { blob, path } of files) {
      const base = path.split("/").pop();
      let format = formatFromName(base);
      if (!format) {
        if (!base.startsWith(".")) this.ignored.push(path);
        continue;
      }
      if (format === "xls") { this.errors.push([path, XLS_MESSAGE]); continue; }
      const sniff = await sniffFormat(blob, format);
      if (sniff.note) this.notes.push(`${path} ${sniff.note}.`);
      format = sniff.format;
      if (format === "xls") { this.errors.push([path, XLS_MESSAGE]); continue; }
      if (blob.size === 0) {
        this.sources.push(emptySource(path));
        continue;
      }
      if (this._dedupe(`${base}|${blob.size}`, path)) continue;
      this.totalWeight += blob.size;
      if (format === "zip") await this._expandZip(blob, path, blob.size);
      else this._addJob({ blob, name: path, sortKey: path, format, weight: blob.size });
    }
  }

  async _expandZip(blob, path, weight) {
    let listing;
    try {
      listing = await expandZip(blob);
    } catch (err) {
      this.errors.push([path, err.message]);
      this.totalWeight -= weight;
      return;
    }
    const { jobs, ignored, unsupported } = listing;
    for (const name of ignored) this.ignored.push(`${path}/${name}`);
    for (const u of unsupported) this.errors.push([`${path}/${u.name}`, u.reason]);
    const sum = jobs.reduce((n, j) => n + j.entry.compressedSize, 0) || 1;
    let used = 0;
    for (const j of jobs) {
      const name = `${path}/${j.name}`;
      const base = j.name.split("/").pop();
      if (this._dedupe(`${base}|${j.entry.size}|${j.entry.crc}`, name)) continue;
      const w = (j.entry.compressedSize / sum) * weight;
      used += w;
      this._addJob({ blob, entry: j.entry, name, sortKey: name, format: j.format, weight: w });
    }
    this.totalWeight -= weight - used; // nothing to read in skipped members
    if (!jobs.length) this.notes.push(`${path} contains no CSV or Excel files.`);
  }

  get bytesDone() {
    let done = 0;
    for (const j of this.jobs) {
      if (j.status === "done" || j.status === "error") done += j.weight;
      else if (j.total > 0) done += j.weight * Math.min(1, j.done / j.total);
    }
    return done;
  }

  async run() {
    this.startTime = performance.now();
    const active = new Set();
    const launch = (job) => {
      job.status = "running";
      job.phase = "Starting";
      const p = this._runOne(job).finally(() => active.delete(p));
      active.add(p);
    };
    while (!this.cancelled && (this.queue.length || active.size)) {
      while (!this.cancelled && active.size < this.runner.capacity && this.queue.length) launch(this.queue.shift());
      if (active.size) await Promise.race(active);
    }
    this.endTime = performance.now();
    this.onUpdate(this);
    return this.cancelled ? null : this.results();
  }

  async _runOne(job) {
    const seenRows = { rows: 0, flagged: 0, cats: Object.create(null) };
    const events = {
      progress: (p) => {
        job.done = p.done;
        job.total = p.total;
        if (p.phase) job.phase = p.phase;
        // Job-level counters are cumulative; fold the change into the totals.
        this.totals.rows += p.rows - seenRows.rows;
        this.totals.flagged += p.flagged - seenRows.flagged;
        for (const [c, n] of Object.entries(p.cats)) {
          this.totals.cats[c] = (this.totals.cats[c] || 0) + n - (seenRows.cats[c] || 0);
          seenRows.cats[c] = n;
        }
        seenRows.rows = job.rows = p.rows;
        seenRows.flagged = job.flagged = p.flagged;
        job.cats = p.cats;
        this.onUpdate(this);
      },
      flags: (key, rows) => {
        let buf = this.flagBuffers.get(key);
        if (!buf) this.flagBuffers.set(key, (buf = []));
        for (const r of rows) buf.push(r);
      },
      recent: (items) => {
        for (const it of items) this.recent.push({ ...it, file: job.name });
        if (this.recent.length > 40) this.recent.splice(0, this.recent.length - 40);
      },
    };
    try {
      const res = await this.runner.run(job, events);
      for (const s of res.sources) {
        const flaggedRows = this.flagBuffers.get(s.key) || [];
        this.flagBuffers.delete(s.key);
        this.sources.push({ ...s, sortKey: s.name, flaggedRows, file: job.name });
        if (s.status === "error") job.error = s.error;
      }
      if (res.extracted) {
        job.phase = "Unpacked";
        const share = job.weight;
        job.weight = 0; // its children carry the weight from here
        await this._expandZip(res.extracted, job.name, share);
      }
      if (res.sheetNames && res.sheetNames.length > 1) job.sheets = res.sheetNames;
      job.status = res.sources.some((s) => s.status === "error") ? "error" : "done";
      job.phase = job.status === "error" ? "Error" : skippedPhase(res.sources) || "Done";
    } catch (err) {
      if (this.cancelled) return;
      job.status = "error";
      job.phase = "Error";
      job.error = err.message || String(err);
      this.errors.push([job.name, job.error]);
    }
    this.onUpdate(this);
  }

  cancel() {
    this.cancelled = true;
    this.runner.cancel();
  }

  results() {
    const res = buildResults(this.sources, {
      warnings: this.warnings,
      notes: this.notes,
      errors: this.errors,
    });
    res.ignored = this.ignored;
    res.inputs = this.jobs;
    res.runtimeMs = (this.endTime || performance.now()) - this.startTime;
    return res;
  }
}

function skippedPhase(sources) {
  if (!sources.length) return null;
  if (sources.every((s) => s.status.startsWith("skipped"))) return sources[0].status.replace("skipped ", "Skipped ");
  return null;
}

function emptySource(path) {
  return {
    name: path,
    sortKey: path,
    status: "skipped (empty)",
    headers: null,
    rows: 0,
    flagged: 0,
    catCounts: {},
    agencies: {},
    flaggedRows: [],
  };
}

// --------------------------------------------------------------------------
// A runner that executes jobs in the current thread (Node tests, or a
// browser without module-worker support).
// --------------------------------------------------------------------------
export function inlineRunner({ capacity = 1 } = {}) {
  return {
    capacity,
    cancel() {},
    run(job, events) {
      return executeJob(job, (type, p) => {
        if (type === "progress") events.progress(p);
        else if (type === "flags") events.flags(p.key, p.rows);
        else if (type === "recent") events.recent(p.items);
      });
    },
  };
}

// Run one job and report progress while it runs. Used by the Web Worker
// (web/scan-worker.js) and by the in-thread runner the tests use, so both
// report the same way:
//   emit("progress", { done, total, phase, rows, flagged, cats })
//   emit("flags",    { key, rows })      flagged rows, in batches
//   emit("recent",   { items })          latest hits for the live feed
// Resolves to { sources, extracted?, sheetNames? }.

import { runJob } from "./jobs.js";
import { TableScanner } from "./scanner.js";
import { createCategorizer } from "./classify.js";

// One memoizing classifier per set of enabled categories, reused across jobs.
const categorizers = new Map();
function categorizerFor(enabled) {
  if (!enabled) return undefined; // every category on: the scanner's default
  const key = [...enabled].sort().join("\u0001");
  let c = categorizers.get(key);
  if (!c) categorizers.set(key, (c = createCategorizer({ enabled: new Set(enabled) })));
  return c;
}

export async function executeJob(job, emit, { intervalMs = 150 } = {}) {
  const scanners = [];
  let done = 0;
  let total = 0;
  let phase = "Starting";

  const report = () => {
    let rows = 0;
    let flagged = 0;
    const cats = {};
    for (const s of scanners) {
      rows += s.rows;
      flagged += s.flagged;
      for (const c in s.catCounts) cats[c] = (cats[c] || 0) + s.catCounts[c];
      const pending = s.takePending();
      if (pending.length) emit("flags", { key: s.key, rows: pending });
      if (s.recent.length) emit("recent", { items: s.recent.splice(0) });
    }
    emit("progress", { done, total, phase, rows, flagged, cats });
  };

  // Report from inside the read loop as well as on a timer: when a fast
  // local file keeps the stream full, the worker's event loop never gets
  // round to timers, and the page would see no progress until the end.
  let last = Date.now();
  const maybeReport = () => {
    const now = Date.now();
    if (now - last >= intervalMs) {
      last = now;
      report();
    }
  };
  const timer = intervalMs ? setInterval(() => { last = Date.now(); report(); }, intervalMs) : null;
  try {
    const res = await runJob(job, {
      newScanner(name) {
        const s = new TableScanner(name, categorizerFor(job.enabled));
        s.key = `${job.id}:${scanners.length}`;
        scanners.push(s);
        return s;
      },
      onBytes: (n) => {
        done += n;
        if (intervalMs) maybeReport();
      },
      addTotal: (n) => { total += n; },
      onPhase: (p) => { phase = p; },
    });
    phase = "Done";
    report();
    return {
      sources: res.scanners.map((s) => ({ ...s.summary(), key: s.key })),
      extracted: res.extracted,
      sheetNames: res.sheetNames,
    };
  } finally {
    if (timer) clearInterval(timer);
  }
}

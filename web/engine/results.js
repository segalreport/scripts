// Assemble per-table scan results into one output, the way flock_flag.py
// does: tables in name order, the output columns are Source_File and
// Flag_Category followed by the union of every scanned table's headers (in
// first-seen order), and the statistics match the Run Summary tab.

/** Compare paths the way Python's sorted() does (by code point). */
export function byPath(a, b) {
  return a < b ? -1 : a > b ? 1 : 0;
}

/**
 * sources: [{ name, status, error, headers, rows, flagged, catCounts,
 *             agencies, timeMin, timeMax, flaggedRows: [[cats, row], ...],
 *             fileSize?, lastModified? }]
 * extra:   { warnings: [], notes: [], errors: [[name, msg]], filesIgnored: [] }
 */
export function buildResults(sources, extra = {}) {
  const ordered = [...sources].sort((a, b) => byPath(a.sortKey ?? a.name, b.sortKey ?? b.name));
  const warnings = [...(extra.warnings || [])];
  const notes = [...(extra.notes || [])];
  const errors = [...(extra.errors || [])];

  let unionHeaders = null;
  const signatures = new Map();
  let filesOk = 0;
  let filesSkipped = 0;
  let rowsReviewed = 0;
  let flaggedTotal = 0;
  const categoryCounts = Object.create(null);
  const agencies = new Map();
  let timeMin = Infinity;
  let timeMax = -Infinity;
  const perSource = [];

  for (const s of ordered) {
    const scanned = s.status === "ok" || s.status === "error";
    if (s.status === "skipped (scanner output)") {
      notes.push(`${s.name} looks like a results file from this scanner, so it was not scanned again.`);
      continue;
    }
    if (s.status === "skipped (no Reason col)") {
      warnings.push(`${s.name} has no 'Reason' column and was skipped.`);
      filesSkipped++;
    } else if (s.status === "skipped (empty)") {
      filesSkipped++;
    } else if (s.status === "error") {
      errors.push([s.name, s.error || "unknown error"]);
      filesSkipped++;
    } else if (s.status === "ok") {
      filesOk++;
    }
    perSource.push(s);
    if (!scanned) continue;

    signatures.set(s.headers.join("\u0000"), (signatures.get(s.headers.join("\u0000")) || 0) + 1);
    if (!unionHeaders) unionHeaders = [...s.headers];
    else for (const h of s.headers) if (!unionHeaders.includes(h)) unionHeaders.push(h);

    rowsReviewed += s.rows;
    flaggedTotal += s.flagged;
    for (const [c, n] of Object.entries(s.catCounts)) categoryCounts[c] = (categoryCounts[c] || 0) + n;
    for (const [name, a] of Object.entries(s.agencies || {})) {
      const t = agencies.get(name) || { rows: 0, flagged: 0 };
      t.rows += a.rows;
      t.flagged += a.flagged;
      agencies.set(name, t);
    }
    if (s.timeMin != null && s.timeMin < timeMin) timeMin = s.timeMin;
    if (s.timeMax != null && s.timeMax > timeMax) timeMax = s.timeMax;
  }

  if (signatures.size > 1) {
    const sorted = [...signatures.entries()].sort((a, b) => b[1] - a[1]);
    const standardLen = sorted[0][0].split("\u0000").length;
    for (const [sig, count] of sorted.slice(1)) {
      warnings.push(
        `${count} file(s) have a different column layout than the majority ` +
          `(${sig.split("\u0000").length} columns vs ${standardLen}); columns were merged by name into the output.`
      );
    }
  }

  const headers = ["Source_File", "Flag_Category", ...(unionHeaders || [])];
  const scannedSources = ordered.filter((s) => s.status === "ok" || s.status === "error");

  // Per-source column positions in the output, last duplicate header wins
  // (same as the Python script building a dict row).
  function* rows() {
    for (const s of scannedSources) {
      const last = new Map();
      s.headers.forEach((h, i) => last.set(h, i));
      const pos = headers.map((h, k) => (k < 2 ? -1 : last.get(h) ?? -1));
      for (const [cats, r] of s.flaggedRows) {
        const out = new Array(headers.length);
        out[0] = s.name;
        out[1] = cats;
        for (let k = 2; k < headers.length; k++) {
          const i = pos[k];
          out[k] = i === -1 ? "" : (r[i] ?? "");
        }
        yield out;
      }
    }
  }

  const okCounts = perSource.filter((s) => s.status === "ok").map((s) => s.rows);
  const biggest = perSource.filter((s) => s.status === "ok").sort((a, b) => b.rows - a.rows)[0];

  return {
    headers,
    rows,
    rowCount: flaggedTotal,
    categoryCounts,
    agencies,
    perSource,
    warnings,
    notes,
    errors,
    timeRange: Number.isFinite(timeMin) ? [timeMin, timeMax] : null,
    stats: {
      filesOk,
      filesSkipped,
      tables: perSource.length,
      rowsReviewed,
      flaggedRows: flaggedTotal,
      rowsMin: okCounts.length ? Math.min(...okCounts) : 0,
      rowsMax: okCounts.length ? Math.max(...okCounts) : 0,
      rowsAvg: okCounts.length ? okCounts.reduce((a, b) => a + b, 0) / okCounts.length : 0,
      biggest: biggest ? biggest.name : "",
    },
  };
}

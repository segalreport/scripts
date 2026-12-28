// Run statistics in the shapes the page, the workbook and a FinePrint share
// need: the Run Summary tab (mirrors build_summary_grid() in flock_flag.py),
// an Agencies tab, and a summary-only JSON document with no row data.

const ST_BOLD = 1;
const ST_TITLE = 2;
const ST_HEADER = 3;

const txt = (v, style = 0) => [v, false, style];
const num = (v, style = 0) => [v, true, style];

export const fmt = (n) => Math.round(n).toLocaleString("en-US");

export function humanSecs(seconds) {
  if (seconds < 90) return `${seconds.toFixed(1)} s`;
  let m = Math.floor(seconds / 60);
  const s = Math.floor(seconds % 60);
  if (m < 90) return `${m}m ${s}s`;
  const h = Math.floor(m / 60);
  m %= 60;
  return `${h}h ${m}m`;
}

export function humanBytes(n) {
  if (n < 1024) return `${n} B`;
  const units = ["KB", "MB", "GB", "TB"];
  let u = -1;
  do { n /= 1024; u++; } while (n >= 1024 && u < units.length - 1);
  return `${n.toFixed(n < 10 ? 1 : 0)} ${units[u]}`;
}

export function isoDate(ms) {
  return new Date(ms).toISOString().slice(0, 10);
}

/**
 * Per-agency table, most flagged first:
 * [{ agency, rows, flagged, rate, cats: [[category, n], ...] }]
 */
export function agencyTable(results) {
  const orgCol = results.headers.indexOf("Org Name");
  const byAgency = new Map();
  if (orgCol !== -1) {
    for (const r of results.rows()) {
      const a = (r[orgCol] || "").trim();
      let m = byAgency.get(a);
      if (!m) byAgency.set(a, (m = new Map()));
      for (const c of r[1].split(" | ")) m.set(c, (m.get(c) || 0) + 1);
    }
  }
  const out = [];
  for (const [agency, t] of results.agencies) {
    const cats = [...(byAgency.get(agency) || new Map())].sort((a, b) => b[1] - a[1]);
    out.push({ agency: agency || "(no agency listed)", rows: t.rows, flagged: t.flagged, rate: t.rows ? t.flagged / t.rows : 0, cats });
  }
  return out.sort((a, b) => b.flagged - a.flagged || b.rows - a.rows || (a.agency < b.agency ? -1 : 1));
}

/** The workbook's extra tabs: Run Summary and Agencies. */
export function summaryTabs(results, meta) {
  const st = results.stats;
  const reviewed = st.rowsReviewed;
  const flagged = st.flaggedRows;
  const rate = reviewed ? (flagged / reviewed) * 100 : 0;
  const secs = results.runtimeMs / 1000;
  const rps = secs > 0 ? reviewed / secs : 0;

  const grid = [[txt("Flock Audit Log Scan: Run Summary", ST_TITLE)], [txt("")]];
  const kv = [
    ["Run date", meta.started.toLocaleDateString("en-CA")],
    ["Started", meta.started.toLocaleTimeString()],
    ["Finished", meta.finished.toLocaleTimeString()],
    ["Runtime", humanSecs(secs)],
    ["Throughput", `${fmt(rps)} rows/sec`],
    ["Files and worksheets scanned", num(st.filesOk)],
    ["Skipped", num(st.filesSkipped)],
    ["Total rows reviewed", num(reviewed)],
    ["Total flagged rows", num(flagged)],
    ["Match rate", `${rate.toFixed(2)}%  (${fmt(flagged)} / ${fmt(reviewed)})`],
    ["Searches dated", results.timeRange ? `${isoDate(results.timeRange[0])} to ${isoDate(results.timeRange[1])}` : "unknown"],
    ["Warnings", num(results.warnings.length)],
    ["Errors", num(results.errors.length)],
    ["Categories turned off", meta.disabled && meta.disabled.length ? meta.disabled.join("; ") : "none (every category was on)"],
    ["Rules version", meta.rulesVersion],
    ["Scanned with", meta.appName],
  ];
  for (const [label, value] of kv) grid.push([txt(label, ST_BOLD), Array.isArray(value) ? value : txt(value)]);

  grid.push([txt("")], [txt("Coverage", ST_BOLD)]);
  if (results.perSource.length) {
    grid.push([txt("Rows per file (min / avg / max)"), txt(`${fmt(st.rowsMin)} / ${fmt(st.rowsAvg)} / ${fmt(st.rowsMax)}`)]);
    grid.push([txt("Largest file"), txt(`${st.biggest} (${fmt(st.rowsMax)} rows)`)]);
  }

  const section = (title, items, render) => {
    grid.push([txt("")], [txt(`${title} (${items.length})`, ST_BOLD)]);
    if (items.length) for (const it of items) grid.push(render(it));
    else grid.push([txt("  none")]);
  };
  section("Warnings", results.warnings, (w) => [txt("  • " + w)]);
  section("Notes", results.notes, (w) => [txt("  • " + w)]);
  section("Errors", results.errors, ([f, m]) => [txt("  • " + f), txt(m)]);

  grid.push([txt("")], [txt("Per-file breakdown", ST_BOLD)]);
  grid.push(["File", "Rows reviewed", "Flagged", "Status"].map((h) => txt(h, ST_HEADER)));
  for (const s of results.perSource) grid.push([txt(s.name), num(s.rows), num(s.flagged), txt(s.status === "error" ? `error: ${s.error}` : s.status)]);

  grid.push([txt("")], [txt("Category breakdown (rows can appear in multiple categories)", ST_BOLD)]);
  grid.push([txt("Category", ST_HEADER), txt("Flagged rows", ST_HEADER)]);
  for (const [c, n] of Object.entries(results.categoryCounts).sort((a, b) => b[1] - a[1])) grid.push([txt(c), num(n)]);

  const agencies = meta.agencies || agencyTable(results);
  const ag = [[txt("Agencies", ST_TITLE)], [txt("Every agency that ran a search in these files, most flagged searches first.")], [txt("")]];
  ag.push(["Agency", "Searches", "Flagged", "Flag rate", "Top categories"].map((h) => txt(h, ST_HEADER)));
  for (const a of agencies) {
    ag.push([
      txt(a.agency),
      num(a.rows),
      num(a.flagged),
      txt(a.rows ? `${(a.rate * 100).toFixed(2)}%` : ""),
      txt(a.cats.slice(0, 3).map(([c, n]) => `${c} (${fmt(n)})`).join("; ")),
    ]);
  }

  return [
    { name: "Run Summary", grid, colwidths: [46, 16, 12, 26] },
    { name: "Agencies", grid: ag, colwidths: [40, 12, 12, 10, 90] },
  ];
}

/** Summary-only share: statistics, no rows, no reason text. */
export function summaryJson(results, meta) {
  const agencies = meta.agencies || agencyTable(results);
  return {
    kind: "flock-audit-scan-summary",
    version: 1,
    rulesVersion: meta.rulesVersion,
    app: meta.appName,
    scannedAt: meta.finished.toISOString(),
    runtimeSeconds: Math.round(results.runtimeMs / 100) / 10,
    searchesDated: results.timeRange ? results.timeRange.map(isoDate) : null,
    totals: {
      rowsReviewed: results.stats.rowsReviewed,
      flaggedRows: results.stats.flaggedRows,
      filesScanned: results.stats.filesOk,
      filesSkipped: results.stats.filesSkipped,
    },
    categories: results.categoryCounts,
    categoriesTurnedOff: meta.disabled || [],
    agencies: agencies.map((a) => ({ agency: a.agency, searches: a.rows, flagged: a.flagged, categories: Object.fromEntries(a.cats) })),
    files: results.perSource.map((s) => ({ name: s.name, rows: s.rows, flagged: s.flagged, status: s.status })),
    warnings: results.warnings,
    errors: results.errors.map(([f, m]) => `${f}: ${m}`),
  };
}

// End-to-end engine test: the website's scanner must produce the same
// flagged rows, categories, columns and per-file row counts as the Python
// command-line script on the same exports, and must read the same data out
// of zips (nested and ZIP64) and gzip files.
//
//   node --test tests/

import { test } from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, openAsBlob } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Coordinator, inlineRunner } from "../web/engine/coordinator.js";
import { CsvParser } from "../web/engine/csv.js";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const dir = mkdtempSync(join(tmpdir(), "flockscan-"));
execFileSync("python3", [join(ROOT, "tools/make_fixtures.py"), dir]);
const pyOut = execFileSync(
  "python3",
  [join(ROOT, "flock_flag.py"), "--input", join(dir, "plain"), "--output", join(dir, "py.csv")],
  { encoding: "utf8" }
);

function parseCsv(text) {
  const rows = [];
  const p = new CsvParser((r) => rows.push(r));
  p.push(text);
  p.end();
  return rows;
}

async function scan(names) {
  const c = new Coordinator({ runner: inlineRunner({ capacity: 3 }) });
  const files = await Promise.all(
    names.map(async (n) => ({ blob: await openAsBlob(join(dir, n)), path: n.split("/").pop() }))
  );
  await c.addInputs(files);
  return c.run();
}

function asDicts(headers, rows) {
  return rows.map((r) => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? ""])));
}

const PLAIN = ["audit_crlf.csv", "audit_lf.csv", "audit_shared.xlsx", "empty.csv", "no_reason.csv"].map((n) => `plain/${n}`);

test("same flagged rows, categories and columns as flock_flag.py", async () => {
  const [pyHeaders, ...pyRows] = parseCsv(readFileSync(join(dir, "py.csv"), "utf8"));
  const res = await scan(PLAIN);
  assert.deepEqual(res.headers, pyHeaders, "output columns differ");

  // Python reads only the first worksheet; the website reads them all.
  const js = asDicts(res.headers, [...res.rows()])
    .filter((r) => !r.Source_File.endsWith("› Network Audit"))
    .map((r) => ({ ...r, Source_File: r.Source_File.replace(" › Audit", "") }));
  const py = asDicts(pyHeaders, pyRows);
  assert.equal(js.length, py.length, "flagged row count differs");
  for (let i = 0; i < py.length; i++) assert.deepEqual(js[i], py[i], `row ${i + 1} differs`);
});

test("same per-file row counts and skips as flock_flag.py", async () => {
  const res = await scan(PLAIN);
  const pyCounts = Object.fromEntries(
    [...pyOut.matchAll(/^\s+(\S+): (\d+) flagged\s+\(([\d,]+) rows\)/gm)].map((m) => [m[1], [+m[2], +m[3].replace(/,/g, "")]])
  );
  for (const [name, [flagged, rows]] of Object.entries(pyCounts)) {
    const src = res.perSource.find((s) => s.name === name || s.name === `${name} › Audit`);
    assert.ok(src, `missing source ${name}`);
    assert.equal(src.rows, rows, `${name}: rows`);
    assert.equal(src.flagged, flagged, `${name}: flagged`);
  }
  assert.ok(res.warnings.some((w) => w.startsWith("no_reason.csv has no 'Reason' column")));
  assert.equal(res.perSource.find((s) => s.name === "empty.csv").status, "skipped (empty)");
  assert.ok(res.perSource.some((s) => s.name === "audit_shared.xlsx › Network Audit" && s.rows > 0));
});

function rowsBySource(res) {
  const out = new Map();
  for (const r of asDicts(res.headers, [...res.rows()])) {
    const { Source_File, ...rest } = r;
    // Which columns exist depends on what else was scanned alongside (the
    // output is the union of all headers), so compare non-empty values only.
    const filled = Object.fromEntries(Object.entries(rest).filter(([, v]) => v !== ""));
    if (!out.has(Source_File)) out.set(Source_File, []);
    out.get(Source_File).push(JSON.stringify(filled));
  }
  return out;
}

test("zip, nested zip, ZIP64 and gzip inputs read the same data", async () => {
  const plain = rowsBySource(await scan(PLAIN));
  // Scanned separately: the duplicate check would (rightly) skip the second
  // copy of audit_crlf.csv if these were added together.
  const packed = new Map([
    ...rowsBySource(await scan(["bundle.zip", "audit_crlf.csv.gz"])),
    ...rowsBySource(await scan(["bundle64.zip"])),
  ]);
  const expect = {
    "bundle.zip/exports/2025/audit_crlf.csv": "audit_crlf.csv",
    "bundle64.zip/audit_crlf.csv": "audit_crlf.csv",
    "audit_crlf.csv.gz": "audit_crlf.csv",
    "bundle.zip/nested/inner.zip/audit_lf.csv": "audit_lf.csv",
    "bundle.zip/exports/audit_shared.xlsx › Audit": "audit_shared.xlsx › Audit",
    "bundle.zip/exports/audit_shared.xlsx › Network Audit": "audit_shared.xlsx › Network Audit",
  };
  for (const [packedName, plainName] of Object.entries(expect)) {
    assert.ok(packed.has(packedName), `nothing flagged from ${packedName}; got ${[...packed.keys()].join(", ")}`);
    assert.deepEqual(packed.get(packedName), plain.get(plainName), `${packedName} differs from ${plainName}`);
  }
});

test("macOS junk and folders inside zips are ignored", async () => {
  const res = await scan(["bundle.zip"]);
  assert.ok(!res.perSource.some((s) => s.name.includes("__MACOSX") || s.name.includes(".DS_Store")));
  assert.ok(!res.ignored.some((n) => n.includes("__MACOSX")));
});

test("the same file added twice is scanned once", async () => {
  const res = await scan(["bundle.zip", "bundle64.zip"]);
  assert.equal(res.perSource.filter((s) => s.name.endsWith("audit_crlf.csv")).length, 1);
  assert.ok(res.notes.some((n) => n.startsWith("Skipped bundle64.zip/audit_crlf.csv")));
});

test("workbook and CSV downloads round-trip the flagged rows", async () => {
  const { buildWorkbook, buildCsv } = await import("../web/engine/export.js");
  const { summaryTabs } = await import("../web/engine/report.js");
  const { openWorkbook } = await import("../web/engine/xlsx.js");
  const res = await scan(PLAIN);
  const rows = [...res.rows()];
  const now = new Date();
  const tabs = summaryTabs(res, { started: now, finished: now, rulesVersion: "test", appName: "test" });
  const xlsx = await buildWorkbook({ headers: res.headers, rows, tabs });
  const wb = await openWorkbook(xlsx);
  assert.deepEqual(wb.sheets.map((s) => s.name), ["Flagged Searches", "Run Summary", "Agencies"]);
  const back = [];
  await wb.read(wb.sheets[0], (r) => back.push(r));
  assert.deepEqual(back[0], res.headers);
  // Trailing empty cells are written as <c/> so rows come back full width.
  assert.deepEqual(back.slice(1), rows.map((r) => res.headers.map((_, i) => r[i] ?? "")));

  const csv = await buildCsv(res.headers, rows).text();
  const parsed = parseCsv(csv.replace(/^\uFEFF/, ""));
  assert.deepEqual(parsed, [res.headers, ...rows]);
});

test("redaction masks plates, numbers, prompts and officer names", async () => {
  const { makeRedactor } = await import("../web/engine/export.js");
  const headers = ["Source_File", "Flag_Category", "Name", "License Plate", "Reason", "Text Prompt", "Case #"];
  const row = ["a.csv", "x", "Ofc Smith", "ABC 123", "J Doe DOB 01/02/1990 plate abc123 ssn 123-45-6789 ph (612) 555-0101 DL A1234567890", "red truck", "25-0101"];
  const all = makeRedactor(headers, { plates: true, numbers: true, prompts: true, officers: true })(row);
  assert.equal(all[2], "[removed]");
  assert.equal(all[3], "[plate]");
  assert.equal(all[4], "J Doe DOB [date] plate [plate] ssn [id] ph [phone] DL [number]");
  assert.equal(all[5], "[removed]");
  assert.equal(all[6], "25-0101", "case numbers are kept");
  const none = makeRedactor(headers, {})(row);
  assert.deepEqual(none, row);
});

test("categories turned off before a scan are never flagged", async () => {
  const { ALL_LABELS } = await import("../web/engine/classify.js");
  const off = ["No-Purpose - Keyboard Mashing / Gibberish", "Immigration - ICE"];
  const c = new Coordinator({ runner: inlineRunner({ capacity: 2 }), enabled: ALL_LABELS.filter((l) => !off.includes(l)) });
  await c.addInputs([{ blob: await openAsBlob(join(dir, "plain/audit_crlf.csv")), path: "audit_crlf.csv" }]);
  const res = await c.run();
  const all = await scan(["plain/audit_crlf.csv"]);
  assert.ok(all.categoryCounts[off[0]] > 0 && all.categoryCounts[off[1]] > 0, "fixture should hit both categories");
  for (const l of off) assert.equal(res.categoryCounts[l], undefined, `${l} still counted`);
  for (const r of res.rows()) for (const l of off) assert.ok(!r[1].split(" | ").includes(l));
  assert.ok(res.stats.flaggedRows < all.stats.flaggedRows);
});

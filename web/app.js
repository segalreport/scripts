// The page: adding files, the live scan dashboard, results, downloads and
// sharing. All scanning happens in web/engine (shared with the tests) and
// runs in Web Workers; nothing here sends data anywhere except the explicit
// "Send to FinePrint" form in app/share.js.

import { Coordinator } from "./engine/coordinator.js";
import { formatFromName } from "./engine/jobs.js";
import { RULES_VERSION } from "./engine/classify.js";
import { buildWorkbook, buildCsv, makeRedactor, REDACTION_OPTIONS } from "./engine/export.js";
import { summaryTabs, summaryJson, agencyTable, fmt, humanBytes, humanSecs } from "./engine/report.js";
import { createRunner } from "./app/pool.js";
import { groupCounts, esc, categoryDocsHtml } from "./app/categories.js";
import { makeSample } from "./app/sample.js";
import { saveBlob } from "./app/save.js";
import { initShare } from "./app/share.js";
import { CONFIG } from "./config.js";

{
  const $ = (id) => document.getElementById(id);
  const PAGE = 50;
  const NO_AGENCY = "\u0000none";
  const KIND = { csv: "CSV", csvgz: "CSV", xlsx: "Excel", zip: "Zip", xls: "Old Excel" };
  let hay = null; // lowercase text of each row, built on first search
  const state = {
    inputs: [],
    coord: null,
    results: null,
    rows: [],
    filtered: [],
    page: 0,
    agencies: [],
    meta: null,
    feedHidden: false,
    shareReady: false,
  };

  // ------------------------------------------------------------ static bits
  $("cat-docs").innerHTML = categoryDocsHtml();
  $("rules-version").textContent = RULES_VERSION;
  $("source-link").href = CONFIG.sourceUrl;
  const missBody =
    "Reason text, exactly as logged (remove names and plates):\n\n\n" +
    "What it should be flagged as, or why the flag is wrong:\n\n\n" +
    "Type of agency that ran the search:\n\n\n" +
    `Rules version: ${RULES_VERSION}`;
  $("miss-link").href = `${CONFIG.issuesUrl}?title=${encodeURIComponent("Scanner missed or mis-flagged a search")}&body=${encodeURIComponent(missBody)}`;
  $("dl-redact").insertAdjacentHTML(
    "beforeend",
    Object.entries(REDACTION_OPTIONS)
      .map(([k, text]) => `<label class="check"><input type="checkbox" id="rd-${k}"> ${esc(text)}</label>`)
      .join("")
  );

  $("copy-template").addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText($("template").textContent);
      toast("Request template copied");
    } catch {
      const r = document.createRange();
      r.selectNodeContents($("template"));
      getSelection().removeAllRanges();
      getSelection().addRange(r);
      toast("Select all is done; press Ctrl+C or Cmd+C to copy");
    }
  });

  let toastTimer;
  function toast(text) {
    const t = $("toast");
    t.textContent = text;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.hidden = true), 3500);
  }

  // Phone-width tables: label each cell with its column name.
  new MutationObserver(() => {
    for (const c of document.querySelectorAll(".stack td:not([data-l])")) {
      let i = 0;
      let p = c;
      while ((p = p.previousElementSibling)) i += p.colSpan;
      c.dataset.l = c.closest("table").rows[0].cells[i]?.textContent || "";
    }
  }).observe(document, { childList: true, subtree: true });

  // ------------------------------------------------------------ adding files
  function kindOf(path) {
    return KIND[formatFromName(path.split("/").pop())] || null;
  }

  function addFiles(list) {
    for (const f of list) {
      if (state.inputs.some((i) => i.path === f.path && i.blob.size === f.blob.size)) continue;
      state.inputs.push(f);
    }
    renderQueue();
  }

  function renderQueue() {
    const usable = state.inputs.filter((f) => kindOf(f.path));
    const skipped = state.inputs.filter((f) => !kindOf(f.path) && !f.path.split("/").pop().startsWith("."));
    const bytes = usable.reduce((n, f) => n + f.blob.size, 0);
    $("queue").hidden = state.inputs.length === 0;
    $("queue-title").textContent = `${usable.length} ${usable.length === 1 ? "file" : "files"}, ${humanBytes(bytes)}`;
    const shown = usable.slice(0, 300);
    $("queue-list").innerHTML =
      shown
        .map(
          (f) =>
            `<li><span class="kind">${kindOf(f.path)}</span><span class="name">${esc(f.path)}</span><span class="size">${humanBytes(f.blob.size)}</span>` +
            `<button type="button" aria-label="Remove ${esc(f.path)}" data-path="${esc(f.path)}">×</button></li>`
        )
        .join("") + (usable.length > shown.length ? `<li><span></span><span class="note">and ${fmt(usable.length - shown.length)} more</span></li>` : "");
    const notes = [];
    if (skipped.length) {
      const names = skipped.slice(0, 4).map((f) => f.path.split("/").pop()).join(", ");
      notes.push(`${fmt(skipped.length)} other ${skipped.length === 1 ? "file isn't" : "files aren't"} CSV, Excel or zip and will be skipped (${names}${skipped.length > 4 ? ", ..." : ""}).`);
    }
    if (usable.some((f) => f.path.toLowerCase().endsWith(".zip"))) notes.push("Zips are opened in place; every CSV and Excel file inside is scanned, including zips inside zips.");
    $("queue-note").textContent = notes.join(" ");
    $("start").textContent = `Scan ${usable.length} ${usable.length === 1 ? "file" : "files"}`;
    $("start").disabled = usable.length === 0;
  }

  $("queue-list").addEventListener("click", (e) => {
    const b = e.target.closest("button[data-path]");
    if (!b) return;
    state.inputs = state.inputs.filter((f) => f.path !== b.dataset.path);
    renderQueue();
  });
  $("clear").addEventListener("click", () => {
    state.inputs = [];
    renderQueue();
  });

  function fromInput(input) {
    addFiles([...input.files].map((f) => ({ blob: f, path: f.webkitRelativePath || f.name })));
    input.value = "";
  }
  $("pick-files").addEventListener("change", (e) => fromInput(e.target));
  $("pick-folder").addEventListener("change", (e) => fromInput(e.target));
  $("sample").addEventListener("click", () => {
    addFiles([{ blob: makeSample(), path: "SAMPLE made-up flock audit.csv" }]);
    toast("Added a made-up sample export (150,000 searches)");
  });

  async function filesFromDrop(dt) {
    const out = [];
    const entries = [];
    for (const item of dt.items) {
      if (item.kind !== "file") continue;
      const entry = item.webkitGetAsEntry?.();
      if (entry) entries.push(entry);
      else {
        const f = item.getAsFile();
        if (f) out.push({ blob: f, path: f.name });
      }
    }
    async function walk(entry, prefix) {
      if (entry.isFile) {
        const file = await new Promise((res, rej) => entry.file(res, rej));
        out.push({ blob: file, path: prefix + file.name });
      } else if (entry.isDirectory) {
        const reader = entry.createReader();
        for (;;) {
          const batch = await new Promise((res, rej) => reader.readEntries(res, rej));
          if (!batch.length) break;
          for (const e of batch) await walk(e, `${prefix}${entry.name}/`);
        }
      }
    }
    for (const e of entries) await walk(e, "");
    return out;
  }

  const drop = $("drop");
  let dragDepth = 0;
  document.addEventListener("dragenter", (e) => {
    if (!$("intake").hidden && e.dataTransfer?.types?.includes("Files")) {
      dragDepth++;
      drop.classList.add("over");
    }
  });
  document.addEventListener("dragleave", () => {
    if (--dragDepth <= 0) { dragDepth = 0; drop.classList.remove("over"); }
  });
  document.addEventListener("dragover", (e) => {
    if (!$("intake").hidden && e.dataTransfer?.types?.includes("Files")) e.preventDefault();
  });
  document.addEventListener("drop", async (e) => {
    if ($("intake").hidden || !e.dataTransfer?.types?.includes("Files")) return;
    e.preventDefault();
    dragDepth = 0;
    drop.classList.remove("over");
    try {
      addFiles(await filesFromDrop(e.dataTransfer));
    } catch (err) {
      toast(`Couldn't read the dropped files: ${err.message}`);
    }
  });
  drop.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); $("pick-files").click(); }
  });

  // ------------------------------------------------------------ live scan
  let renderPending = false;
  let lastRender = 0;
  let samples = [];

  function scheduleRender() {
    if (renderPending) return;
    renderPending = true;
    const wait = Math.max(0, 250 - (performance.now() - lastRender));
    setTimeout(() => requestAnimationFrame(() => {
      renderPending = false;
      lastRender = performance.now();
      if (state.coord && !$("live").hidden) renderLive();
    }), wait);
  }

  function barsHtml(counts, { grouped = false, clickable = false, selected = "", limit = Infinity, total = 0 } = {}) {
    const groups = grouped ? groupCounts(counts) : [["", Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, limit)]];
    const max = Math.max(1, ...Object.values(counts));
    const tag = clickable ? "button" : "div";
    return groups
      .map(
        ([fam, items]) =>
          (fam ? `<div class="fam">${esc(fam)}</div>` : "") +
          items
            .map(([label, n]) => {
              const pct = total ? ` (${((n / total) * 100).toFixed(n / total < 0.1 ? 1 : 0)}%)` : "";
              const attrs = clickable ? ` type="button" data-cat="${esc(label)}" aria-pressed="${label === selected}"` : "";
              return `<${tag} class="bar"${attrs} title="${esc(label)}: ${fmt(n)} searches${pct}"><span class="lab">${esc(label)}</span><span class="track"><span class="fill" style="width:${(n / max) * 100}%"></span></span><span class="val">${fmt(n)}</span></${tag}>`;
            })
            .join("")
      )
      .join("");
  }

  function renderLive() {
    const c = state.coord;
    const now = performance.now();
    const total = Math.max(c.totalWeight, 1);
    const done = Math.min(c.bytesDone, total);
    const pct = (done / total) * 100;
    const { rows, flagged, cats } = c.totals;
    $("live-bar").style.width = `${pct.toFixed(1)}%`;
    $("live-progress").setAttribute("aria-valuenow", pct.toFixed(0));
    $("live-flagged").textContent = fmt(flagged);
    $("live-rate").textContent = `of ${fmt(rows)} searches${rows ? ` (${((flagged / rows) * 100).toFixed(2)}%)` : ""}`;
    $("live-rows").textContent = fmt(rows);

    samples.push({ t: now, bytes: done, rows });
    while (samples.length > 2 && now - samples[0].t > 6000) samples.shift();
    const first = samples[0];
    const dt = (now - first.t) / 1000;
    const elapsed = (now - c.startTime) / 1000;
    $("live-elapsed").textContent = humanSecs(elapsed);
    if (dt > 1) {
      const rps = (rows - first.rows) / dt;
      const bps = (done - first.bytes) / dt;
      $("live-speed").textContent = `${fmt(rps)}/s`;
      $("live-eta").textContent = bps > 0 ? humanSecs((total - done) / bps) : "estimating";
    }
    const running = c.jobs.filter((j) => j.status === "running");
    const finished = c.jobs.filter((j) => j.status === "done" || j.status === "error").length;
    $("live-bytes").textContent = `${humanBytes(done)} of ${humanBytes(total)} read. ${fmt(finished)} of ${fmt(c.jobs.length)} files done${running.length > 1 ? `, ${running.length} reading at once` : ""}.`;
    $("live-status").textContent = running.length ? `${running[0].phase}: ${running[0].name}` : "Finishing";
    $("live-cats").innerHTML = Object.keys(cats).length
      ? barsHtml(cats, { limit: 14 })
      : '<p class="note">Nothing flagged yet.</p>';
    $("live-feed").innerHTML = c.recent
      .slice(-8)
      .reverse()
      .map(
        (it) =>
          `<li><div class="reason">${esc(it.reason || "(blank reason)")}</div><div class="meta">${esc(it.cats.join(", "))}${it.agency ? ` · ${esc(it.agency)}` : ""}</div></li>`
      )
      .join("");
    $("live-files-sum").textContent = `Files (${fmt(finished)} of ${fmt(c.jobs.length)} done)`;
    if ($("live-files").open) {
      $("live-files-body").innerHTML = c.jobs
        .slice(0, 400)
        .map((j) => {
          const p = j.status === "done" ? 100 : j.total ? Math.min(100, (j.done / j.total) * 100) : 0;
          return `<tr><td>${esc(j.name)}</td><td>${esc(j.error ? "Error" : j.phase)}</td><td><span class="mini"><i style="width:${p.toFixed(0)}%"></i></span></td><td class="n">${fmt(j.rows)}</td><td class="n">${fmt(j.flagged)}</td></tr>`;
        })
        .join("");
    }
  }

  $("feed-toggle").addEventListener("click", () => {
    state.feedHidden = !state.feedHidden;
    $("live-feed").classList.toggle("hide", state.feedHidden);
    $("feed-toggle").textContent = state.feedHidden ? "Show text" : "Hide text";
    $("feed-toggle").setAttribute("aria-pressed", String(state.feedHidden));
  });
  $("live-files").addEventListener("toggle", () => state.coord && renderLive());

  async function startScan() {
    const inputs = state.inputs; // the coordinator skips and lists anything it can't read
    if (!inputs.length) return;
    $("intake").hidden = true;
    $("live").hidden = false;
    $("scan").classList.add("wide");
    $("cancel").disabled = false;
    samples = [];
    state.started = new Date();
    const coord = new Coordinator({ runner: createRunner(), onUpdate: scheduleRender });
    state.coord = coord;
    $("live-status").textContent = "Opening files";
    await coord.addInputs(inputs);
    renderLive();
    const results = await coord.run();
    if (!results) return; // cancelled
    state.finished = new Date();
    showResults(results);
  }
  $("start").addEventListener("click", () => {
    startScan().catch((err) => {
      toast(`The scan stopped: ${err.message}`);
      resetToIntake();
    });
  });

  $("cancel").addEventListener("click", () => {
    state.coord?.cancel();
    state.coord = null;
    resetToIntake();
    toast("Scan stopped");
  });

  function resetToIntake() {
    $("scan").hidden = false;
    $("scan").classList.remove("wide");
    $("intake").hidden = false;
    $("live").hidden = true;
    $("results").hidden = true;
    $("get").hidden = true;
    renderQueue();
  }

  $("again").addEventListener("click", () => {
    state.inputs = [];
    state.results = null;
    state.rows = [];
    resetToIntake();
    window.scrollTo({ top: 0 });
  });

  addEventListener("beforeunload", (e) => {
    if (state.coord || state.results) e.preventDefault();
  });

  // ------------------------------------------------------------ results
  function col(name) {
    return state.results.headers.indexOf(name);
  }

  function monthYear(ms) {
    return new Date(ms).toLocaleDateString("en-US", { month: "short", year: "numeric", timeZone: "UTC" });
  }

  function showResults(res) {
    state.results = res;
    state.coord = null;
    state.rows = [...res.rows()];
    hay = null;
    state.agencies = agencyTable(res);
    state.meta = {
      started: state.started,
      finished: state.finished,
      rulesVersion: RULES_VERSION,
      appName: CONFIG.appName,
      agencies: state.agencies,
    };
    $("scan").hidden = true;
    $("results").hidden = false;
    $("get").hidden = false;

    const st = res.stats;
    const rate = st.rowsReviewed ? (st.flaggedRows / st.rowsReviewed) * 100 : 0;
    const flaggedAgencies = state.agencies.filter((a) => a.flagged > 0);
    const topCat = Object.entries(res.categoryCounts).sort((a, b) => b[1] - a[1])[0];
    if (st.flaggedRows) {
      $("finding").textContent = `${fmt(st.flaggedRows)} of ${fmt(st.rowsReviewed)} searches flagged`;
      $("finding-sub").textContent =
        `That is ${rate.toFixed(rate < 1 ? 2 : 1)}% of the searches in these files. ` +
        `${fmt(flaggedAgencies.length)} of ${fmt(state.agencies.length)} agencies ran at least one flagged search. ` +
        `The largest category is ${topCat[0]}, with ${fmt(topCat[1])}.`;
    } else if (st.rowsReviewed) {
      $("finding").textContent = "No searches matched a category";
      $("finding-sub").textContent = `The scanner read ${fmt(st.rowsReviewed)} searches and none matched. That is the good outcome, but a keyword scan only knows the words it was taught; see the limits below.`;
    } else {
      $("finding").textContent = "No searches were read";
      $("finding-sub").textContent = "None of the files had a Reason column the scanner could read. Open \"Files, warnings and notes\" below to see why each one was skipped.";
    }

    const dated = res.timeRange ? `${monthYear(res.timeRange[0])} to ${monthYear(res.timeRange[1])}` : "Not in the files";
    const tiles = [
      ["key", fmt(st.flaggedRows), `flagged searches (${rate.toFixed(2)}%)`],
      ["", fmt(st.rowsReviewed), "searches reviewed"],
      ["", `${fmt(flaggedAgencies.length)} of ${fmt(state.agencies.length)}`, "agencies with flagged searches"],
      ["", dated, "searches dated"],
      ["", fmt(st.filesOk), `files and sheets read in ${humanSecs(res.runtimeMs / 1000)}${st.filesSkipped ? `, ${fmt(st.filesSkipped)} skipped` : ""}`],
    ];
    $("tiles").innerHTML = tiles.map(([cls, v, k]) => `<div class="tile ${cls}"><div class="v">${esc(v)}</div><div class="k">${esc(k)}</div></div>`).join("");

    renderCatBars();
    renderAgencies(false);
    fillFilters();
    applyFilters();
    renderFiles();
    if (!state.shareReady) {
      state.shareReady = true;
      initShare({ prepareFiles, summaryFacts }).catch(() => {});
    }
    window.scrollTo({ top: 0 });
    $("finding").focus({ preventScroll: true });
  }

  function renderCatBars() {
    const counts = state.results.categoryCounts;
    $("cat-bars").innerHTML = Object.keys(counts).length
      ? barsHtml(counts, { grouped: true, clickable: true, selected: $("f-cat").value, total: state.results.stats.flaggedRows })
      : '<p class="note">No categories matched.</p>';
  }
  $("cat-bars").addEventListener("click", (e) => {
    const b = e.target.closest("[data-cat]");
    if (!b) return;
    $("f-cat").value = $("f-cat").value === b.dataset.cat ? "" : b.dataset.cat;
    applyFilters();
    renderCatBars();
    $("rows-title").scrollIntoView({ behavior: "smooth" });
  });

  function renderAgencies(all) {
    const list = state.agencies.filter((a) => a.flagged > 0);
    const shown = all ? list : list.slice(0, 12);
    $("agency-more").hidden = all || list.length <= 12;
    $("agency-more").textContent = `Show all ${fmt(list.length)} agencies`;
    $("agency-table").innerHTML = list.length
      ? "<thead><tr><th>Agency</th><th class=\"n\">Searches</th><th class=\"n\">Flagged</th><th class=\"n\">Rate</th></tr></thead><tbody>" +
        shown
          .map(
            (a) =>
              `<tr><td><button type="button" class="link" data-agency="${esc(a.agency)}">${esc(a.agency)}</button><div class="note">${esc(a.cats[0] ? a.cats[0][0] : "")}</div></td>` +
              `<td class="n">${fmt(a.rows)}</td><td class="n">${fmt(a.flagged)}</td><td class="n">${(a.rate * 100).toFixed(a.rate < 0.1 ? 2 : 1)}%</td></tr>`
          )
          .join("") +
        "</tbody>"
      : '<tbody><tr><td class="note">No agency ran a flagged search.</td></tr></tbody>';
  }
  $("agency-more").addEventListener("click", () => renderAgencies(true));
  $("agency-table").addEventListener("click", (e) => {
    const b = e.target.closest("[data-agency]");
    if (!b) return;
    const name = b.dataset.agency === "(no agency listed)" ? NO_AGENCY : b.dataset.agency;
    $("f-agency").value = name;
    applyFilters();
    $("rows-title").scrollIntoView({ behavior: "smooth" });
  });

  function fillFilters() {
    const counts = state.results.categoryCounts;
    $("f-cat").innerHTML =
      `<option value="">All categories</option>` +
      groupCounts(counts)
        .map(([fam, items]) => `<optgroup label="${esc(fam)}">${items.map(([l, n]) => `<option value="${esc(l)}">${esc(l)} (${fmt(n)})</option>`).join("")}</optgroup>`)
        .join("");
    $("f-agency").innerHTML =
      `<option value="">All agencies</option>` +
      state.agencies
        .filter((a) => a.flagged > 0)
        .map((a) => `<option value="${esc(a.agency === "(no agency listed)" ? NO_AGENCY : a.agency)}">${esc(a.agency)} (${fmt(a.flagged)})</option>`)
        .join("");
    $("f-q").value = "";
  }

  function applyFilters() {
    const cat = $("f-cat").value;
    const agency = $("f-agency").value === NO_AGENCY ? "" : $("f-agency").value;
    const q = $("f-q").value.trim().toLowerCase();
    const org = col("Org Name");
    const agencyFiltered = $("f-agency").selectedIndex > 0;
    if (q && !hay) hay = state.rows.map((r) => r.slice(2).join("\u0001").toLowerCase());
    const needle = ` | ${cat} | `;
    const out = [];
    for (let i = 0; i < state.rows.length; i++) {
      const r = state.rows[i];
      if (cat && !` | ${r[1]} | `.includes(needle)) continue;
      if (agencyFiltered && (org === -1 ? "" : (r[org] || "").trim()) !== agency) continue;
      if (q && !hay[i].includes(q)) continue;
      out.push(r);
    }
    state.filtered = out;
    state.page = 0;
    const any = cat || agencyFiltered || q;
    $("f-count").textContent = any
      ? `${fmt(out.length)} of ${fmt(state.rows.length)} flagged searches match.`
      : `${fmt(out.length)} flagged searches. Select a row to see every column.`;
    $("dl-filtered").disabled = !any;
    if (!any) $("dl-all").checked = true;
    renderRows();
  }
  for (const id of ["f-cat", "f-agency"]) $(id).addEventListener("change", () => { applyFilters(); renderCatBars(); });
  let qTimer;
  $("f-q").addEventListener("input", () => { clearTimeout(qTimer); qTimer = setTimeout(applyFilters, 200); });

  function renderRows() {
    const idx = { org: col("Org Name"), reason: col("Reason"), time: col("Search Time"), file: 0 };
    const pages = Math.max(1, Math.ceil(state.filtered.length / PAGE));
    const start = state.page * PAGE;
    const slice = state.filtered.slice(start, start + PAGE);
    $("rows").innerHTML =
      "<thead><tr><th>Categories</th><th>Agency</th><th>Reason</th><th>Searched</th><th>File</th></tr></thead><tbody>" +
      slice
        .map((r, i) => {
          const chips = r[1].split(" | ").map((c) => `<span class="chip">${esc(c)}</span>`).join("");
          const cell = (k) => (idx[k] === -1 ? "" : esc(r[idx[k]] || ""));
          return `<tr class="main" data-i="${start + i}" tabindex="0" aria-expanded="false"><td>${chips}</td><td>${cell("org")}</td><td class="reason">${cell("reason")}</td><td>${cell("time")}</td><td>${esc(r[0])}</td></tr>`;
        })
        .join("") +
      "</tbody>";
    $("page-info").textContent = `Page ${fmt(state.page + 1)} of ${fmt(pages)}`;
    $("prev").disabled = state.page === 0;
    $("next").disabled = state.page >= pages - 1;
  }

  function toggleDetail(tr) {
    const next = tr.nextElementSibling;
    if (next?.classList.contains("detail")) {
      next.remove();
      tr.setAttribute("aria-expanded", "false");
      return;
    }
    const r = state.filtered[+tr.dataset.i];
    const h = state.results.headers;
    const d = document.createElement("tr");
    d.className = "detail";
    d.innerHTML = `<td colspan="5"><dl>${h.map((name, i) => (r[i] ? `<dt>${esc(name)}</dt><dd>${esc(r[i])}</dd>` : "")).join("")}</dl></td>`;
    tr.after(d);
    tr.setAttribute("aria-expanded", "true");
  }
  $("rows").addEventListener("click", (e) => {
    const tr = e.target.closest("tr.main");
    if (tr) toggleDetail(tr);
  });
  $("rows").addEventListener("keydown", (e) => {
    const tr = e.target.closest("tr.main");
    if (tr && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); toggleDetail(tr); }
  });
  $("prev").addEventListener("click", () => { state.page--; renderRows(); $("rows-title").scrollIntoView(); });
  $("next").addEventListener("click", () => { state.page++; renderRows(); $("rows-title").scrollIntoView(); });

  function renderFiles() {
    const res = state.results;
    const list = (title, items) =>
      items.length ? `<h4>${esc(title)} (${fmt(items.length)})</h4><ul>${items.slice(0, 100).map((t) => `<li>${esc(t)}</li>`).join("")}${items.length > 100 ? `<li>and ${fmt(items.length - 100)} more</li>` : ""}</ul>` : "";
    $("messages").innerHTML =
      list("Errors", res.errors.map(([f, m]) => `${f}: ${m}`)) +
      list("Warnings", res.warnings) +
      list("Notes", res.notes) +
      list("Not scanned (not CSV, Excel or zip)", res.ignored);
    $("files-body").innerHTML = res.perSource
      .map((s) => `<tr><td>${esc(s.name)}</td><td class="n">${fmt(s.rows)}</td><td class="n">${fmt(s.flagged)}</td><td>${esc(s.status === "error" ? `error: ${s.error}` : s.status)}</td></tr>`)
      .join("");
    const issues = res.errors.length + res.warnings.length;
    $("file-sum").textContent = `Files, warnings and notes (${fmt(res.perSource.length)} files and sheets${issues ? `, ${fmt(issues)} to look at` : ""})`;
    if (res.errors.length) $("file-details").open = true;
  }

  // ------------------------------------------------------------ downloads
  function redactOpts() {
    const o = {};
    for (const k of Object.keys(REDACTION_OPTIONS)) o[k] = $(`rd-${k}`).checked;
    return o;
  }

  function downloadRows() {
    const rows = document.getElementById("dl-filtered").checked ? state.filtered : state.rows;
    const opts = redactOpts();
    const redacted = Object.values(opts).some(Boolean);
    return { rows: redacted ? rows.map(makeRedactor(state.results.headers, opts)) : rows, redacted, filtered: rows !== state.rows };
  }

  function baseName({ redacted, filtered }) {
    const d = state.finished || new Date();
    const date = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    return `flock-audit-flags-${date}${filtered ? "-filtered" : ""}${redacted ? "-redacted" : ""}`;
  }

  async function download(kind) {
    const status = $("dl-status");
    const buttons = ["dl-xlsx", "dl-csv", "dl-json"].map($);
    buttons.forEach((b) => (b.disabled = true));
    status.className = "note";
    try {
      let blob;
      let name;
      if (kind === "json") {
        blob = new Blob([JSON.stringify(summaryJson(state.results, state.meta), null, 2)], { type: "application/json" });
        name = `${baseName({})}-summary.json`;
      } else {
        const d = downloadRows();
        name = `${baseName(d)}.${kind}`;
        if (kind === "csv") blob = buildCsv(state.results.headers, d.rows);
        else {
          status.textContent = "Building the workbook";
          blob = await buildWorkbook({
            headers: state.results.headers,
            rows: d.rows,
            tabs: summaryTabs(state.results, state.meta),
            onProgress: (n) => { status.textContent = `Building the workbook: ${fmt(n)} of ${fmt(d.rows.length)} rows`; },
          });
        }
      }
      status.textContent = "Saving";
      await saveBlob(blob, name);
      status.textContent = `Saved ${name} (${humanBytes(blob.size)}).`;
    } catch (err) {
      status.className = "note status-bad";
      status.textContent = err?.code === "declined" ? "Download cancelled." : `Couldn't save the file: ${err?.message || err}`;
    } finally {
      buttons.forEach((b) => (b.disabled = false));
    }
  }
  $("dl-xlsx").addEventListener("click", () => download("xlsx"));
  $("dl-csv").addEventListener("click", () => download("csv"));
  $("dl-json").addEventListener("click", () => download("json"));

  // ------------------------------------------------------------ sharing
  async function prepareFiles(level) {
    const summary = { ...summaryJson(state.results, state.meta), sharedLevel: level };
    const files = [{ name: "summary.json", blob: new Blob([JSON.stringify(summary, null, 2)], { type: "application/json" }) }];
    if (level === "redacted" || level === "full") {
      const rows =
        level === "redacted"
          ? state.rows.map(makeRedactor(state.results.headers, { plates: true, numbers: true, prompts: true, officers: false }))
          : state.rows;
      files.push({ name: level === "redacted" ? "flagged-redacted.csv" : "flagged.csv", blob: buildCsv(state.results.headers, rows) });
    }
    return files;
  }

  function summaryFacts() {
    const r = state.results;
    return {
      rowsReviewed: r.stats.rowsReviewed,
      flaggedRows: r.stats.flaggedRows,
      files: r.stats.filesOk,
      agencies: state.agencies.length,
      searchesDated: r.timeRange ? r.timeRange.map((t) => new Date(t).toISOString().slice(0, 10)) : null,
      topCategories: Object.entries(r.categoryCounts).sort((a, b) => b[1] - a[1]).slice(0, 5),
      rulesVersion: RULES_VERSION,
    };
  }

  // Markdown export of the visible table (claude.ai previews).
  addEventListener("claude:export", (e) => {
    if (!state.results) return;
    const h = state.results.headers;
    const pick = (r, name) => { const i = h.indexOf(name); return i === -1 ? "" : r[i] || ""; };
    e.detail?.setRows?.("#rows", state.filtered.map((r) => ({ Categories: r[1], Agency: pick(r, "Org Name"), Reason: pick(r, "Reason"), Searched: pick(r, "Search Time"), File: r[0] })));
  });

  renderQueue();
}

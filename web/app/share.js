// "Send to FinePrint": discovers the share backend, shows the form, and
// uploads the chosen files in parts with retries. The backend is
// worker/src/index.js (Cloudflare Worker + R2). Nothing here runs, and no
// third-party script loads, unless the backend says sharing is on.

import { CONFIG } from "../config.js";

const $ = (id) => document.getElementById(id);

async function api(path, init) {
  const res = await fetch(CONFIG.shareApi + path, init);
  let body = null;
  try { body = await res.json(); } catch { /* not JSON */ }
  if (!res.ok) throw new Error(body?.error || `The server answered ${res.status}`);
  return body;
}

async function gzip(blob) {
  return new Response(blob.stream().pipeThrough(new CompressionStream("gzip"))).blob();
}

let turnstileReady = null;
function loadTurnstile() {
  if (turnstileReady) return turnstileReady;
  turnstileReady = new Promise((resolve, reject) => {
    const s = document.createElement("script");
    s.src = "https://challenges.cloudflare.com/turnstile/v0/api.js?render=explicit";
    s.async = true;
    s.onload = () => resolve(window.turnstile);
    s.onerror = () => reject(new Error("Couldn't load the spam check. Check your connection and try again."));
    document.head.append(s);
  });
  return turnstileReady;
}

/**
 * prepareFiles(level) -> Promise<[{ name, blob }]> builds what gets sent
 * for "summary", "redacted" or "full". summaryFacts() -> small object of
 * totals stored with the submission so it can be triaged without opening files.
 */
export async function initShare({ prepareFiles, summaryFacts }) {
  const off = $("share-off");
  const on = $("share-on");
  let status = null;
  try {
    status = await api("/status");
  } catch {
    status = null;
  }
  if (!status?.enabled) {
    on.hidden = true;
    off.hidden = false;
    off.textContent =
      "Sharing isn't switched on for this copy of the scanner. You can still download the results and email them to FinePrint.";
    return;
  }

  let token = "";
  let widget = null;
  async function renderTurnstile() {
    if (!status.turnstileSiteKey) return;
    const ts = await loadTurnstile();
    if (widget !== null) { ts.reset(widget); token = ""; return; }
    widget = ts.render("#turnstile", {
      sitekey: status.turnstileSiteKey,
      callback: (t) => { token = t; },
      "expired-callback": () => { token = ""; },
    });
  }
  // Load the check only when the form comes into view.
  new IntersectionObserver((entries, obs) => {
    if (entries.some((e) => e.isIntersecting)) {
      obs.disconnect();
      renderTurnstile().catch((e) => { $("share-status").textContent = e.message; });
    }
  }).observe($("share-form"));

  $("share-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const msg = $("share-status");
    msg.className = "note";
    const source = $("share-source").value.trim();
    if (!source) { msg.textContent = "Add the agency or city these records came from."; $("share-source").focus(); return; }
    if (!$("share-consent").checked) { msg.textContent = "Please confirm you're allowed to share these records."; $("share-consent").focus(); return; }
    if (status.turnstileSiteKey && !token) { msg.textContent = "Please complete the spam check above."; return; }

    const level = document.querySelector('input[name="share-level"]:checked').value;
    const send = $("share-send");
    const bar = $("share-bar");
    send.disabled = true;
    $("share-progress").hidden = false;
    bar.style.width = "0%";
    try {
      msg.textContent = "Preparing files...";
      const raw = await prepareFiles(level);
      const files = [];
      for (const f of raw) {
        const blob = f.name.endsWith(".json") ? f.blob : await gzip(f.blob);
        files.push({ name: f.name.endsWith(".json") ? f.name : f.name + ".gz", blob });
      }
      const totalBytes = files.reduce((n, f) => n + f.blob.size, 0);
      if (status.maxFileBytes && files.some((f) => f.blob.size > status.maxFileBytes)) {
        throw new Error("These results are too large to send from the page. Download them and contact FinePrint instead.");
      }

      const started = await api("/start", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({
          level,
          source,
          how: $("share-how").value.trim(),
          name: $("share-name").value.trim(),
          email: $("share-email").value.trim(),
          notes: $("share-notes").value.trim(),
          consent: true,
          turnstileToken: token,
          facts: summaryFacts(),
          files: files.map((f) => ({ name: f.name, size: f.blob.size })),
        }),
      });
      token = "";

      let sent = 0;
      const done = [];
      for (const up of started.uploads) {
        const file = files.find((f) => f.name === up.name);
        const parts = [];
        const size = started.partSize;
        for (let i = 0, n = 1; i < Math.max(file.blob.size, 1); i += size, n++) {
          const chunk = file.blob.slice(i, i + size);
          msg.textContent = `Sending ${file.name} (${Math.round((sent / totalBytes) * 100)}%)`;
          let attempt = 0;
          for (;;) {
            try {
              const qs = new URLSearchParams({ id: started.id, key: up.key, uploadId: up.uploadId, part: String(n) });
              const r = await api(`/part?${qs}`, { method: "PUT", headers: { "x-share-ticket": started.ticket }, body: chunk });
              parts.push({ partNumber: n, etag: r.etag });
              break;
            } catch (err) {
              if (++attempt >= 4) throw err;
              await new Promise((r) => setTimeout(r, 1000 * 2 ** attempt));
            }
          }
          sent += chunk.size;
          bar.style.width = `${Math.round((sent / totalBytes) * 100)}%`;
        }
        done.push({ key: up.key, uploadId: up.uploadId, parts });
      }
      const fin = await api("/complete", {
        method: "POST",
        headers: { "content-type": "application/json", "x-share-ticket": started.ticket },
        body: JSON.stringify({ id: started.id, uploads: done }),
      });
      bar.style.width = "100%";
      msg.className = "note status-ok";
      msg.textContent = `Sent. Thank you. Your reference is ${fin.reference}; mention it if you write to FinePrint about these records.`;
    } catch (err) {
      msg.className = "note status-bad";
      msg.textContent = `Not sent: ${err.message}`;
      renderTurnstile().catch(() => {});
    } finally {
      send.disabled = false;
    }
  });
}

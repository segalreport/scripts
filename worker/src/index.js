// Cloudflare Worker for the Flock audit log scanner.
//
// Serves the static site in ../web (Workers static assets) and a small API
// for the "Send to FinePrint" form:
//
//   GET  /api/share/status    is sharing on? (+ public Turnstile site key)
//   POST /api/share/start     check the form + Turnstile, open R2 multipart uploads
//   PUT  /api/share/part      one part of one file (<= PART_SIZE bytes)
//   POST /api/share/complete  finish the uploads, write manifest.json, notify
//   GET  /api/admin/file      download a submitted file via a signed link
//   GET  /api/admin/list      recent submissions (Authorization: Bearer ADMIN_TOKEN)
//
// Files land in the private R2 bucket bound as SUBMISSIONS, under
// submissions/<reference>/. Nothing is public. See docs/WEB_SETUP.md.

const PART_SIZE = 8 * 1024 * 1024;
const ALLOWED_FILES = new Set(["summary.json", "flagged-redacted.csv.gz", "flagged.csv.gz"]);
const LEVELS = new Set(["summary", "redacted", "full"]);
const LINK_DAYS = 30;

const json = (body, status = 200, headers = {}) =>
  new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json; charset=utf-8", "cache-control": "no-store", ...headers },
  });
const fail = (status, error) => json({ error }, status);

function enabled(env) {
  return env.SHARE_ENABLED === "true" && !!env.SUBMISSIONS && !!env.TICKET_SECRET;
}

// ---------------------------------------------------------------- signing --

const enc = new TextEncoder();
async function hmac(secret, message) {
  const key = await crypto.subtle.importKey("raw", enc.encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  const sig = await crypto.subtle.sign("HMAC", key, enc.encode(message));
  return [...new Uint8Array(sig)].map((b) => b.toString(16).padStart(2, "0")).join("");
}
function sameText(a, b) {
  if (typeof a !== "string" || typeof b !== "string" || a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
const ticketFor = (env, id) => hmac(env.TICKET_SECRET, `ticket:${id}`);
async function checkTicket(env, id, ticket) {
  return /^FP-\d{8}-[A-Z0-9]{6}$/.test(id || "") && sameText(ticket, await ticketFor(env, id));
}
async function signedLink(env, origin, key) {
  const exp = Math.floor(Date.now() / 1000) + LINK_DAYS * 86400;
  const sig = await hmac(env.TICKET_SECRET, `file:${key}:${exp}`);
  return `${origin}/api/admin/file?${new URLSearchParams({ key, exp: String(exp), sig })}`;
}

function newReference() {
  const d = new Date();
  const day = `${d.getUTCFullYear()}${String(d.getUTCMonth() + 1).padStart(2, "0")}${String(d.getUTCDate()).padStart(2, "0")}`;
  const alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const rand = crypto.getRandomValues(new Uint8Array(6));
  return `FP-${day}-${[...rand].map((b) => alphabet[b % alphabet.length]).join("")}`;
}

const clip = (v, n) => (typeof v === "string" ? v.trim().slice(0, n) : "");
const smallObject = (v, maxChars) => {
  if (!v || typeof v !== "object") return {};
  const text = JSON.stringify(v);
  return text.length <= maxChars ? JSON.parse(text) : {};
};

// ---------------------------------------------------------------- handlers --

async function verifyTurnstile(env, token, ip) {
  if (!env.TURNSTILE_SECRET) return true; // not configured: rely on the other limits
  if (!token) return false;
  const form = new FormData();
  form.append("secret", env.TURNSTILE_SECRET);
  form.append("response", token);
  if (ip) form.append("remoteip", ip);
  const res = await fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify", { method: "POST", body: form });
  const out = await res.json().catch(() => ({}));
  return out.success === true;
}

async function start(request, env) {
  const maxBytes = Number(env.MAX_FILE_BYTES || 2 * 1024 ** 3);
  let body;
  try {
    body = await request.json();
  } catch {
    return fail(400, "Bad request");
  }
  if (!LEVELS.has(body.level)) return fail(400, "Unknown share level");
  if (body.consent !== true) return fail(400, "Consent is required");
  const source = clip(body.source, 300);
  if (!source) return fail(400, "Say which agency or city the records are from");
  const files = Array.isArray(body.files) ? body.files : [];
  if (!files.length || files.length > 3) return fail(400, "Unexpected files");
  for (const f of files) {
    if (!ALLOWED_FILES.has(f.name) || !(f.size >= 0 && f.size <= maxBytes)) return fail(400, `File not accepted: ${String(f.name).slice(0, 60)}`);
  }
  if (!(await verifyTurnstile(env, body.turnstileToken, request.headers.get("cf-connecting-ip")))) {
    return fail(403, "The spam check failed. Please try it again.");
  }

  const id = newReference();
  const uploads = [];
  for (const f of files) {
    const key = `submissions/${id}/${f.name}`;
    const type = f.name.endsWith(".json") ? "application/json" : "application/gzip";
    const mpu = await env.SUBMISSIONS.createMultipartUpload(key, { httpMetadata: { contentType: type } });
    uploads.push({ name: f.name, key, uploadId: mpu.uploadId, size: f.size });
  }
  const pending = {
    reference: id,
    status: "uploading",
    startedAt: new Date().toISOString(),
    level: body.level,
    source,
    how: clip(body.how, 500),
    name: clip(body.name, 200),
    email: clip(body.email, 200),
    notes: clip(body.notes, 5000),
    facts: smallObject(body.facts, 20000),
    files: uploads.map(({ name, key, size }) => ({ name, key, size })),
    country: request.cf?.country || null,
    userAgent: clip(request.headers.get("user-agent"), 300),
  };
  await env.SUBMISSIONS.put(`submissions/${id}/pending.json`, JSON.stringify(pending, null, 2), { httpMetadata: { contentType: "application/json" } });
  return json({ id, ticket: await ticketFor(env, id), partSize: PART_SIZE, uploads: uploads.map(({ name, key, uploadId }) => ({ name, key, uploadId })) });
}

async function part(request, env, url) {
  const id = url.searchParams.get("id");
  const key = url.searchParams.get("key") || "";
  const uploadId = url.searchParams.get("uploadId") || "";
  const n = Number(url.searchParams.get("part"));
  if (!(await checkTicket(env, id, request.headers.get("x-share-ticket")))) return fail(403, "Not allowed");
  if (!key.startsWith(`submissions/${id}/`) || !ALLOWED_FILES.has(key.split("/").pop())) return fail(400, "Bad key");
  if (!Number.isInteger(n) || n < 1 || n > 10000) return fail(400, "Bad part number");
  const len = Number(request.headers.get("content-length"));
  if (!(len >= 0 && len <= PART_SIZE)) return fail(413, "Part too large");
  const data = await request.arrayBuffer();
  if (data.byteLength > PART_SIZE) return fail(413, "Part too large");
  const mpu = env.SUBMISSIONS.resumeMultipartUpload(key, uploadId);
  const uploaded = await mpu.uploadPart(n, data);
  return json({ etag: uploaded.etag });
}

async function complete(request, env, ctx, url) {
  let body;
  try {
    body = await request.json();
  } catch {
    return fail(400, "Bad request");
  }
  const id = body.id;
  if (!(await checkTicket(env, id, request.headers.get("x-share-ticket")))) return fail(403, "Not allowed");
  const pendingObj = await env.SUBMISSIONS.get(`submissions/${id}/pending.json`);
  if (!pendingObj) return fail(404, "Unknown or finished submission");
  const manifest = await pendingObj.json();

  for (const up of body.uploads || []) {
    if (!manifest.files.some((f) => f.key === up.key)) return fail(400, "Bad key");
    const parts = (up.parts || []).map((p) => ({ partNumber: Number(p.partNumber), etag: String(p.etag) }));
    await env.SUBMISSIONS.resumeMultipartUpload(up.key, String(up.uploadId)).complete(parts);
  }
  for (const f of manifest.files) {
    const head = await env.SUBMISSIONS.head(f.key);
    if (!head) return fail(400, `Missing upload: ${f.name}`);
    f.size = head.size;
  }
  manifest.status = "received";
  manifest.receivedAt = new Date().toISOString();
  await env.SUBMISSIONS.put(`submissions/${id}/manifest.json`, JSON.stringify(manifest, null, 2), { httpMetadata: { contentType: "application/json" } });
  await env.SUBMISSIONS.delete(`submissions/${id}/pending.json`);
  ctx.waitUntil(notify(env, manifest, url.origin));
  return json({ reference: id });
}

// ---------------------------------------------------------------- notify --

async function notify(env, m, origin) {
  const links = [];
  for (const f of m.files) links.push(`${f.name}: ${await signedLink(env, origin, f.key)}`);
  links.push(`manifest.json: ${await signedLink(env, origin, `submissions/${m.reference}/manifest.json`)}`);
  const facts = m.facts || {};
  const top = Array.isArray(facts.topCategories) ? facts.topCategories.map(([c, n]) => `${c} (${n})`).join("; ") : "";
  const summary =
    `New Flock scanner submission ${m.reference}: ${m.source}. ` +
    `${facts.flaggedRows ?? "?"} of ${facts.rowsReviewed ?? "?"} searches flagged; sent as ${m.level}.`;
  const tasks = [];

  if (env.AIRTABLE_TOKEN && env.AIRTABLE_BASE && env.AIRTABLE_TABLE) {
    tasks.push(
      fetch(`https://api.airtable.com/v0/${env.AIRTABLE_BASE}/${encodeURIComponent(env.AIRTABLE_TABLE)}`, {
        method: "POST",
        headers: { authorization: `Bearer ${env.AIRTABLE_TOKEN}`, "content-type": "application/json" },
        body: JSON.stringify({
          typecast: true,
          records: [
            {
              fields: {
                Reference: m.reference,
                Received: m.receivedAt,
                Source: m.source,
                Level: m.level,
                "How obtained": m.how,
                "Submitter name": m.name,
                "Submitter email": m.email,
                Notes: m.notes,
                "Searches reviewed": facts.rowsReviewed ?? null,
                "Flagged searches": facts.flaggedRows ?? null,
                "Searches dated": Array.isArray(facts.searchesDated) ? facts.searchesDated.join(" to ") : "",
                "Top categories": top,
                Files: links.join("\n"),
                Status: "New",
              },
            },
          ],
        }),
      }).then(async (r) => { if (!r.ok) console.log("airtable", r.status, await r.text()); })
    );
  }
  if (env.WEBHOOK_URL) {
    // Slack ("text") and Discord ("content") both accept this shape.
    const text = `${summary}\nTop categories: ${top || "none"}\n${links.join("\n")}`;
    tasks.push(fetch(env.WEBHOOK_URL, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ text, content: text.slice(0, 1900) }) }));
  }
  await Promise.allSettled(tasks);
}

// ---------------------------------------------------------------- admin --

async function adminFile(env, url) {
  const key = url.searchParams.get("key") || "";
  const exp = Number(url.searchParams.get("exp"));
  const sig = url.searchParams.get("sig") || "";
  if (!key.startsWith("submissions/") || !(exp > Date.now() / 1000)) return fail(403, "Link expired or invalid");
  if (!sameText(sig, await hmac(env.TICKET_SECRET, `file:${key}:${exp}`))) return fail(403, "Link expired or invalid");
  const obj = await env.SUBMISSIONS.get(key);
  if (!obj) return fail(404, "Not found");
  return new Response(obj.body, {
    headers: {
      "content-type": obj.httpMetadata?.contentType || "application/octet-stream",
      "content-disposition": `attachment; filename="${key.split("/").slice(1).join("_")}"`,
      "cache-control": "no-store",
    },
  });
}

async function adminList(request, env, url) {
  const auth = request.headers.get("authorization") || "";
  if (!env.ADMIN_TOKEN || !sameText(auth, `Bearer ${env.ADMIN_TOKEN}`)) return fail(401, "Unauthorized");
  const listed = await env.SUBMISSIONS.list({ prefix: "submissions/", limit: 1000 });
  const manifests = listed.objects.filter((o) => o.key.endsWith("/manifest.json")).sort((a, b) => (a.uploaded < b.uploaded ? 1 : -1)).slice(0, 100);
  const out = [];
  for (const o of manifests) {
    const m = await (await env.SUBMISSIONS.get(o.key)).json();
    m.links = {};
    for (const f of m.files) m.links[f.name] = await signedLink(env, url.origin, f.key);
    out.push(m);
  }
  return json({ submissions: out, truncated: listed.truncated });
}

// ---------------------------------------------------------------- router --

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    const p = url.pathname;
    if (!p.startsWith("/api/")) return env.ASSETS.fetch(request);
    try {
      if (p === "/api/share/status" && request.method === "GET") {
        const on = enabled(env);
        return json({
          enabled: on,
          turnstileSiteKey: on ? env.TURNSTILE_SITE_KEY || "" : "",
          maxFileBytes: Number(env.MAX_FILE_BYTES || 2 * 1024 ** 3),
          partSize: PART_SIZE,
        });
      }
      if (!enabled(env)) return fail(503, "Sharing is switched off");
      if (p === "/api/share/start" && request.method === "POST") return await start(request, env);
      if (p === "/api/share/part" && request.method === "PUT") return await part(request, env, url);
      if (p === "/api/share/complete" && request.method === "POST") return await complete(request, env, ctx, url);
      if (p === "/api/admin/file" && request.method === "GET") return await adminFile(env, url);
      if (p === "/api/admin/list" && request.method === "GET") return await adminList(request, env, url);
      return fail(404, "Not found");
    } catch (err) {
      console.log("error", p, err && err.stack);
      return fail(500, "Something went wrong on our side. Please try again.");
    }
  },
};

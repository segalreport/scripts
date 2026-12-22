# Putting the web scanner online

The web scanner is a static page (`web/`) plus one small Cloudflare Worker (`worker/`) that serves the page and receives the results people choose to send to FinePrint. Scanning never touches the server: it runs in the visitor's browser.

```
web/                    the site (plain HTML, CSS and JavaScript modules, no build step)
  engine/               the scanner: readers, classifier, exports (also run by the tests)
  engine/rules.js       GENERATED from flock_flag.py by tools/export_rules.py
worker/                 Cloudflare Worker: serves web/, plus /api/share and /api/admin
tools/                  export_rules.py, make_vectors.py, make_fixtures.py
tests/                  Python intent tests, Node parity and engine tests
```

Everything below uses Cloudflare's free tier except R2, which needs a payment method on file (the first 10 GB a month are free).

## 1. One-time setup

You need Node.js 20 or newer on your computer.

```bash
cd worker
npm install
npx wrangler login
```

### Storage for shared results

In the Cloudflare dashboard, open **R2** and enable it (this is where it asks for a card). Then:

```bash
npx wrangler r2 bucket create flock-scanner-submissions
```

The bucket is private. Nothing in it is reachable without a signed link or the admin token.

Recommended: in **R2 › flock-scanner-submissions › Settings › Object lifecycle rules**, add a rule that aborts incomplete multipart uploads after 1 day (abandoned uploads otherwise linger for 7). If FinePrint decides how long to keep submissions, add a second rule that deletes objects under `submissions/` after that many days.

### Spam check (Turnstile)

Dashboard › **Turnstile** › **Add widget**. Hostname: the domain the scanner will live on (step 3). Widget mode: Managed. Copy the two keys:

- Put the **site key** (public) in `worker/wrangler.toml` as `TURNSTILE_SITE_KEY`.
- Store the **secret key**: `npx wrangler secret put TURNSTILE_SECRET`

### Secrets

```bash
openssl rand -hex 32 | npx wrangler secret put TICKET_SECRET   # required
openssl rand -hex 24 | npx wrangler secret put ADMIN_TOKEN     # lets you list submissions
```

Keep a copy of the admin token somewhere safe (a password manager); you'll use it to list submissions.

### Where new submissions get announced (pick any)

**Airtable.** Create a table (suggested name: *Flock Scanner Submissions*) with these fields, named exactly:

| Field | Type |
|---|---|
| Reference | Single line text (primary) |
| Received | Date with time |
| Source | Single line text |
| Level | Single select (summary, redacted, full) |
| How obtained | Long text |
| Submitter name | Single line text |
| Submitter email | Email |
| Notes | Long text |
| Searches reviewed | Number |
| Flagged searches | Number |
| Searches dated | Single line text |
| Top categories | Long text |
| Files | Long text (holds 30-day download links) |
| Status | Single select (New, Reviewed, Followed up) |

Make a personal access token at airtable.com/create/tokens with the `data.records:write` scope on that base only, then:

```bash
npx wrangler secret put AIRTABLE_TOKEN
```

and set `AIRTABLE_BASE` (the `app...` id) and `AIRTABLE_TABLE` (the table name or `tbl...` id) in `wrangler.toml`.

**Slack or Discord.** Create an incoming webhook and `npx wrangler secret put WEBHOOK_URL`.

### Switch sharing on

In `worker/wrangler.toml` set `SHARE_ENABLED = "true"`. Until then the page works fully but the share form says sharing is off.

## 2. Deploy

```bash
cd worker
npx wrangler deploy
```

This uploads `web/` as static files and the Worker in one step. It prints a `*.workers.dev` address you can open right away.

To deploy automatically on every push instead: dashboard › **Workers & Pages** › flock-scanner › **Settings › Builds** › connect the GitHub repository, set **Root directory** to `worker` and **Deploy command** to `npx wrangler deploy`.

## 3. Your own address

Dashboard › Workers & Pages › flock-scanner › **Settings › Domains & Routes › Add › Custom domain**, for example `scan.fineprint.report`. This needs the `fineprint.report` DNS zone to be on Cloudflare. If it isn't, either move the DNS to Cloudflare (free) or link to the `workers.dev` address from fineprint.report. Then add the same hostname to the Turnstile widget.

## 4. Check it

1. Open the site, press **Try a sample export**, then **Scan**.
2. In **Send the results to FinePrint**, choose *Summary only*, enter "test" as the agency, tick the box and send. You should get a reference like `FP-20261222-K3Q9XA`, and a row in Airtable or a webhook message.
3. List submissions:

```bash
curl -H "Authorization: Bearer YOUR_ADMIN_TOKEN" https://scan.fineprint.report/api/admin/list
```

Each submission comes back with fresh 30-day download links. Files live in R2 under `submissions/<reference>/`: `manifest.json` (the form, totals and file list), `summary.json`, and `flagged.csv.gz` or `flagged-redacted.csv.gz`.

## Updating the rules

`flock_flag.py` is the single source of truth. After changing a pattern:

```bash
python tools/export_rules.py      # regenerate web/engine/rules.js
python tools/make_vectors.py      # regenerate tests/vectors.json
python -m unittest discover -s tests
node --test tests/*.mjs
```

Commit and deploy (or push, with automatic builds). The GitHub Actions workflow fails if `rules.js` or `vectors.json` is stale, or if the website and the script ever disagree on a single test string.

## Running it locally

```bash
cd worker
printf 'SHARE_ENABLED=true\nTICKET_SECRET=dev-only\nADMIN_TOKEN=dev\n' > .dev.vars
npx wrangler dev
```

Open http://localhost:8787. Sharing works against a local, emulated R2 bucket (no Turnstile). For the page alone, any static server works: `cd web && python3 -m http.server`.

## Limits worth knowing

- Tested in Chromium with a 5.3 GB CSV (82 s), a 5.3 GB ZIP64 archive (36 s, files read in parallel) and six two-sheet Excel workbooks with a million rows (7 s). Results matched the Python script exactly.
- Speed depends on the visitor's computer. A single huge CSV is read by one thread; many files are read in parallel.
- An `.xlsx` inside a zip is unpacked into memory before it's read (workbooks top out around a few hundred MB, so this is fine in practice). CSVs inside zips are streamed.
- Old `.xls` files, password-protected zips and zips using Deflate64 or other unusual compression get a plain-language error asking the person to re-save or unzip.

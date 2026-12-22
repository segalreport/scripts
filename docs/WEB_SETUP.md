# The web scanner at fineprint.report/flockscan

The web scanner is a static page: plain HTML, CSS and JavaScript modules, with no build step and no server code. Scanning happens in the visitor's browser, and their files are never uploaded. People who want FinePrint to see their results download the CSV and email it to tips@fineprint.report (set in `web/config.js`).

```
web/                    the page (edit here)
  engine/               the scanner: readers, classifier, exports (also run by the tests)
  engine/rules.js       GENERATED from flock_flag.py by tools/export_rules.py
tools/sync_to_site.py   copies web/ into the FinePrint site at public/flockscan/
tools/export_rules.py   flock_flag.py -> web/engine/rules.js
tools/make_vectors.py   test cases for the website-vs-script parity test
tools/make_fixtures.py  test exports (CSV, Excel, zip, ZIP64, gzip)
tests/                  Python intent tests, Node parity and engine tests
```

## How it's served

The FinePrint site (`segalreport/fineprint`, Next.js on Vercel, deployed from `main`) carries a copy of `web/` in `public/flockscan/`. Its `next.config.mjs` does two things for that folder:

- rewrites `/flockscan` to `/flockscan/index.html`, so the bare address works;
- sends the page's security headers, scoped to `/flockscan` only. The key line is `connect-src 'none'`: the browser refuses any attempt by the page to send data to a server, so visitors' files can't leave their computer even by mistake.

No new Vercel project, domain or DNS record is involved.

## Publishing a change

1. Edit `web/` (or `flock_flag.py`, then regenerate the rules; see below).
2. Run the tests:

   ```bash
   python -m unittest discover -s tests
   node --test tests/*.mjs
   ```

3. Copy the page into the site and push it. Vercel deploys `main` automatically:

   ```bash
   python tools/sync_to_site.py ../fineprint
   cd ../fineprint
   git add public/flockscan
   git commit -m "Update the Flock audit log scanner"
   git push
   ```

## Updating the rules

`flock_flag.py` is the single source of truth. After changing a pattern:

```bash
python tools/export_rules.py      # regenerate web/engine/rules.js
python tools/make_vectors.py      # regenerate tests/vectors.json
```

Then run the tests and publish as above. The GitHub Actions workflow fails if `rules.js` or `vectors.json` is stale, or if the website and the script disagree on a single test string or flagged row.

## Running it locally

Any static server works:

```bash
cd web && python3 -m http.server 8000
```

Then open http://localhost:8000.

## Limits worth knowing

- Tested in Chromium with a 5.3 GB CSV (82 s), a 5.3 GB ZIP64 archive (36 s, files read in parallel) and six two-sheet Excel workbooks with a million rows (7 s). Results matched the Python script exactly.
- Speed depends on the visitor's computer. A single huge CSV is read by one thread; many files are read in parallel.
- An `.xlsx` inside a zip is unpacked into memory before it's read (workbooks top out around a few hundred MB, so this is fine in practice). CSVs inside zips are streamed.
- Old `.xls` files, password-protected zips and zips using Deflate64 or other unusual compression get a plain-language error asking the person to re-save or unzip.

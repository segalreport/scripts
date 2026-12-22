#!/usr/bin/env python3
"""
sync_to_site.py SITE_REPO
=========================
Copy the web scanner (web/) into the FinePrint site so it is served at
https://fineprint.report/flockscan.

    python tools/sync_to_site.py ../fineprint

Writes SITE_REPO/public/flockscan/, replacing what was there. The page's own
file references (stylesheet, scripts, icon, font preload) are made absolute
(/flockscan/...) so they resolve when the page is served at the bare
/flockscan address; the site's next.config.mjs rewrites /flockscan to
/flockscan/index.html and sets the page's security headers. Everything else
loads relative to those files and needs no change.

app/hot.js only matters in claude.ai previews, so it is left out.
"""

import os
import re
import shutil
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "web")
MOUNT = "/flockscan/"
SKIP = {os.path.join("app", "hot.js")}

BANNER = (
    "<!-- Copied from segalreport/scripts (web/) by tools/sync_to_site.py. "
    "Edit it there and sync again; changes made here are overwritten. -->\n"
)


def rewrite_index(html):
    html = html.replace('<script type="module" src="app/hot.js"></script>\n', "")
    # Relative href/src on the page itself -> /flockscan/...; leave absolute
    # URLs, in-page anchors and mailto links alone.
    html = re.sub(r'\b(href|src)="(?!https?:|/|#|mailto:)([^"]+)"', lambda m: f'{m.group(1)}="{MOUNT}{m.group(2)}"', html)
    return html.replace("<!DOCTYPE html>\n", "<!DOCTYPE html>\n" + BANNER, 1)


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__.split("\n\n")[1])
    site = os.path.abspath(sys.argv[1])
    if not os.path.isfile(os.path.join(site, "next.config.mjs")):
        sys.exit(f"{site} doesn't look like the FinePrint site repo (no next.config.mjs)")
    dest = os.path.join(site, "public", MOUNT.strip("/"))
    shutil.rmtree(dest, ignore_errors=True)
    count = 0
    for dirpath, _, files in os.walk(SRC):
        for name in files:
            rel = os.path.relpath(os.path.join(dirpath, name), SRC)
            if rel in SKIP or name.startswith("."):
                continue
            out = os.path.join(dest, rel)
            os.makedirs(os.path.dirname(out), exist_ok=True)
            if rel == "index.html":
                with open(os.path.join(SRC, rel), encoding="utf-8") as f:
                    html = rewrite_index(f.read())
                with open(out, "w", encoding="utf-8") as f:
                    f.write(html)
            else:
                shutil.copy2(os.path.join(SRC, rel), out)
            count += 1
    print(f"copied {count} files to {os.path.relpath(dest, os.getcwd())}")


if __name__ == "__main__":
    main()

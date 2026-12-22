#!/usr/bin/env python3
"""
make_fixtures.py OUTDIR [--rows N]
==================================
Write test audit exports that exercise every input path the website handles:

  plain/audit_crlf.csv      Windows line endings, BOM, multi-line Time Frame,
                            quotes, blank lines, non-ASCII text
  plain/audit_lf.csv        Unix line endings, extra column, different order
  plain/audit_shared.xlsx   Excel-style shared strings, rich-text runs,
                            entities, numbers, empty cells, missing cell refs,
                            and a second worksheet ("Network Audit")
  plain/no_reason.csv       no Reason column (must be skipped with a warning)
  plain/empty.csv           zero bytes
  bundle.zip                deflated + stored members, a folder, __MACOSX junk,
                            and a nested zip holding audit_lf.csv
  bundle64.zip              the same CSV in a ZIP64 archive
  audit_crlf.csv.gz         gzipped copy of audit_crlf.csv

The reasons come from tests/corpus.tsv, so every category appears. The
command-line script reads plain/ (first worksheet only); the website reads
everything, and tests/test_engine.mjs checks that both agree.
"""

import argparse
import gzip
import io
import os
import random
import shutil
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HEADERS = ["ID", "Name", "Org Name", "Total Networks Searched", "Time Frame", "License Plate",
           "Reason", "Case #", "Filters", "Search Time", "Search Type", "Text Prompt", "Moderation"]
AGENCIES = ["St. Louis Park PD", "Hennepin County SO", "Texas DPS", "HSI St. Paul", "Lake County SO (OH)",
            "Fairfax County PD", "Buford City Schools PD", "Priceville PD"]


def corpus():
    out = []
    with open(os.path.join(ROOT, "tests", "corpus.tsv"), encoding="utf-8") as f:
        for line in f:
            if line.startswith("#"):
                continue
            parts = line.rstrip("\n").split("\t") + ["", ""]
            out.append(parts[:3])
    return out


def make_rows(n, seed):
    rng = random.Random(seed)
    cases = corpus()
    rows = []
    for i in range(n):
        reason, case, mod = cases[i % len(cases)] if i < len(cases) else rng.choice(cases)
        if i >= len(cases) and rng.random() < 0.7:
            reason = rng.choice(["stolen vehicle", "Burglary", "warrant", "missing person", "", "***"])
        day = 1 + i % 28
        rows.append([
            str(1000 + i), f"Officer {i % 17}", rng.choice(AGENCIES), str(rng.randint(1, 6000)),
            f"2025-03-{day:02d}\n2025-04-{day:02d}", f"ABC{i:04d}", reason, case or rng.choice(["", "25-0101", "TBD"]),
            "", f"2025-04-{day:02d} 13:{i % 60:02d}:00", "Plate", "", mod,
        ])
    return rows


def write_csv(path, headers, rows, newline):
    import csv
    with open(path, "w", newline="", encoding="utf-8-sig" if newline == "\r\n" else "utf-8") as f:
        w = csv.writer(f, lineterminator=newline)
        w.writerow(headers)
        for i, r in enumerate(rows):
            w.writerow(r)
            if i == 3:
                f.write(newline)  # a blank line in the middle


def esc(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("\n", "&#10;"))


def col(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def write_shared_xlsx(path, sheets):
    """sheets: list of (name, headers, rows). Shared strings, rich text, quirks."""
    strings, index = [], {}

    def sid(s):
        if s not in index:
            index[s] = len(strings)
            strings.append(s)
        return index[s]

    sheet_xml = []
    for si, (name, headers, rows) in enumerate(sheets):
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               '<sheetData>']
        for ri, row in enumerate([headers] + rows, start=1):
            cells = []
            for ci, v in enumerate(row):
                ref = f' r="{col(ci)}{ri}"' if (ri + ci) % 5 else ""  # some refs omitted
                if ri > 1 and headers[ci] == "Total Networks Searched":
                    cells.append(f'<c{ref}><v>{v}</v></c>')
                elif v == "":
                    cells.append(f'<c{ref} s="1"/>')  # empty styled cell
                else:
                    cells.append(f'<c{ref} t="s"><v>{sid(v)}</v></c>')
            out.append(f'<row r="{ri}" spans="1:{len(row)}">' + "".join(cells) + "</row>")
        out.append("<row r=\"9999\"/></sheetData></worksheet>")
        sheet_xml.append("".join(out))

    sst = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(strings)}" uniqueCount="{len(strings)}">']
    for i, s in enumerate(strings):
        if i % 7 == 3 and len(s) > 4:  # rich text split into runs
            a, b = s[: len(s) // 2], s[len(s) // 2:]
            sst.append(f'<si><r><rPr><b/></rPr><t xml:space="preserve">{esc(a)}</t></r><r><t xml:space="preserve">{esc(b)}</t></r></si>')
        else:
            sst.append(f'<si><t xml:space="preserve">{esc(s)}</t></si>')
    sst.append("</sst>")

    wb_sheets = "".join(f'<sheet name="{esc(n)}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, (n, _, _) in enumerate(sheets))
    rels = "".join(
        f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>'
        for i in range(len(sheets)))
    rels += ('<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("xl/workbook.xml",
                   '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                   f"<sheets>{wb_sheets}</sheets></workbook>")
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f"{rels}</Relationships>")
        z.writestr("xl/sharedStrings.xml", "".join(sst))
        for i, x in enumerate(sheet_xml):
            z.writestr(f"xl/worksheets/sheet{i + 1}.xml", x)


def write_zip64(path, name, data):
    """A one-member archive that uses ZIP64 records everywhere, the way
    archives over 4 GB do, so the reader's ZIP64 path is tested without
    a 4 GB fixture. Every size and offset lives in the 64-bit fields."""
    import struct
    import zlib
    comp = zlib.compressobj(9, zlib.DEFLATED, -15)
    body = comp.compress(data) + comp.flush()
    crc = zlib.crc32(data) & 0xFFFFFFFF
    fname = name.encode()
    FF = 0xFFFFFFFF
    local = struct.pack("<IHHHHHIIIHH", 0x04034B50, 45, 0, 8, 0, 0, crc, FF, FF, len(fname), 20)
    local += fname + struct.pack("<HHQQ", 1, 16, len(data), len(body))
    cd_offset = len(local) + len(body)
    central = struct.pack("<IHHHHHHIIIHHHHHII", 0x02014B50, 45, 45, 0, 8, 0, 0, crc, FF, FF,
                          len(fname), 28, 0, 0, 0, 0, FF)
    central += fname + struct.pack("<HHQQQ", 1, 24, len(data), len(body), 0)
    eocd64_offset = cd_offset + len(central)
    eocd64 = struct.pack("<IQHHIIQQQQ", 0x06064B50, 44, 45, 45, 0, 0, 1, 1, len(central), cd_offset)
    locator = struct.pack("<IIQI", 0x07064B50, 0, eocd64_offset, 1)
    eocd = struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, 0xFFFF, 0xFFFF, FF, FF, 0)
    with open(path, "wb") as f:
        f.write(local + body + central + eocd64 + locator + eocd)
    with zipfile.ZipFile(path) as z:  # sanity check with Python's own reader
        assert z.read(name) == data


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("outdir")
    ap.add_argument("--rows", type=int, default=600)
    args = ap.parse_args()
    out = args.outdir
    plain = os.path.join(out, "plain")
    shutil.rmtree(out, ignore_errors=True)
    os.makedirs(plain)

    rows_a = make_rows(args.rows, 1)
    rows_b = make_rows(args.rows // 2, 2)
    rows_c = make_rows(args.rows // 3, 3)

    write_csv(os.path.join(plain, "audit_crlf.csv"), HEADERS, rows_a, "\r\n")
    # Different column order plus an extra column.
    hb = ["Reason", "Org Name", "Name", "Case #", "Moderation", "Search Time", "Extra Notes"]
    idx = [HEADERS.index(h) if h in HEADERS else None for h in hb]
    rows_b2 = [[(r[i] if i is not None else f"note {k}") for i in idx] for k, r in enumerate(rows_b)]
    write_csv(os.path.join(plain, "audit_lf.csv"), hb, rows_b2, "\n")
    write_shared_xlsx(os.path.join(plain, "audit_shared.xlsx"),
                      [("Audit", HEADERS, rows_c), ("Network Audit", HEADERS, rows_b)])
    write_csv(os.path.join(plain, "no_reason.csv"), ["ID", "Name"], [["1", "x"]], "\n")
    open(os.path.join(plain, "empty.csv"), "w").close()

    with zipfile.ZipFile(os.path.join(out, "bundle.zip"), "w") as z:
        z.write(os.path.join(plain, "audit_crlf.csv"), "exports/2025/audit_crlf.csv", zipfile.ZIP_DEFLATED)
        z.write(os.path.join(plain, "audit_shared.xlsx"), "exports/audit_shared.xlsx", zipfile.ZIP_DEFLATED)
        z.writestr("exports/", "")
        z.writestr("__MACOSX/exports/._audit_crlf.csv", b"\x00\x05\x16\x07junk")
        z.writestr("exports/.DS_Store", b"junk")
        inner = io.BytesIO()
        with zipfile.ZipFile(inner, "w", zipfile.ZIP_DEFLATED) as zi:
            zi.write(os.path.join(plain, "audit_lf.csv"), "audit_lf.csv")
        z.writestr("nested/inner.zip", inner.getvalue(), zipfile.ZIP_STORED)

    with open(os.path.join(plain, "audit_crlf.csv"), "rb") as src:
        write_zip64(os.path.join(out, "bundle64.zip"), "audit_crlf.csv", src.read())

    with open(os.path.join(plain, "audit_crlf.csv"), "rb") as src, gzip.open(os.path.join(out, "audit_crlf.csv.gz"), "wb") as dst:
        shutil.copyfileobj(src, dst)
    print(f"fixtures written to {out}")


if __name__ == "__main__":
    main()

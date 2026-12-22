// Streaming .xlsx reader.
//
// An .xlsx is a zip of XML files. This reads the workbook's sheet list, the
// shared-strings table, and then each worksheet's XML as a stream, emitting
// one row at a time, so a sheet with a million rows never has to sit in
// memory as a document. Cell values are resolved exactly the way
// iter_xlsx_rows() in flock_flag.py does it:
//   - shared strings (t="s") are looked up; inline strings (t="inlineStr")
//     join every <t> inside <is>
//   - numbers, dates, booleans and formula results keep their literal <v> text
//   - a missing r= reference means "next column"; gaps are filled with "";
//     an empty <c/> still extends the row
// Unlike the command-line script, every worksheet is read, not just the first.

import { listZip, openEntry, ZipError } from "./zip.js";

const P = "(?:[\\w.-]+:)?"; // optional namespace prefix

const RE_SHEET = new RegExp(`<${P}sheet(?=[\\s>/])([^>]*)>`, "g");
const RE_REL = new RegExp(`<${P}Relationship(?=[\\s>/])([^>]*)>`, "g");
const RE_ROW_START = new RegExp(`<(${P})row(?=[\\s>/])`, "g");
const RE_CELL = new RegExp(`<(${P})c(?=[\\s>/])([^>]*?)(?:/>|>([\\s\\S]*?)</\\1c>)`, "g");
const RE_V = new RegExp(`<${P}v(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</${P}v>)`);
const RE_T = new RegExp(`<${P}t(?=[\\s>/])[^>]*?(?:/>|>([\\s\\S]*?)</${P}t>)`, "g");
const RE_IS = new RegExp(`<${P}is(?=[\\s>/])[^>]*>([\\s\\S]*?)</${P}is>`);

function attr(attrs, name) {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs);
  return m ? decodeXml(m[1] ?? m[2]) : null;
}

function attrAnyPrefix(attrs, local) {
  const m = new RegExp(`(?:^|\\s)(?:[\\w.-]+:)?${local}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs);
  return m ? decodeXml(m[1] ?? m[2]) : null;
}

const ENTITIES = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

/** XML text -> string: CDATA, line-end normalization, entity references. */
export function decodeXml(s) {
  if (s.indexOf("<![CDATA[") !== -1) {
    // Rare in spreadsheets; keep CDATA content literal.
    return s
      .split(/(<!\[CDATA\[[\s\S]*?\]\]>)/)
      .map((part) => (part.startsWith("<![CDATA[") ? part.slice(9, -3) : decodeXml(part)))
      .join("");
  }
  if (s.indexOf("\r") !== -1) s = s.replace(/\r\n?/g, "\n");
  if (s.indexOf("&") === -1) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, e) => {
    if (e[0] === "#") {
      const cp = e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return String.fromCodePoint(cp);
    }
    return ENTITIES[e];
  });
}

function joinT(xml) {
  let out = "";
  RE_T.lastIndex = 0;
  let m;
  while ((m = RE_T.exec(xml))) if (m[1] !== undefined) out += decodeXml(m[1]);
  return out;
}

function colIndex(ref) {
  let idx = 0;
  for (let i = 0; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    let u;
    if (c >= 65 && c <= 90) u = c - 64;
    else if (c >= 97 && c <= 122) u = c - 96;
    else break;
    idx = idx * 26 + u;
  }
  return idx - 1;
}

async function readText(blob, entry) {
  const stream = (await openEntry(blob, entry)).pipeThrough(new TextDecoderStream("utf-8"));
  const reader = stream.getReader();
  let text = "";
  for (;;) {
    const { done, value } = await reader.read();
    if (done) return text;
    text += value;
  }
}

/**
 * Stream an XML part, calling onBlock(innerXml, selfClosing) for every
 * element named `local` (e.g. "row" or "si"). Elements of that name must not
 * nest, which holds for rows and shared-string items.
 */
async function streamElements(blob, entry, local, onBlock, onCompressedBytes) {
  const startRe = new RegExp(`<(${P})${local}(?=[\\s>/])`, "g");
  const stream = (await openEntry(blob, entry, onCompressedBytes)).pipeThrough(new TextDecoderStream("utf-8"));
  const reader = stream.getReader();
  let buf = "";
  for (;;) {
    const { done, value } = await reader.read();
    if (value) buf += value;
    let pos = 0;
    for (;;) {
      startRe.lastIndex = pos;
      const m = startRe.exec(buf);
      if (!m) {
        // Keep a short tail in case a start tag is split across chunks.
        pos = Math.max(pos, buf.length - 64);
        break;
      }
      const gt = buf.indexOf(">", m.index);
      if (gt === -1) { pos = m.index; break; }
      if (buf.charCodeAt(gt - 1) === 47 /* / */) {
        onBlock("", true);
        pos = gt + 1;
        continue;
      }
      const close = `</${m[1]}${local}>`;
      const end = buf.indexOf(close, gt + 1);
      if (end === -1) { pos = m.index; break; }
      onBlock(buf.slice(gt + 1, end), false);
      pos = end + close.length;
    }
    buf = buf.slice(pos);
    if (done) return;
  }
}

function resolveTarget(target) {
  let path = target.startsWith("/") ? target.slice(1) : "xl/" + target;
  const parts = [];
  for (const seg of path.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

/**
 * Open a workbook. Returns { sheets: [{ name, kind, entry }], sharedStringsEntry,
 * read(sheet, onRow, onCompressedBytes) }.
 */
export async function openWorkbook(blob) {
  const entries = await listZip(blob);
  const byName = new Map(entries.map((e) => [e.name.toLowerCase(), e]));
  const get = (path) => byName.get(path.toLowerCase());

  const wbEntry = get("xl/workbook.xml");
  if (!wbEntry) {
    if (get("[content_types].xml") && entries.some((e) => /^word\//i.test(e.name))) {
      throw new ZipError("This is a Word document, not a spreadsheet");
    }
    throw new ZipError("Not an Excel workbook (no xl/workbook.xml inside)");
  }
  const wbXml = await readText(blob, wbEntry);
  const rels = new Map();
  let ssPath = "xl/sharedStrings.xml";
  const relsEntry = get("xl/_rels/workbook.xml.rels");
  if (relsEntry) {
    const relsXml = await readText(blob, relsEntry);
    let m;
    RE_REL.lastIndex = 0;
    while ((m = RE_REL.exec(relsXml))) {
      const id = attr(m[1], "Id");
      const target = attr(m[1], "Target") || "";
      const type = attr(m[1], "Type") || "";
      if (id) rels.set(id, { target: resolveTarget(target), type });
      if (type.endsWith("/sharedStrings")) ssPath = resolveTarget(target);
    }
  }

  const sheets = [];
  let m;
  RE_SHEET.lastIndex = 0;
  let n = 0;
  while ((m = RE_SHEET.exec(wbXml))) {
    n++;
    const name = attr(m[1], "name") ?? `Sheet${n}`;
    const rid = attrAnyPrefix(m[1], "id");
    const rel = rid ? rels.get(rid) : null;
    const path = rel ? rel.target : `xl/worksheets/sheet${n}.xml`;
    const type = rel ? rel.type : "/worksheet";
    const kind = type.endsWith("/worksheet") ? "worksheet" : type.split("/").pop() || "other";
    sheets.push({ name, kind, entry: get(path) || null, path });
  }
  if (!sheets.length) throw new ZipError("The workbook lists no worksheets");

  const ssEntry = get(ssPath) || null;
  let shared = null;

  async function loadShared(onCompressedBytes) {
    if (shared) return shared;
    shared = [];
    if (ssEntry) {
      await streamElements(blob, ssEntry, "si", (inner) => shared.push(inner ? joinT(inner) : ""), onCompressedBytes);
    }
    return shared;
  }

  async function read(sheet, onRow, onCompressedBytes) {
    if (!sheet.entry) throw new ZipError(`Worksheet "${sheet.name}" is missing from the file (${sheet.path})`);
    const ss = await loadShared(onCompressedBytes);
    await streamElements(
      blob,
      sheet.entry,
      "row",
      (inner) => {
        const cells = [];
        let maxIdx = -1;
        let prev = -1;
        RE_CELL.lastIndex = 0;
        let c;
        while ((c = RE_CELL.exec(inner))) {
          const attrs = c[2];
          const ref = attr(attrs, "r");
          const idx = ref ? colIndex(ref) : prev + 1;
          prev = idx;
          const t = attr(attrs, "t");
          const body = c[3] || "";
          let value;
          if (t === "inlineStr") {
            const is = RE_IS.exec(body);
            value = is ? joinT(is[1]) : "";
          } else {
            const v = RE_V.exec(body);
            const raw = v && v[1] !== undefined ? decodeXml(v[1]) : null;
            if (t === "s") {
              if (raw === null) value = "";
              else {
                const k = parseInt(raw.trim(), 10);
                if (!(k >= 0 && k < ss.length)) throw new ZipError(`Shared string index ${raw} out of range`);
                value = ss[k];
              }
            } else {
              value = raw ?? "";
            }
          }
          cells[idx] = value;
          if (idx > maxIdx) maxIdx = idx;
        }
        const row = new Array(maxIdx + 1);
        for (let i = 0; i <= maxIdx; i++) row[i] = cells[i] ?? "";
        onRow(row);
      },
      onCompressedBytes
    );
  }

  return { sheets, sharedStringsEntry: ssEntry, read };
}

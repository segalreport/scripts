// Downloads: the Excel workbook and CSV the scan produces, plus redaction.
//
// The workbook mirrors write_xlsx() in flock_flag.py: the flagged rows as a
// native Excel Table on "Flagged Searches" (frozen header, filter dropdowns
// on every column) and the statistics on "Run Summary". The website adds an
// "Agencies" tab, sensible column widths, and splits results over several
// sheets if there are more flagged rows than one Excel sheet can hold.

import { buildZip } from "./zipwriter.js";

export const EXCEL_MAX_DATA_ROWS = 1048575; // one header row + this many
const EXCEL_MAX_CELL = 32767;
const ROWS_PER_CHUNK = 2000;

// ---------------------------------------------------------------- helpers --

// Characters XML 1.0 forbids (control codes other than tab/newline/CR).
const ILLEGAL_XML = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/;
const ILLEGAL_XML_ALL = new RegExp(ILLEGAL_XML.source, "g");

export function xesc(value) {
  let s = String(value);
  if (ILLEGAL_XML.test(s)) s = s.replace(ILLEGAL_XML_ALL, "");
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function colLetter(idx) {
  let s = "";
  idx += 1;
  while (idx) {
    const rem = (idx - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    idx = Math.floor((idx - 1) / 26);
  }
  return s;
}

function textCell(col, row, value) {
  const ref = colLetter(col) + row;
  if (value == null || value === "") return `<c r="${ref}"/>`;
  let s = String(value);
  if (s.length > EXCEL_MAX_CELL) s = s.slice(0, EXCEL_MAX_CELL - 20) + " [truncated]";
  return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xesc(s)}</t></is></c>`;
}

/** Table headers must be non-empty and unique, or Excel rejects the table. */
export function uniqueHeaders(headers) {
  const seen = new Map();
  return headers.map((h) => {
    let name = (h || "").trim() || "Column";
    if (seen.has(name)) {
      seen.set(name, seen.get(name) + 1);
      name = `${name}_${seen.get(name)}`;
    } else seen.set(name, 1);
    return name;
  });
}

// ------------------------------------------------------- static workbook XML --

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CT_TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

const ST_BOLD = 1;
const ST_TITLE = 2;
const ST_HEADER = 3;

const STYLES =
  XML_HEAD +
  `<styleSheet xmlns="${NS_MAIN}">` +
  '<fonts count="3">' +
  '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="14"/><color theme="1"/><name val="Calibri"/></font>' +
  "</fonts>" +
  '<fills count="3">' +
  '<fill><patternFill patternType="none"/></fill>' +
  '<fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>' +
  "</fills>" +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="4">' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
  '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
  "</cellXfs>" +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '<dxfs count="0"/>' +
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
  "</styleSheet>";

const THEME =
  XML_HEAD +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">' +
  '<a:themeElements><a:clrScheme name="Office">' +
  '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
  '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
  "</a:clrScheme>" +
  '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="Office">' +
  '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
  "</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>";

// ------------------------------------------------------------ sheet builders --

const WIDTHS = { Source_File: 30, Flag_Category: 46, Reason: 60, "Org Name": 30, Name: 22, "Time Frame": 22, "Search Time": 20, Moderation: 40, "Text Prompt": 40, Filters: 30 };

async function* dataSheet(headers, rows, first, onRow) {
  const ncols = headers.length;
  const lastRow = 1 + rows.length;
  yield XML_HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    `<dimension ref="A1:${colLetter(ncols - 1)}${lastRow}"/>` +
    `<sheetViews><sheetView${first ? ' tabSelected="1"' : ""} workbookViewId="0">` +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
    '<selection pane="bottomLeft"/></sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    "<cols>" +
    headers.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${WIDTHS[h] || 16}" customWidth="1"/>`).join("") +
    "</cols><sheetData>" +
    '<row r="1">' + headers.map((h, i) => textCell(i, 1, h)).join("") + "</row>";
  let buf = [];
  for (let ri = 0; ri < rows.length; ri++) {
    const row = rows[ri];
    const rr = ri + 2;
    let cells = "";
    for (let i = 0; i < ncols; i++) cells += textCell(i, rr, i < row.length ? row[i] : "");
    buf.push(`<row r="${rr}">${cells}</row>`);
    if (buf.length === ROWS_PER_CHUNK) {
      yield buf.join("");
      buf = [];
      onRow?.(ROWS_PER_CHUNK);
    }
  }
  onRow?.(buf.length);
  yield buf.join("") + '</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
}

function tableXml(id, headers, nrows) {
  const ref = `A1:${colLetter(headers.length - 1)}${1 + nrows}`;
  const name = id === 1 ? "FlaggedSearches" : `FlaggedSearches${id}`;
  return (
    XML_HEAD +
    `<table xmlns="${NS_MAIN}" id="${id}" name="${name}" displayName="${name}" ref="${ref}" totalsRowShown="0">` +
    `<autoFilter ref="${ref}"/>` +
    `<tableColumns count="${headers.length}">` +
    headers.map((h, i) => `<tableColumn id="${i + 1}" name="${xesc(h)}"/>`).join("") +
    "</tableColumns>" +
    '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
    "</table>"
  );
}

/** grid: rows of [value, isNumber, style]. */
function gridSheet(grid, colwidths) {
  const ncols = Math.max(1, ...grid.map((r) => r.length));
  const nrows = Math.max(grid.length, 1);
  let out =
    XML_HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    `<dimension ref="A1:${colLetter(ncols - 1)}${nrows}"/>` +
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>';
  if (colwidths?.length) {
    out += "<cols>" + colwidths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("") + "</cols>";
  }
  out += "<sheetData>";
  grid.forEach((row, r) => {
    const ri = r + 1;
    out += `<row r="${ri}">`;
    row.forEach(([value, isNum, style], ci) => {
      const ref = colLetter(ci) + ri;
      const s = style ? ` s="${style}"` : "";
      if (value == null || value === "") out += `<c r="${ref}"${s}/>`;
      else if (isNum) out += `<c r="${ref}"${s}><v>${xesc(value)}</v></c>`;
      else out += `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xesc(value)}</t></is></c>`;
    });
    out += "</row>";
  });
  return out + "</sheetData></worksheet>";
}

// ----------------------------------------------------------------- workbook --

/**
 * Build the .xlsx Blob.
 *   headers, rows: the flagged rows (rows is an array of arrays)
 *   tabs: [{ name, grid, colwidths }] extra tabs after the data (Run Summary, Agencies)
 *   onProgress(rowsDone)
 */
export async function buildWorkbook({ headers, rows, tabs, onProgress }) {
  const tableHeaders = uniqueHeaders(headers);
  const chunks = [];
  for (let i = 0; i < Math.max(rows.length, 1); i += EXCEL_MAX_DATA_ROWS) chunks.push(rows.slice(i, i + EXCEL_MAX_DATA_ROWS));

  const sheets = []; // { name, path, part, table? }
  chunks.forEach((chunkRows, i) => {
    const n = i + 1;
    sheets.push({ name: n === 1 ? "Flagged Searches" : `Flagged Searches ${n}`, rows: chunkRows, table: n });
  });
  for (const tab of tabs) sheets.push({ name: tab.name, grid: tab.grid, colwidths: tab.colwidths });

  let done = 0;
  const parts = [];
  const overrides = [];
  sheets.forEach((s, i) => {
    const n = i + 1;
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${CT_SHEET}"/>`);
    if (s.table) {
      overrides.push(`<Override PartName="/xl/tables/table${s.table}.xml" ContentType="${CT_TABLE}"/>`);
      parts.push({ name: `xl/worksheets/sheet${n}.xml`, data: dataSheet(tableHeaders, s.rows, i === 0, (k) => onProgress?.((done += k))) });
      parts.push({
        name: `xl/worksheets/_rels/sheet${n}.xml.rels`,
        data: XML_HEAD + `<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="${NS_REL}/table" Target="../tables/table${s.table}.xml"/></Relationships>`,
      });
      parts.push({ name: `xl/tables/table${s.table}.xml`, data: tableXml(s.table, tableHeaders, s.rows.length) });
    } else {
      parts.push({ name: `xl/worksheets/sheet${n}.xml`, data: gridSheet(s.grid, s.colwidths) });
    }
  });

  const contentTypes =
    XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    overrides.join("") +
    '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    "</Types>";
  const workbook =
    XML_HEAD +
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><sheets>` +
    sheets.map((s, i) => `<sheet name="${xesc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("") +
    "</sheets></workbook>";
  const k = sheets.length;
  const workbookRels =
    XML_HEAD +
    `<Relationships xmlns="${NS_PKG}">` +
    sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${NS_REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("") +
    `<Relationship Id="rId${k + 1}" Type="${NS_REL}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId${k + 2}" Type="${NS_REL}/theme" Target="theme/theme1.xml"/>` +
    "</Relationships>";

  return buildZip([
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: XML_HEAD + `<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="${NS_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: "xl/workbook.xml", data: workbook },
    { name: "xl/_rels/workbook.xml.rels", data: workbookRels },
    { name: "xl/styles.xml", data: STYLES },
    { name: "xl/theme/theme1.xml", data: THEME },
    ...parts,
  ]);
}

// ---------------------------------------------------------------------- CSV --

function csvField(v) {
  const s = v == null ? "" : String(v);
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

/** CSV like Python's csv module (minimal quoting, \r\n), with a UTF-8 BOM so Excel reads accents. */
export function buildCsv(headers, rows) {
  const parts = ["\uFEFF" + headers.map(csvField).join(",") + "\r\n"];
  let buf = [];
  for (const r of rows) {
    buf.push(headers.map((_, i) => csvField(r[i])).join(","));
    if (buf.length === 5000) {
      parts.push(buf.join("\r\n") + "\r\n");
      buf = [];
    }
  }
  if (buf.length) parts.push(buf.join("\r\n") + "\r\n");
  return new Blob(parts, { type: "text/csv;charset=utf-8" });
}

// ---------------------------------------------------------------- redaction --

export const REDACTION_OPTIONS = {
  plates: "License plates (the plate column, and the same plate written in the reason)",
  numbers: "Dates, phone numbers, and ID-style numbers typed into the reason or prompt (dates of birth, SSNs, driver's license numbers)",
  prompts: "Text prompts (free-text image searches)",
  officers: "Names of the officers or users who ran the searches",
};

const RE_DATE = /\b\d{1,2}[\/.-]\d{1,2}[\/.-]\d{2,4}\b|\b(?:19|20)\d{2}-\d{1,2}-\d{1,2}\b/g;
const RE_SSN = /\b\d{3}-\d{2}-\d{4}\b/g;
const RE_PHONE = /(?:\(\d{3}\)\s*|\b\d{3}[\s.-])\d{3}[\s.-]\d{4}\b/g;
const RE_LONGNUM = /\b[A-Za-z]?\d{7,}\b/g;

function scrubNumbers(s) {
  return s.replace(RE_SSN, "[id]").replace(RE_PHONE, "[phone]").replace(RE_DATE, "[date]").replace(RE_LONGNUM, "[number]");
}

function escapeRe(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Returns row => redacted copy. opts: { plates, numbers, prompts, officers }.
 * Free text can still contain people's names: this is a best-effort pass,
 * and the page says so.
 */
export function makeRedactor(headers, opts) {
  const idx = (name) => headers.findIndex((h) => h.trim().toLowerCase() === name);
  const plate = idx("license plate");
  const reason = idx("reason");
  const prompt = idx("text prompt");
  const officer = idx("name");
  const freeText = [reason, prompt, idx("filters")].filter((i) => i !== -1);
  return (row) => {
    const out = row.slice();
    if (opts.plates && plate !== -1) {
      const p = (row[plate] || "").trim();
      if (p.length >= 3) {
        const re = new RegExp(escapeRe(p).replace(/\s+/g, "\\s*"), "gi");
        for (const i of freeText) if (out[i]) out[i] = out[i].replace(re, "[plate]");
      }
      if (out[plate]) out[plate] = "[plate]";
    }
    if (opts.numbers) for (const i of freeText) if (out[i]) out[i] = scrubNumbers(out[i]);
    if (opts.prompts && prompt !== -1 && out[prompt]) out[prompt] = "[removed]";
    if (opts.officers && officer !== -1 && out[officer]) out[officer] = "[removed]";
    return out;
  };
}

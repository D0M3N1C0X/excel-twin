// Reads a workbook in one pass: the values a spreadsheet saved, the formulas as written, and what the formulas can
// point at (defined names, tables, spilled arrays). It runs in the page with no library and sends nothing anywhere.
// excel_twin.workbook reads a file the same way in Python. The zip reader started as the one in design/xlsx.js; here a
// part is unpacked only when it is read, and ZIP64 archives open too.
//
//   readBook(arrayBuffer) -> { sheetNames, hidden, values: Map(key -> value), formulas: Map(key -> "=..."),
//       names: Map("NAME" | "SHEET!NAME" -> the text it stands for), tables: Map(NAME -> { sheet, col1, ... }),
//       spills: Map(key of an array formula -> last cell it fills), shared: Map(key -> key it is stored as a copy of),
//       dates: Map(key of a number shown as a date -> "2026-01-31", "" when it is only a time) }
//   parseSheet(xml, sheet, strings, book, state)   one sheet's rows, exported for the tests

import { key } from "./engine.js";
import { Shared, cellOf, columnLetters } from "./refs.js";

const td = new TextDecoder();

async function inflate(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

// The zip's directory: { part name: () => Promise(bytes) }.
function unzip(buffer) {
  const b = new Uint8Array(buffer);
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const requireRange = (offset, length) => {
    if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0
        || offset + length > b.length) throw new Error("damaged zip archive");
  };
  let eocd = -1;
  for (let i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
    if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) {
    // an OLE compound file: a password-protected workbook (Excel encrypts the whole package) or an old .xls
    if (b.length >= 8 && v.getUint32(0, false) === 0xd0cf11e0 && v.getUint32(4, false) === 0xa1b11ae1) {
      throw new Error("the file is password-protected or in the old .xls format: save it as .xlsx without a password");
    }
    throw new Error("not a zip file");
  }
  requireRange(eocd, 22);
  const long = (offset) => { requireRange(offset, 8); return Number(v.getBigUint64(offset, true)); };
  const disk = v.getUint16(eocd + 4, true);
  const directoryDisk = v.getUint16(eocd + 6, true);
  const entriesOnDisk = v.getUint16(eocd + 8, true);
  let count = v.getUint16(eocd + 10, true);
  let directorySize = v.getUint32(eocd + 12, true);
  let p = v.getUint32(eocd + 16, true);
  const commentLength = v.getUint16(eocd + 20, true);
  requireRange(eocd, 22 + commentLength);
  if (disk !== 0 || directoryDisk !== 0 || entriesOnDisk !== count) {
    throw new Error("multi-disk workbook archives are not supported");
  }
  if (count === 0xffff || directorySize === 0xffffffff || p === 0xffffffff) {      // ZIP64: the real figures are apart
    requireRange(eocd - 20, 20);
    const at = v.getUint32(eocd - 20, true) === 0x07064b50 ? long(eocd - 12) : -1;
    requireRange(at, 56);
    if (v.getUint32(at, true) !== 0x06064b50) throw new Error("damaged zip archive");
    count = long(at + 32); directorySize = long(at + 40); p = long(at + 48);
  }
  const directoryEnd = p + directorySize;
  requireRange(p, directorySize);
  if (directoryEnd > eocd) throw new Error("damaged zip archive");

  const files = Object.create(null);
  for (let k = 0; k < count; k++) {
    requireRange(p, 46);
    if (v.getUint32(p, true) !== 0x02014b50) throw new Error("damaged zip directory");
    const flags = v.getUint16(p + 8, true);
    const method = v.getUint16(p + 10, true);
    const checksum = v.getUint32(p + 16, true);
    let compressedSize = v.getUint32(p + 20, true);
    let expandedSize = v.getUint32(p + 24, true);
    const nameLen = v.getUint16(p + 28, true);
    const extraLen = v.getUint16(p + 30, true);
    const commentLen = v.getUint16(p + 32, true);
    const diskStart = v.getUint16(p + 34, true);
    let local = v.getUint32(p + 42, true);
    requireRange(p + 46, nameLen + extraLen + commentLen);
    if (diskStart !== 0) throw new Error("multi-disk workbook archives are not supported");
    for (let x = p + 46 + nameLen, end = x + extraLen; x + 4 <= end; x += 4 + v.getUint16(x + 2, true)) {
      if (v.getUint16(x, true) !== 1) continue;                  // the ZIP64 field: only the figures that did not fit
      let q = x + 4;
      if (expandedSize === 0xffffffff) { expandedSize = long(q); q += 8; }
      if (compressedSize === 0xffffffff) { compressedSize = long(q); q += 8; }
      if (local === 0xffffffff) local = long(q);
      break;
    }
    if (flags & 1) throw new Error("password-protected Excel files are not supported");
    // some writers use backslashes or a leading slash in part names; Excel reads them as /-separated paths
    const name = td.decode(b.subarray(p + 46, p + 46 + nameLen)).replaceAll("\\", "/").replace(/^\/+/, "");
    if (!name || Object.hasOwn(files, name)) throw new Error("duplicate or invalid zip entry");
    requireRange(local, 30);
    if (v.getUint32(local, true) !== 0x04034b50) throw new Error("damaged zip entry");
    const localNameLen = v.getUint16(local + 26, true);
    const localExtraLen = v.getUint16(local + 28, true);
    const dataStart = local + 30 + localNameLen + localExtraLen;
    requireRange(local + 30, localNameLen + localExtraLen);
    requireRange(dataStart, compressedSize);
    // the central directory names the entry; a local header that disagrees (seen in the wild) is not trusted
    const compressed = b.subarray(dataStart, dataStart + compressedSize);
    files[name] = async () => {
      let data;
      if (method === 0) data = compressed;
      else if (method === 8) {
        try { data = await inflate(compressed); }
        catch { throw new Error("damaged compressed data in workbook"); }
      } else throw new Error("unsupported compression method in workbook");
      if (data.length !== expandedSize || crc32(data) !== checksum) {
        throw new Error("damaged or incomplete zip entry");
      }
      return data;
    };
    p += 46 + nameLen + extraLen + commentLen;
  }
  if (p > directoryEnd) throw new Error("damaged zip directory");
  return files;
}

const CRC = new Uint32Array(256).map((_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
function crc32(bytes) {
  let c = 0xffffffff;
  for (const x of bytes) c = CRC[(c ^ x) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

const ENTITY = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const unescapeXml = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
  e[0] === "#" ? String.fromCodePoint(e[1].toLowerCase() === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10))
    : ENTITY[e] ?? m);
// The attributes of a tag, by local name: r:id is "id" here.
const ATTRIBUTE = /([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
function attributes(tag) {
  const out = {};
  for (const m of tag.matchAll(ATTRIBUTE)) {
    const v = m[2] ?? m[3];
    out[m[1]] = v.includes("&") ? unescapeXml(v) : v;
  }
  return out;
}
// Text as an XML parser gives it: CDATA kept as written, line ends normalised to \n, entities decoded.
export function xmlText(raw) {
  if (!raw.includes("&") && !raw.includes("\r") && !raw.includes("<")) return raw;
  return raw.replace(/\r\n?/g, "\n").split(/(<!\[CDATA\[[\s\S]*?\]\]>)/)
    .map((part, i) => (i % 2 ? part.slice(9, -3) : unescapeXml(part))).join("");
}
// The text of a string item: its runs, without the phonetic guides (rPh) East Asian files carry.
const textOf = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
  .map((m) => xmlText(m[1])).join("");

const newBook = () => ({ sheetNames: [], hidden: [], values: new Map(), formulas: new Map(), names: new Map(), tables: new Map(), spills: new Map(), shared: new Map(), dates: new Map() });
const ROW = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
const CELL = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
const FORMULA = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/;
const VALUE = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/;
const PLAIN = /^[A-Z]{1,3}\d+$/;

// The dates a workbook writes as numbers: which cell styles show one, by the rules excel_twin.workbook follows.
const DATE_FORMATS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]), DURATION = /\[(?:hh?|mm?|ss?)\]/i;
function dateStyles(xml) {
  const codes = new Map(), out = new Map();      // style -> "date" or "duration"
  for (const m of xml.matchAll(/<numFmt\b([^>]*)>/g)) { const a = attributes(m[1]), id = Number(a.numFmtId); if (!codes.has(id)) codes.set(id, a.formatCode ?? ""); }
  const own = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
  let n = 0;
  for (const m of own ? own[1].matchAll(/<xf\b([^>]*)>/g) : []) {
    const id = Number(attributes(m[1]).numFmtId ?? 0), code = (codes.get(id) || "").split(";")[0];
    if (code ? DURATION.test(code) : id === 46) out.set(String(n), "duration");
    else if (code ? /(?<![_\\])[dmhys]/i.test(code.replace(/".*?"|\[(?!hh?\]|mm?\]|ss?\])[^\]]*\]/g, "")) : DATE_FORMATS.has(id)) out.set(String(n), "date");
    n += 1;
  }
  return out;
}
function dateOf(v, kind, from1904) {             // null: no date stands for this number
  if (kind === "duration") return "";
  const day = Math.floor(v), ms = Math.round((v - day) * 86400000);
  if (v >= 0 && v < 1 && ms < 86400000) return "";
  const at = new Date((from1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) + (day + (v > 0 && v < 60 && !from1904 ? 1 : 0)) * 86400000 + ms);
  const year = at.getUTCFullYear();
  return year >= 1 && year <= 9999 ? `${String(year).padStart(4, "0")}-${String(at.getUTCMonth() + 1).padStart(2, "0")}-${String(at.getUTCDate()).padStart(2, "0")}` : null;
}

// state goes with a sheet read in pieces: the last row's number and the formulas its copies refer to.
export function parseSheet(xml, sheet, strings, book = newBook(), state = { row: 0, masters: new Map() }) {
  const { values, formulas } = book, head = key(sheet, "");
  for (const rm of xml.matchAll(ROW)) {
    // a cell without an address follows the one before it, and a row without a number follows the row before
    const r = Number(attributes(rm[1]).r);
    state.row = Number.isInteger(r) && r > 0 ? r : state.row + 1;
    let col = 0;
    if (!rm[2]) continue;
    for (const m of rm[2].matchAll(CELL)) {
      const a = attributes(m[1]), inner = m[2] ?? "";
      let ref = a.r;
      if (ref && !PLAIN.test(ref)) { ref = ref.replaceAll("$", "").toUpperCase(); if (!PLAIN.test(ref)) ref = ""; }
      if (ref) col = cellOf(ref)[0]; else ref = `${columnLetters(++col)}${state.row}`;
      if (!inner) continue;
      const k = head + ref, t = a.t ?? "n";
      const f = inner.includes("<f") ? FORMULA.exec(inner) : null;
      if (f) {
        let text = f[2] ? xmlText(f[2]) : "";
        if (text) text = `=${text}`;
        const kind = f[1] ? attributes(f[1]) : {};
        if (kind.t === "shared") {
          if (text) state.masters.set(kind.si, [k, new Shared(text, ref)]);
          else if (state.masters.has(kind.si)) {
            const [first, master] = state.masters.get(kind.si);
            text = master.at(ref);
            book.shared.set(k, first);
          }
        } else if (kind.t === "array" && text) {
          const last = (kind.ref ?? "").split(":").at(-1).replaceAll("$", "");
          if (last && last !== ref) book.spills.set(k, last);
        } else if (kind.t === "dataTable") text = "";             // a what-if table: Excel fills it, no formula to read
        // LibreOffice saves a typed TRUE or FALSE as =TRUE() or =FALSE(): a constant (_cells.BOOLEAN in Python)
        if (text && !/^=(TRUE|FALSE)\(\)$/i.test(text)) formulas.set(k, text);
      }
      if (t === "inlineStr" && inner.includes("<is")) { values.set(k, textOf(inner)); continue; }
      const v = VALUE.exec(inner);
      if (!v || v[1] === "") continue;
      const raw = xmlText(v[1]);
      if (t === "n") {
        const n = Number(raw), kind = Number.isNaN(n) ? undefined : state.styles?.get(a.s ?? "0");
        values.set(k, Number.isNaN(n) ? raw : n);
        const date = kind ? dateOf(n, kind, state.from1904) : null;
        if (date !== null) book.dates.set(k, date);
      }
      else if (t === "s") values.set(k, strings[Number(raw)] ?? "");
      else if (t === "b") values.set(k, /^\s*(1|true)\s*$/i.test(raw));
      else if (t === "d" && /^(?:\d{4}-\d\d-\d\d|\d\d:\d\d|P)/.test(raw)) { values.set(k, raw); book.dates.set(k, raw[4] === "-" ? raw.slice(0, 10) : ""); }
      else values.set(k, raw);                                   // text, an error, or an ISO 8601 date kept as text
    }
  }
  return book;
}

// Where a relationship's target lives: relative to the folder of the part that owns it, or from the package root.
function resolve(owner, target) {
  target = target.replaceAll("\\", "/");
  if (target.startsWith("/")) return target.replace(/^\/+/, "");
  const parts = owner.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop(); else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}
const relsOf = (part) => { const i = part.lastIndexOf("/"); return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`; };

// a prefixed vocabulary (<x:c>, used by some writers) reads like the default one
const plainTags = (xml) => (/<[A-Za-z_][\w.-]*:/.test(xml) ? xml.replace(/<(\/?)[A-Za-z_][\w.-]*:(?=[A-Za-z_])/g, "<$1") : xml);

// A part as text, in pieces cut after `end`: a sheet of a million rows does not fit in one string.
const PIECE = 1 << 24;
function* pieces(bytes, end) {
  const utf16 = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff);
  const decoder = new TextDecoder(!utf16 ? "utf-8" : bytes[0] === 0xff ? "utf-16le" : "utf-16be");
  let rest = "";
  for (let i = 0; i < bytes.length; i += PIECE) {
    const text = rest + decoder.decode(bytes.subarray(i, i + PIECE), { stream: i + PIECE < bytes.length });
    if (i + PIECE >= bytes.length) { yield plainTags(text); return; }
    const m = [...text.slice(-(1 << 20)).matchAll(end)].at(-1);
    const cut = m ? Math.max(text.length - (1 << 20), 0) + m.index + m[0].length : 0;
    if (cut) yield plainTags(text.slice(0, cut));
    rest = text.slice(cut);
  }
}

export async function readBook(buffer) {
  const files = unzip(buffer);
  // part names are case-insensitive in a package
  const lower = new Map(Object.keys(files).map((n) => [n.toLowerCase(), n]));
  const bytes = async (name) => { const n = lower.get(name.toLowerCase()); return n ? files[n]() : null; };
  const read = async (name) => { const b = await bytes(name); return b && [...pieces(b, />/g)].join(""); };
  const relations = async (part) => [...((await read(relsOf(part))) ?? "").matchAll(/<Relationship\b([^>]*)>/g)]
    .map((m) => attributes(m[1])).filter((a) => a.TargetMode !== "External")
    .map((a) => ({ id: a.Id, type: a.Type ?? "", target: resolve(part, a.Target ?? "") }));
  // the workbook is the package's office document; xl/workbook.xml is only the usual place
  const main = (await relations("")).find((r) => /\/officeDocument$/.test(r.type));
  const workbookPart = main ? main.target : "xl/workbook.xml";
  const xml = await read(workbookPart);
  if (!xml) throw new Error("not an Excel workbook (.xlsx)");
  const rels = await relations(workbookPart);
  const strings = [];
  const sst = await bytes(rels.find((r) => /\/sharedStrings$/.test(r.type))?.target ?? "xl/sharedStrings.xml");
  // a shared string's "_x005F_" escape is undone as openpyxl undoes it; other _xHHHH_ escapes stay as written
  if (sst) for (const piece of pieces(sst, /<\/(?:[\w.-]+:)?si>/g)) {
    for (const m of piece.matchAll(/<si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/si>)/g)) strings.push(textOf(m[1] ?? "").replaceAll("x005F_", ""));
  }
  const styles = dateStyles((await read(rels.find((r) => /\/styles$/.test(r.type))?.target ?? "xl/styles.xml")) ?? "");
  const from1904 = /<workbookPr\b[^>]*\bdate1904\s*=\s*["'](?:1|true)["']/.test(xml);
  const book = newBook(), listed = [];           // every sheet, chart sheets too: a local name counts them
  for (const m of xml.matchAll(/<sheet\b([^>]*)>/g)) {
    const a = attributes(m[1]), rel = rels.find((r) => r.id === a.id);
    listed.push(a.name ?? "");
    const data = a.name && rel && /(?:\/worksheet|acrosheet)$/.test(rel.type) ? await bytes(rel.target) : null;
    if (!data) continue;
    book.sheetNames.push(a.name);
    if (/hidden/i.test(a.state ?? "")) book.hidden.push(a.name);
    const state = { row: 0, masters: new Map(), styles, from1904 };
    for (const piece of pieces(data, /<\/(?:[\w.-]+:)?row>/g)) parseSheet(piece, a.name, strings, book, state);
    for (const r of await relations(rel.target)) if (/\/table$/.test(r.type)) addTable((await read(r.target)) ?? "", a.name, book);
  }
  for (const m of xml.matchAll(/<definedName\b([^>]*)>([^<]*)<\/definedName>/g)) {
    const a = attributes(m[1]);
    if (!a.name || a.name.startsWith("_xlnm.")) continue;        // Excel's own: print areas, filters
    const local = a.localSheetId !== undefined ? listed[Number(a.localSheetId)] : undefined;
    book.names.set((local !== undefined ? `${local}!` : "").toUpperCase() + a.name.toUpperCase(), xmlText(m[2]).trim());
  }
  return book;
}

function addTable(xml, sheet, book) {
  const head = /<table\b([^>]*)>/.exec(xml), a = head ? attributes(head[1]) : {};
  const m = /^([A-Z]{1,3}\d+)(?::([A-Z]{1,3}\d+))?$/.exec((a.ref ?? "").replaceAll("$", ""));
  if (!m) return;
  const [col1, row1] = cellOf(m[1]), [col2, row2] = cellOf(m[2] ?? m[1]);
  const table = { sheet: sheet.toUpperCase(), col1, row1, col2, row2, headers: Number(a.headerRowCount ?? 1), totals: Number(a.totalsRowCount ?? 0),
    columns: [...xml.matchAll(/<tableColumn\b([^>]*)>/g)].map((c) => (attributes(c[1]).name ?? "").toUpperCase()) };
  for (const name of [a.displayName, a.name]) if (name) book.tables.set(name.toUpperCase(), table);
}

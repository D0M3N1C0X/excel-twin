// Reads a workbook into two maps: the values a spreadsheet saved, and the formulas as written. Like design/xlsx.js
// (strumenti-design 1.1.1), whose zip reader is copied below unchanged, it runs in the page with no library and
// sends nothing anywhere; unlike it, it keeps the formulas, which the coverage needs, and expands shared formulas.
//
//   readBook(arrayBuffer) -> { sheetNames, hidden, values: Map(key -> value), formulas: Map(key -> "=..."),
//                              names: Map("NAME" | "SHEET!NAME" -> [area, ...]) }
//   parseSheet(xml, sheet, strings, values, formulas)   one sheet's XML, exported for the tests

import { columnLetters, columnNumber, key, references, shiftFormula } from "./engine.js";

const td = new TextDecoder();

async function inflate(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function unzip(buffer) {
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
  const disk = v.getUint16(eocd + 4, true);
  const directoryDisk = v.getUint16(eocd + 6, true);
  const entriesOnDisk = v.getUint16(eocd + 8, true);
  const count = v.getUint16(eocd + 10, true);
  const directorySize = v.getUint32(eocd + 12, true);
  let p = v.getUint32(eocd + 16, true);
  const commentLength = v.getUint16(eocd + 20, true);
  requireRange(eocd, 22 + commentLength);
  if (disk !== 0 || directoryDisk !== 0 || entriesOnDisk !== count) {
    throw new Error("multi-disk workbook archives are not supported");
  }
  if (count === 0xffff || directorySize === 0xffffffff || p === 0xffffffff) {
    throw new Error("ZIP64 workbook archives are not supported");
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
    const compressedSize = v.getUint32(p + 20, true);
    const expandedSize = v.getUint32(p + 24, true);
    const nameLen = v.getUint16(p + 28, true);
    const extraLen = v.getUint16(p + 30, true);
    const commentLen = v.getUint16(p + 32, true);
    const diskStart = v.getUint16(p + 34, true);
    const local = v.getUint32(p + 42, true);
    requireRange(p + 46, nameLen + extraLen + commentLen);
    if (diskStart !== 0) throw new Error("multi-disk workbook archives are not supported");
    if (compressedSize === 0xffffffff || expandedSize === 0xffffffff || local === 0xffffffff) {
      throw new Error("ZIP64 workbook archives are not supported");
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
    let data;
    if (method === 0) data = compressed;
    else if (method === 8) {
      try { data = await inflate(compressed); }
      catch { throw new Error("damaged compressed data in workbook"); }
    } else throw new Error("unsupported compression method in workbook");
    if (data.length !== expandedSize || crc32(data) !== checksum) {
      throw new Error("damaged or incomplete zip entry");
    }
    files[name] = data;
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
const attr = (tag, name) => { const m = tag.match(new RegExp(`\\s${name}="([^"]*)"`)); return m ? unescapeXml(m[1]) : null; };
// Text as an XML parser gives it: CDATA kept as written, line ends normalised to \n, entities decoded.
export function xmlText(raw) {
  return raw.replace(/\r\n?/g, "\n").split(/(<!\[CDATA\[[\s\S]*?\]\]>)/)
    .map((part, i) => (i % 2 ? part.slice(9, -3) : unescapeXml(part))).join("");
}
// The text of a string item: its runs, without the phonetic guides (rPh) East Asian files carry.
const textOf = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
  .map((m) => xmlText(m[1])).join("");

const ERROR_TYPE = "e";

export function parseSheet(xml, sheet, strings, values, formulas) {
  const shared = new Map();                     // si -> { text, col, row }
  // A cell without an r attribute follows the one before it, and a row without one follows the row before.
  let rowNumber = 0;
  for (const rm of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const r = Number(attr(`<x${rm[1]}>`, "r"));
    rowNumber = Number.isInteger(r) && r > 0 ? r : rowNumber + 1;
    let colNumber = 0;
  for (const m of (rm[2] ?? "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const tag = m[1], inner = m[2] ?? "";
    let ref = attr(tag, "r");
    const parts = ref && /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(ref.toUpperCase());
    if (parts) { ref = `${parts[1]}${parts[2]}`; colNumber = columnNumber(parts[1]); }
    else { colNumber += 1; ref = `${columnLetters(colNumber)}${rowNumber}`; }
    const t = attr(tag, "t") ?? "n";
    const k = key(sheet, ref);
    const f = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
    if (f) {
      let text = f[2] != null ? xmlText(f[2]) : "";
      const ftag = f[1];
      if (attr(ftag, "t") === "shared") {
        const si = attr(ftag, "si");
        const [, letters, row] = /^([A-Z]+)(\d+)$/.exec(ref);
        if (text) shared.set(si, { text, col: columnNumber(letters), row: Number(row) });
        else if (shared.has(si)) {
          const s = shared.get(si);
          text = shiftFormula(s.text, Number(row) - s.row, columnNumber(letters) - s.col);
        }
      }
      // LibreOffice saves a typed TRUE or FALSE as =TRUE() or =FALSE(): a constant (coverage.BOOLEAN in Python)
      if (text && !/^(TRUE|FALSE)\(\)$/i.test(text)) formulas.set(k, `=${text}`);
    }
    const v = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner);
    let value = null;
    if (t === "inlineStr") value = textOf(inner);
    else if (v) {
      const raw = xmlText(v[1]);
      if (t === "s") value = strings[Number(raw)] ?? "";
      else if (t === "b") value = raw === "1";
      else if (t === "str" || t === ERROR_TYPE || t === "d") value = raw;     // t="d": an ISO 8601 date, kept as text
      else if (raw !== "") { const n = Number(raw); value = Number.isNaN(n) ? raw : n; }
    }
    if (value !== null && (value !== "" || ["s", "str", "inlineStr"].includes(t))) values.set(k, value);
  }
  }
}

// Where a relationship's target lives: relative to the folder of the part that owns it, or from the package root.
function resolve(owner, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = owner.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop(); else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}
const relsOf = (part) => { const i = part.lastIndexOf("/"); return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`; };

export async function readBook(buffer) {
  const files = await unzip(buffer);
  // part names are case-insensitive in a package
  const lower = new Map(Object.keys(files).map((n) => [n.toLowerCase(), n]));
  // a prefixed vocabulary (<x:c>, used by some writers) reads like the default one
  const read = (name) => { const n = lower.get(name.toLowerCase()); return n ? td.decode(files[n]).replace(/<(\/?)[A-Za-z_][\w.-]*:(?=[A-Za-z_])/g, "<$1") : null; };
  const relations = (part) => [...(read(relsOf(part)) ?? "").matchAll(/<Relationship\b[^>]*>/g)]
    .map((m) => ({ id: attr(m[0], "Id"), type: attr(m[0], "Type") ?? "", target: attr(m[0], "Target") ?? "",
      external: attr(m[0], "TargetMode") === "External" }));
  // the workbook is the package's office document; xl/workbook.xml is only the usual place
  const main = relations("").find((r) => /\/officeDocument$/.test(r.type) && !r.external);
  const workbookPart = main ? resolve("", main.target) : "xl/workbook.xml";
  const book = read(workbookPart);
  if (!book) throw new Error("not an Excel workbook (.xlsx)");
  const rels = relations(workbookPart);
  const targets = new Map(rels.map((r) => [r.id, resolve(workbookPart, r.target)]));
  const strings = [];
  const sstRel = rels.find((r) => /\/sharedStrings$/.test(r.type));
  const sst = read(sstRel ? resolve(workbookPart, sstRel.target) : "xl/sharedStrings.xml");
  // a shared string's "_x005F_" escape is undone as openpyxl undoes it; other _xHHHH_ escapes stay as written
  if (sst) for (const m of sst.matchAll(/<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g)) strings.push(textOf(m[1]).replaceAll("x005F_", ""));
  const sheetNames = [], hidden = [], values = new Map(), formulas = new Map();
  for (const m of book.matchAll(/<sheet\b[^>]*>/g)) {
    // the relationship id is r:id, whatever prefix the file binds to the relationships namespace
    const name = attr(m[0], "name"), rid = attr(m[0], "r:id") ?? /\s[A-Za-z_][\w.-]*:id="([^"]*)"/.exec(m[0])?.[1];
    const target = targets.get(rid);
    if (!name || !target) continue;
    const xml = read(target);
    if (xml == null) continue;
    sheetNames.push(name);
    if (/hidden/.test(attr(m[0], "state") ?? "")) hidden.push(name);
    parseSheet(xml, name, strings, values, formulas);
  }
  return { sheetNames, hidden, values, formulas, names: definedNames(book) };
}

// The defined names that point at cells, as coverage.names_from_file reads them: Excel's own (_xlnm.) and names
// that are not references are left out; a name local to a sheet is keyed "SHEET!NAME".
export function definedNames(book) {
  const sheets = [...book.matchAll(/<sheet\b[^>]*>/g)].map((m) => attr(m[0], "name"));
  const out = new Map();
  for (const m of book.matchAll(/<definedName\b([^>]*)>([^<]*)<\/definedName>/g)) {
    const name = attr(`<x${m[1]}>`, "name");
    if (!name || name.startsWith("_xlnm.")) continue;
    const areas = references(unescapeXml(m[2]), "").filter((a) => a.sheet);
    if (!areas.length) continue;
    const local = attr(`<x${m[1]}>`, "localSheetId");
    const key = local != null && Number(local) < sheets.length
      ? `${sheets[Number(local)].toUpperCase()}!${name.toUpperCase()}` : name.toUpperCase();
    out.set(key, areas);
  }
  return out;
}

// Reads a workbook into two maps: the values a spreadsheet saved, and the formulas as written. Like design/xlsx.js
// (strumenti-design 1.1.1), whose zip reader is copied below unchanged, it runs in the page with no library and
// sends nothing anywhere; unlike it, it keeps the formulas, which the coverage needs, and expands shared formulas.
//
//   readBook(arrayBuffer) -> { sheetNames, hidden, values: Map(key -> value), formulas: Map(key -> "=..."),
//                              names: Map("NAME" | "SHEET!NAME" -> [area, ...]) }
//   parseSheet(xml, sheet, strings, values, formulas)   one sheet's XML, exported for the tests

import { columnNumber, key, references, shiftFormula } from "./engine.js";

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
  if (eocd < 0) throw new Error("not a zip file");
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
    const name = td.decode(b.subarray(p + 46, p + 46 + nameLen));
    if (!name || Object.hasOwn(files, name)) throw new Error("duplicate or invalid zip entry");
    requireRange(local, 30);
    if (v.getUint32(local, true) !== 0x04034b50) throw new Error("damaged zip entry");
    const localNameLen = v.getUint16(local + 26, true);
    const localExtraLen = v.getUint16(local + 28, true);
    const dataStart = local + 30 + localNameLen + localExtraLen;
    requireRange(local + 30, localNameLen + localExtraLen);
    requireRange(dataStart, compressedSize);
    const localName = td.decode(b.subarray(local + 30, local + 30 + localNameLen));
    if (localName !== name) throw new Error("damaged zip entry");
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
const textOf = (xml) => [...xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => unescapeXml(m[1])).join("");

const ERROR_TYPE = "e";

export function parseSheet(xml, sheet, strings, values, formulas) {
  const shared = new Map();                     // si -> { text, col, row }
  for (const m of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const tag = m[1], inner = m[2] ?? "";
    const ref = attr(tag, "r");
    if (!ref) continue;
    const t = attr(tag, "t") ?? "n";
    const k = key(sheet, ref);
    const f = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
    if (f) {
      let text = f[2] != null ? unescapeXml(f[2]) : "";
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
    const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
    let value = null;
    if (t === "inlineStr") value = textOf(inner);
    else if (v) {
      const raw = unescapeXml(v[1]);
      if (t === "s") value = strings[Number(raw)] ?? "";
      else if (t === "b") value = raw === "1";
      else if (t === "str" || t === ERROR_TYPE) value = raw;
      else if (raw !== "") value = Number(raw);
    }
    if (value !== null && value !== "") values.set(k, value);
    else if (value === "" && t === "str") values.set(k, "");
  }
}

export async function readBook(buffer) {
  const files = await unzip(buffer);
  const read = (name) => (files[name] ? td.decode(files[name]) : null);
  const book = read("xl/workbook.xml");
  if (!book) throw new Error("not an Excel workbook (.xlsx)");
  const rels = read("xl/_rels/workbook.xml.rels") ?? "";
  const targets = new Map();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) targets.set(attr(m[0], "Id"), attr(m[0], "Target"));
  const strings = [];
  const sst = read("xl/sharedStrings.xml");
  if (sst) for (const m of sst.matchAll(/<si>([\s\S]*?)<\/si>/g)) strings.push(textOf(m[1]));
  const sheetNames = [], hidden = [], values = new Map(), formulas = new Map();
  for (const m of book.matchAll(/<sheet\b[^>]*>/g)) {
    const name = attr(m[0], "name"), rid = attr(m[0], "r:id");
    let target = targets.get(rid);
    if (!name || !target) continue;
    target = target.replace(/^\//, "");
    if (!target.startsWith("xl/")) target = `xl/${target}`;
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

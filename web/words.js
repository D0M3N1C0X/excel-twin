// A formula in words, as excel_twin.words writes it: =ROUND(B5*C5,2) read as "Hours × Rate, rounded to 2 decimals".
//
// tree(formula, name) gives nested lists, with every reference replaced by the node name(m) returns for it, or null
// when the formula holds something the small grammar here does not know. say(node, words, lang) turns the tree into a
// sentence; `words` is words.json, the same file the Python package reads.

import { found, mask } from "./refs.js";

const W = "\\p{L}\\p{N}_", NAME_CHARS = `[\\p{L}_][${W}.]*`;
const STRING = /"((?:[^"]|"")*)"/y;
const NUMBER = /\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?/iy;
const WHOLE_NUMBER = /^(?:\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)$/i;
const CALL = new RegExp(`@?((?:_XLFN\\.|_XLWS\\.|_XLUDF\\.)*)(${NAME_CHARS})\\(`, "iuy");
const ERROR = /#(?:REF!|N\/A|NAME\?|VALUE!|DIV\/0!|NUM!|NULL!)/y;
const NAME = new RegExp(`@?(?:(?:'(?:[^']|'')+'|${NAME_CHARS})!)?(${NAME_CHARS})?(\\[)?`, "uy");
const COMPARE = ["<=", ">=", "<>", "=", "<", ">"];
const LEVELS = ["&", "+-", "*/", "^"];
const DEEP = 40;

class Unread extends Error {}
const at = (re, text, i) => { re.lastIndex = i; return re.exec(text); };

export function tree(formula, name) {
  const p = new Parser(formula, name);
  try {
    const [node, i] = p.compare(formula.startsWith("=") ? 1 : 0, 0);
    return i === formula.length ? node : null;
  } catch (e) {
    if (e instanceof Unread) return null;
    throw e;
  }
}

class Parser {
  constructor(text, name) {
    this.text = text; this.blank = mask(text); this.name = name;
    this.refs = new Map(found(text).map((m) => [m.start, m]));
  }

  char(i) { if (i >= this.text.length) throw new Unread(); return this.text[i]; }
  skip(i) { while (i < this.text.length && " \n\r\t".includes(this.text[i])) i++; return i; }

  compare(i, deep) {
    if (deep > DEEP) throw new Unread();
    let node, sign;
    [node, i] = this.chain(i, deep, 0);
    while ((sign = COMPARE.find((s) => this.text.startsWith(s, i)))) {
      let other;
      [other, i] = this.chain(i + sign.length, deep, 0);
      node = ["op", sign, node, other];
    }
    return [node, i];
  }

  chain(i, deep, level) {
    if (level === 4) return this.signed(i, deep);
    let node;
    [node, i] = this.chain(i, deep, level + 1);
    while (i < this.text.length && LEVELS[level].includes(this.text[i])) {
      const sign = this.text[i];
      let other;
      [other, i] = this.chain(i + 1, deep, level + 1);
      node = ["op", sign, node, other];
    }
    return [node, i];
  }

  signed(i, deep) {
    i = this.skip(i);
    const sign = this.char(i);
    let node;
    if (sign === "+" || sign === "-") {
      [node, i] = this.signed(i + 1, deep);
      return [sign === "-" ? ["neg", node] : node, i];
    }
    [node, i] = this.atom(i, deep);
    while (this.text[i] === "%") { node = ["pct", node]; i = this.skip(i + 1); }
    return [node, i];
  }

  atom(i, deep) {
    const text = this.text;
    let m;
    if (text[i] === "(") {
      let node;
      [node, i] = this.compare(i + 1, deep + 1);
      if (this.char(i) !== ")") throw new Unread();
      return [node, this.skip(i + 1)];
    }
    if ((m = this.refs.get(i))) return [this.name(m), this.end(m.end)];
    if ((m = at(STRING, text, i))) return [["text", m[1].replaceAll('""', '"')], this.end(i + m[0].length)];
    if ((m = at(NUMBER, text, i))) return [["num", m[0]], this.end(i + m[0].length)];
    if ((m = at(ERROR, text, i))) return [["name", m[0]], this.end(i + m[0].length)];
    if ((m = at(CALL, text, i))) return this.call(m[2].toUpperCase(), i + m[0].length, deep);
    m = at(NAME, text, i);
    if (!m || !m[0]) throw new Unread();
    const end = i + m[0].length;
    if (m[2]) {                                  // a table's column: Sales[Amount], [@Price]
      const close = this.blank.indexOf("]", end);
      if (close < 0) throw new Unread();
      const inside = text.slice(end, close).replace(/^@+/, "");
      const last = inside.replace(/^[[\]]+|[[\]]+$/g, "").split(/[[\]]+/).at(-1);
      return [["name", last.replace(/'(.)/gu, "$1").trim() || m[1] || inside], this.end(close + 1)];
    }
    if (!m[1]) throw new Unread();
    return [["name", m[1].replaceAll("_", " ").trim() || m[1]], this.end(end)];
  }

  // After a value: where the next sign is. Another value here would be an operator the grammar leaves out.
  end(i) {
    i = this.skip(i);
    if (i < this.text.length && !"+-*/^&=<>,)%".includes(this.text[i])) throw new Unread();
    return i;
  }

  call(name, i, deep) {
    const args = [];
    i = this.skip(i);
    if (this.char(i) === ")") return [["call", name], this.end(i + 1)];
    for (;;) {
      i = this.skip(i);
      let node = ["none"];
      if (!",)".includes(this.char(i))) [node, i] = this.compare(i, deep + 1);
      args.push(node);
      if (this.char(i) === ")") return [["call", name, ...args], this.end(i + 1)];
      if (this.text[i] !== ",") throw new Unread();
      i += 1;
    }
  }
}

// "a, b and c"
export const join = (parts, last) => (parts.length === 1 ? parts[0] : `${parts.slice(0, -1).join(", ")} ${last} ${parts.at(-1)}`);
// The template with {1}, {2}... replaced, all at once: a value that holds a brace stays as it is.
export const fill = (template, ...values) => template.replace(/\{(\d)\}/g, (_, n) => String(values[Number(n) - 1]));
export const number = (text, lang) => (lang === "it" ? text.replaceAll(".", ",") : text);

export function say(node, words, lang) {
  const text = told(node, words[lang], lang);
  return lang === "it" ? contracted(text) : text;
}

const ARTICLES = { "il ": "l ", "lo ": "llo ", "la ": "lla ", "i ": "i ", "gli ": "gli ", "le ": "lle ", "l'": "ll'" };
const STEMS = { di: "de", da: "da", a: "a", in: "ne" };
// Italian joins a preposition to the article after it (di le -> delle); what is in quotes stays as it is.
const contracted = (text) => text.split(/(“[^”]*”|"[^"]*")/).map((part) => (/^[“"]/.test(part) ? part
  : part.replace(new RegExp(`(?<![${W}])(di|da|a|in) (il |lo |la |i |gli |le |l')`, "gu"), (_, a, b) => STEMS[a] + ARTICLES[b]))).join("");

const has = (o, k) => Object.hasOwn(o, k);

// A part of a larger expression: in brackets when it is itself made of several words.
function operand(node, w, lang) {
  const text = told(node, w, lang);
  const plain = ["ref", "num", "text", "name", "none"].includes(node[0])
    || (node[0] === "call" && !has(w.calls, node[1]) && !has(w.round, node[1]) && !["SUBTOTAL", "AND", "OR"].includes(node[1]));
  return plain ? text : `(${text})`;
}

function told(node, w, lang) {
  const kind = node[0];
  if (kind === "ref") return place(node, w);
  if (kind === "num") return number(node[1], lang);
  if (kind === "text") return node[1] ? `"${node[1]}"` : w.empty;
  if (kind === "name") return node[1];
  if (kind === "none") return w.nothing;
  if (kind === "neg") return `−${operand(node[1], w, lang)}`;
  if (kind === "pct") return `${operand(node[1], w, lang)}%`;
  if (kind === "op") {
    const [, sign, a, b] = node;
    if (has(w.compare, sign)) return `${operand(a, w, lang)} ${w.compare[sign]} ${operand(b, w, lang)}`;
    // a chain of the same sign, or of + and −, needs no brackets on its left
    const same = { "+": "+-", "-": "+-", "*": "*", "&": "&" }[sign] ?? "";
    const product = (x) => "+-".includes(sign) && x[0] === "op" && "*/".includes(x[1]);
    const left = (a[0] === "op" && same.includes(a[1])) || product(a) ? told(a, w, lang) : operand(a, w, lang);
    const right = product(b) ? told(b, w, lang) : operand(b, w, lang);
    return `${left} ${w.signs[sign] ?? sign} ${right}`;
  }
  return called(node[1], node.slice(2), w, lang);
}

const SUBTOTALS = { 9: "SUM", 109: "SUM", 1: "AVERAGE", 101: "AVERAGE", 3: "COUNTA", 103: "COUNTA", 2: "COUNT", 102: "COUNT", 4: "MAX", 104: "MAX", 5: "MIN", 105: "MIN" };

function called(name, args, w, lang) {
  const said = args.map((a) => told(a, w, lang)), n = args.length;
  if (has(w.round, name) && n === 2) {
    const digits = args[1][0] === "num" ? args[1][1] : args[1][0] === "none" ? "0" : "";
    if (/^[0-6]$/.test(digits)) return fill(w.round[name][Math.min(Number(digits), 2)], said[0], digits);
  }
  if (name === "SUBTOTAL" && n === 2 && args[0][0] === "num" && has(SUBTOTALS, args[0][1])) return called(SUBTOTALS[args[0][1]], args.slice(1), w, lang);
  if (name === "INDEX" && (n === 2 || n === 3) && args[1][0] === "call" && args[1][1] === "MATCH" && args[1].length >= 4
    && (n === 2 || args[2][0] === "num" || args[2][0] === "none")) {
    const key = sought(args[1].slice(2), 2, w, lang);
    if (key) return fill(w.lookup, said[0], told(args[1][3], w, lang), key);
  }
  if ((name === "AND" || name === "OR") && n) {
    return join(args.map((a, i) => (a[0] === "call" && ["AND", "OR", "IF"].includes(a[1]) ? `(${said[i]})` : said[i])), name === "AND" ? w.and : w.or);
  }
  if (["SUMIFS", "AVERAGEIFS", "COUNTIFS", "MAXIFS", "MINIFS"].includes(name)) {
    const pairs = args.slice(name === "COUNTIFS" ? 0 : 1);
    if (pairs.length && pairs.length % 2 === 0) {
      const tests = [];
      for (let i = 0; i < pairs.length; i += 2) tests.push(test(pairs[i], pairs[i + 1], w, lang));
      return fill(w.calls[name], said[0], join(tests, w.and));
    }
  }
  if (["SUMIF", "AVERAGEIF", "COUNTIF"].includes(name) && n >= 2) return fill(w.calls[name], n > 2 ? said[2] : said[0], test(args[0], args[1], w, lang));
  const last = { VLOOKUP: 3, HLOOKUP: 3, MATCH: 2 }[name];
  if (last && n >= last) {
    const key = sought(args, last, w, lang);
    if (!key) return plain(name, args, said);
    said[0] = key;
  }
  // an IF as the condition or as the first answer goes in brackets; as the last answer, it reads on
  if (name === "IF") args.forEach((a, i) => { if (i < 2 && a[0] === "call" && a[1] === "IF") said[i] = `(${said[i]})`; });
  const how = has(w.calls, name) ? w.calls[name] : undefined;
  if (typeof how === "string" && how.includes("{*}") && n) return how.replace("{*}", () => join(said, w.and));
  if (how && typeof how === "object" && has(how, n)) return fill(how[n], ...said);
  if (n === 0 && has(w.alone, name)) return w.alone[name];
  return plain(name, args, said);
}

const plain = (name, args, said) => `${name}(${args.map((a, i) => (a[0] === "none" ? "" : said[i])).join("; ")})`;

// What a lookup looks for: the value itself, or the nearest one when the last argument is TRUE, 1, -1 or missing;
// "" when only the file knows, because that argument is itself computed.
function sought(args, mode, w, lang) {
  const key = told(args[0], w, lang), how = JSON.stringify(args[mode] ?? ["num", "1"]);
  if (['["num","0"]', '["name","FALSE"]', '["call","FALSE"]', '["none"]'].includes(how)) return key;
  if (['["num","1"]', '["name","TRUE"]', '["call","TRUE"]'].includes(how)) return fill(w.near[0], key);
  return how === '["neg",["num","1"]]' ? fill(w.near[1], key) : "";
}

// One condition of SUMIF and the like: the range, and the value or the comparison written as text (">5").
function test(where, what, w, lang) {
  let sign = "=", rest = what;
  if (what[0] === "text") {
    const written = COMPARE.find((s) => what[1].startsWith(s)) ?? "";
    rest = ["text", what[1].slice(written.length)];
    sign = written || "=";
    if (WHOLE_NUMBER.test(rest[1])) rest = ["num", rest[1]];
  } else if (what[0] === "op" && what[1] === "&" && what[2][0] === "text" && COMPARE.includes(what[2][1])) { sign = what[2][1]; rest = what[3]; }
  return `${told(where, w, lang)} ${w.compare[sign]} ${operand(rest, w, lang)}`;
}

// A reference: ["ref", how, text, sheet]. `how` is a label found on the sheet, plain cells, or a position.
function place([, how, text, sheet], w) {
  const out = has(w.places, how) ? fill(w.places[how], text) : text;
  return sheet ? fill(w.of, out, sheet) : out;
}

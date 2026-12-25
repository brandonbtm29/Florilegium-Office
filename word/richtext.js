// Formatted text as runs: [{text, i, b, sup, sub, sc, u}] (italic, bold, superscript, subscript, small caps,
// underline). citeproc-js gives HTML, Zotero stores RTF, and Word gets one run at a time.

export const FLAGS = ["i", "b", "sup", "sub", "sc", "u"];
const OFF = { i: false, b: false, sup: false, sub: false, sc: false, u: false };
const sameFormat = (a, b) => FLAGS.every((f) => Boolean(a[f]) === Boolean(b[f]));

// Neighbors with the same format become one run; empty runs go.
export function mergeRuns(runs) {
  const out = [];
  for (const r of runs) {
    if (!r.text) continue;
    const last = out[out.length - 1];
    if (last && sameFormat(last, r)) last.text += r.text; else out.push({ ...OFF, ...r });
  }
  return out;
}
export const plainText = (runs) => runs.map((r) => r.text).join("");
export function sameRuns(a, b) {
  return a.length === b.length && a.every((r, k) => r.text === b[k].text && sameFormat(r, b[k]));
}

const NAMED = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: "\u00a0" };
const decode = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (all, hex, dec, name) => (
  hex ? String.fromCodePoint(parseInt(hex, 16)) : dec ? String.fromCodePoint(Number(dec))
    : name in NAMED ? NAMED[name] : all));

// What an opening tag of citeproc-js changes.
function opened(tag, attrs, now) {
  const has = (rx) => rx.test(attrs);
  const out = { ...now };
  if (tag === "i" || tag === "em") out.i = true;
  if (tag === "b" || tag === "strong") out.b = true;
  if (tag === "sup") { out.sup = true; out.sub = false; }
  if (tag === "sub") { out.sub = true; out.sup = false; }
  if (tag !== "span") return out;
  if (has(/font-style:\s*(italic|oblique)/)) out.i = true;
  if (has(/font-style:\s*normal/)) out.i = false;
  if (has(/font-weight:\s*bold/)) out.b = true;
  if (has(/font-weight:\s*normal/)) out.b = false;
  if (has(/font-variant:\s*small-caps/)) out.sc = true;
  if (has(/font-variant:\s*normal/)) out.sc = false;
  if (has(/text-decoration:\s*underline/)) out.u = true;
  if (has(/text-decoration:\s*none/)) out.u = false;
  if (has(/baseline/)) { out.sup = false; out.sub = false; }
  return out;
}

// citeproc-js's HTML. A numbered style's entry is two columns, the number and the text: a tab goes between them, as
// Zotero writes it.
export function htmlRuns(html) {
  const s = String(html || "").trim().replace(/>\s*\n\s*/g, ">").replace(/\s*\n\s*</g, "<").replace(/\s*\n\s*/g, " ");
  const runs = [];
  const stack = [];
  let now = OFF;
  let pos = 0;
  const add = (text) => { if (text) runs.push({ ...now, text }); };
  for (const m of s.matchAll(/<(\/?)([a-z]+)([^>]*)>/gi)) {
    add(decode(s.slice(pos, m.index)));
    pos = m.index + m[0].length;
    const tag = m[2].toLowerCase();
    if (tag === "br") {
      add("\n");
    } else if (m[1]) {
      const open = stack.pop();
      if (open) { now = open.before; add(open.after); }
    } else {
      stack.push({ before: now, after: /csl-left-margin/.test(m[3]) ? "\t" : "" });
      if (/csl-(block|indent)/.test(m[3]) && runs.length) add("\n");
      now = opened(tag, m[3], now);
    }
  }
  add(decode(s.slice(pos)));
  return mergeRuns(runs);
}

// ------------------------------------------------------------------ RTF, the way citeproc-js writes it for Zotero
const rtfText = (t) => t.replace(/([\\{}])/g, "\\$1").replace(/[\u007f-\uffff]/g, (c) => `\\uc0\\u${c.charCodeAt(0)}{}`)
  .replace(/\t/g, "\\tab{}").replace(/\n/g, "\\line{}");

export function runsRtf(runs) {
  return runs.map((r) => {
    let t = rtfText(r.text);
    if (r.sup) t = `\\super ${t}\\nosupersub{}`;
    if (r.sub) t = `\\sub ${t}\\nosupersub{}`;
    if (r.u) t = `{\\ul{}${t}}`;
    if (r.sc) t = `{\\scaps ${t}}`;
    if (r.i) t = `{\\i{}${t}}`;
    if (r.b) t = `{\\b{}${t}}`;
    return t;
  }).join("");
}

const SYMBOLS = { tab: "\t", line: "\n", par: "\n", lquote: "\u2018", rquote: "\u2019", ldblquote: "\u201c",
  rdblquote: "\u201d", endash: "\u2013", emdash: "\u2014", bullet: "\u2022" };
const SWITCHES = { i: "i", b: "b", scaps: "sc", ul: "u", uldash: "u" };   // dashed: Zotero, for "not updated yet"
const NOT_TEXT = /^\{\\(\*|fonttbl|colortbl|stylesheet|info)/;

function groupEnd(s, i) {
  let depth = 0;
  for (; i < s.length; i++) {
    if (s[i] === "\\") i += 1;
    else if (s[i] === "{") depth += 1;
    else if (s[i] === "}" && --depth === 0) return i + 1;
  }
  return s.length;
}

// What Zotero stores for a citation or a hand-written list entry. Fonts, colors and the like are left out.
export function rtfRuns(rtf) {
  const s = String(rtf || "").replace(/[\r\n]/g, "");
  const runs = [];
  const stack = [];
  let now = OFF;
  let standIn = 1;                                     // \ucN: how many characters stand in for a \uN
  let skip = 0;
  const add = (text) => { if (skip > 0) skip -= 1; else runs.push({ ...now, text }); };
  let i = 0;
  while (i < s.length) {
    const c = s[i];
    if (c === "{") {
      if (NOT_TEXT.test(s.slice(i, i + 13))) { i = groupEnd(s, i); continue; }
      stack.push({ now, standIn });
      skip = 0; i += 1;
    } else if (c === "}") {
      if (stack.length) ({ now, standIn } = stack.pop());
      skip = 0; i += 1;
    } else if (c !== "\\") {
      add(c); i += 1;
    } else {
      const word = /^\\([a-z]+)(-?\d+)? ?/i.exec(s.slice(i, i + 40));
      const hex = /^\\'([0-9a-f]{2})/i.exec(s.slice(i, i + 4));
      if (hex) { add(String.fromCharCode(parseInt(hex[1], 16))); i += 4; continue; }
      if (!word) { add(s[i + 1] === "~" ? "\u00a0" : s[i + 1] || ""); i += 2; continue; }
      i += word[0].length;
      const [, name, number] = word;
      if (name === "u") {
        skip = 0;
        add(String.fromCharCode((Number(number) + 65536) % 65536));
        skip = standIn;
      } else if (name === "uc") standIn = Number(number);
      else if (name in SYMBOLS) add(SYMBOLS[name]);
      else if (name in SWITCHES) now = { ...now, [SWITCHES[name]]: number !== "0" };
      else if (name === "ulnone" || name === "ulclear") now = { ...now, u: false };
      else if (name === "super") now = { ...now, sup: true, sub: false };
      else if (name === "sub") now = { ...now, sub: true, sup: false };
      else if (name === "nosupersub") now = { ...now, sup: false, sub: false };
    }
  }
  return mergeRuns(runs);
}

// The same runs with no line break at the end of any of them: it goes to the front of the next one. Word on a Mac puts what
// is added after a break in front of it, and an entry that starts in italics would join the one before.
export function breaksFirst(runs) {
  const out = [];
  let held = "";
  for (const r of runs) {
    const text = held + r.text;
    held = /\n*$/.exec(text)[0];
    if (held.length < text.length) out.push({ ...r, text: text.slice(0, text.length - held.length) });
  }
  return out;
}

// The same text, however Word gives its line breaks back, whatever breaks come after it.
export function sameText(a, b) {
  const plain = (t) => String(t || "").replace(/\r\n|[\r\v]/g, "\n").replace(/\n+$/, "");
  return plain(a) === plain(b);
}

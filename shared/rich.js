// Formatted text without HTML: a list of pieces in reading order, such as
//   [{ t: "Water Res.", italic: true }, { t: " " }, { t: "2020", bold: true }]
// citeproc writes the marks below (cite.js); a document gets plain text plus the places to format (flatten).
// No Office here, so it can be tested.

export const FORMATS = ["italic", "bold", "sup", "sub"];

// Private-use characters around formatted text: OPEN, one letter for the format, the text, CLOSE. They never appear
// in a reference, and nothing in them needs escaping.
const OPEN = "\uE010";
const CLOSE = "\uE011";
const MARKS = {
  i: { italic: true }, n: { italic: false },
  b: { bold: true }, w: { bold: false },
  p: { sup: true, sub: false }, s: { sub: true, sup: false }, l: { sup: false, sub: false },
};
export const mark = (letter, text) => OPEN + letter + text + CLOSE;
export const unmarked = (text) => String(text == null ? "" : text).replace(/[\uE010\uE011]/g, "");

const alike = (a, b) => FORMATS.every((f) => Boolean(a[f]) === Boolean(b[f]));
const piece = (t, look) => {
  const p = { t };
  for (const f of FORMATS) if (look[f]) p[f] = true;
  return p;
};

export function fromMarked(marked) {
  const out = [];
  const stack = [{}];
  let text = "";
  const add = () => { if (text) out.push(piece(text, stack[stack.length - 1])); text = ""; };
  const s = String(marked == null ? "" : marked);
  for (let i = 0; i < s.length; i++) {
    if (s[i] === OPEN) {
      add();
      i += 1;
      stack.push({ ...stack[stack.length - 1], ...(MARKS[s[i]] || {}) });
    } else if (s[i] === CLOSE) {
      add();
      if (stack.length > 1) stack.pop();
    } else text += s[i];
  }
  add();
  return out;
}

export const asPieces = (x) => (Array.isArray(x) ? x : [{ t: String(x == null ? "" : x) }]);
export const plain = (pieces) => pieces.map((p) => p.t).join("");

// One line: runs of spaces and line breaks become one space, none at either end, neighbors of one look joined.
export function tidy(pieces) {
  const out = [];
  let space = true;                                          // drops spaces at the start
  for (const p of asPieces(pieces)) {
    let t = "";
    for (const c of p.t) {
      const isSpace = /\s/.test(c) && c !== "\u00A0" && c !== "\u202F";
      if (isSpace && space) continue;
      t += isSpace ? " " : c;
      space = isSpace;
    }
    if (!t) continue;
    const last = out[out.length - 1];
    if (last && alike(last, p)) last.t += t; else out.push(piece(t, p));
  }
  while (out.length && / $/.test(out[out.length - 1].t)) {
    const last = out[out.length - 1];
    last.t = last.t.replace(/ +$/, "");
    if (!last.t) out.pop();
  }
  return out;
}

// The pieces without their first `n` characters (a style's own "1. ").
export function withoutStart(pieces, n) {
  const out = [];
  for (const p of pieces) {
    if (n >= p.t.length) { n -= p.t.length; continue; }
    out.push(n ? { ...p, t: p.t.slice(n) } : p);
    n = 0;
  }
  return out;
}

const SUP = { "+": "⁺", "-": "⁻", "−": "⁻", "–": "⁻", "=": "⁼", "(": "⁽", ")": "⁾", n: "ⁿ", i: "ⁱ" };
const SUB = { "+": "₊", "-": "₋", "−": "₋", "–": "₋", "=": "₌", "(": "₍", ")": "₎" };
[..."⁰¹²³⁴⁵⁶⁷⁸⁹"].forEach((c, k) => { SUP[k] = c; });
[..."₀₁₂₃₄₅₆₇₈₉"].forEach((c, k) => { SUB[k] = c; });

// "2" as "₂", for programs that can't lower text. Text with a character that has no such form stays as it is.
export function scriptText(t, kind) {
  const map = kind === "sup" ? SUP : SUB;
  const out = [...t].map((c) => map[c] || (/\s/.test(c) ? c : ""));
  return out.every(Boolean) ? out.join("") : t;
}

// Lines of pieces as one plain text (lines joined with "\n") and the runs that cover it:
// {text, runs: [{start, length, italic, bold, sup, sub}]}. A run never crosses a line break. `scripts` false: the
// program has no superscript or subscript, so Unicode characters stand in where they exist.
export function flatten(lines, { scripts = true } = {}) {
  let text = "";
  const runs = [];
  lines.forEach((line, k) => {
    if (k) text += "\n";
    for (const p of tidy(line)) {
      const t = scripts ? p.t : p.sup ? scriptText(p.t, "sup") : p.sub ? scriptText(p.t, "sub") : p.t;
      const run = { start: text.length, length: t.length, italic: Boolean(p.italic), bold: Boolean(p.bold),
        sup: scripts && Boolean(p.sup), sub: scripts && Boolean(p.sub) };
      const last = runs[runs.length - 1];
      if (last && last.start + last.length === run.start && alike(last, run)) last.length += run.length; else runs.push(run);
      text += t;
    }
  });
  return { text, runs };
}

// A short fingerprint of what is formatted where, to remember that a text box has it.
export function signature(runs) {
  let h = 0x811c9dc5;
  const s = runs.filter((r) => FORMATS.some((f) => r[f]))
    .map((r) => `${r.start}+${r.length}${FORMATS.map((f) => (r[f] ? 1 : 0)).join("")}`).join(";");
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 0x01000193) >>> 0;
  return `1-${h.toString(36)}`;
}

// The runs for a text as the program gives it back, whose line breaks can be two characters long.
export function placeRuns(actual, runs) {
  const s = String(actual || "");
  if (!s.includes("\r\n")) return runs;
  const shift = [];
  let extra = 0;
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "\r" && s[i + 1] === "\n") { extra += 1; continue; }
    shift.push(extra);
  }
  return runs.map((r) => {
    const at = shift[r.start] || 0;
    return { ...r, start: r.start + at, length: r.length + (shift[r.start + r.length - 1] ?? at) - at };     // one can go over a break
  });
}

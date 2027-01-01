// How wide a line comes out, and a long title cut so that its reference keeps to one line. No Office here, so it can be
// tested. PowerPoint doesn't tell an add-in how wide text is, and the page the add-in runs in often has other fonts than
// PowerPoint does, so the widths are looked up here. They are close, not exact: a line that is still too long wraps.

import { asPieces, plain, tidy } from "./rich.js?v=0.8.0";

// The widths of the characters from " " to "~", in thousandths of the letter size, of the regular face. Calibri as in
// Carlito and Arial as in Liberation Sans, the free fonts made to the same measures.
const CALIBRI = [226, 326, 401, 498, 507, 715, 682, 221, 303, 303, 498, 498, 250, 306, 252, 386, 507, 507, 507, 507, 507, 507,
  507, 507, 507, 507, 268, 268, 498, 498, 498, 463, 894, 579, 544, 533, 615, 488, 459, 631, 623, 252, 319, 520, 420, 855, 646,
  662, 517, 673, 543, 459, 487, 642, 567, 890, 519, 487, 468, 307, 386, 307, 498, 498, 291, 479, 525, 423, 525, 498, 305, 471,
  525, 229, 239, 455, 229, 799, 525, 527, 525, 525, 349, 391, 335, 525, 452, 715, 433, 453, 395, 314, 460, 314, 498];
const ARIAL = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556,
  556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722,
  778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556,
  556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584];

// What a font is measured with. One that isn't known counts as a little wider than Arial: a title cut a word early does
// less harm than a line that wraps.
function measuresOf(font) {
  if (/calibri|carlito/i.test(font)) return { widths: CALIBRI, bold: 1.03, all: 1 };
  if (/^(arial|helvetica|liberation sans)( neue)?$/i.test(font)) return { widths: ARIAL, bold: 1.08, all: 1 };
  return { widths: ARIAL, bold: 1.08, all: /verdana/i.test(font) ? 1.18 : 1.04 };
}

function charWidth(c, widths) {
  const code = c.codePointAt(0);
  if (code >= 32 && code < 127) return widths[code - 32];
  if (/[\p{M}\u200B-\u200D\u2060\uFEFF]/u.test(c)) return 0;
  if (/\s/.test(c)) return widths[0];
  if (/[’‘]/.test(c)) return widths[7];
  if (/[–−]/.test(c)) return widths[16];
  if (/[—…™‰ÆŒ\u2190-\u21FF]/.test(c)) return 1000;           // and arrows
  if (/[¹²³\u2070-\u2079\u2080-\u2089]/.test(c)) return widths[16] * 0.67;       // "₂" as a character of its own
  if (/[\u1100-\u11FF\u2E80-\uD7AF\uF900-\uFAFF\uFF00-\uFF60\u{20000}-\u{3FFFF}]/u.test(c)) return 1000;
  const base = c.normalize("NFD").codePointAt(0);            // "é" is as wide as "e"
  return base >= 32 && base < 127 ? widths[base - 32] : 600;
}

// The width of some pieces (rich.js) in points. `size`: the letter size; `font`: its name, if known.
export function widthOf(pieces, { size, font = "" }) {
  const { widths, bold, all } = measuresOf(String(font || ""));
  let sum = 0;
  for (const p of asPieces(pieces)) {
    let w = 0;
    for (const c of p.t) w += charWidth(c, widths);
    sum += w * (p.bold ? bold : 1) * (p.sup || p.sub ? 0.67 : 1);
  }
  return (sum * all * size) / 1000;
}

// How many lines some pieces take in a box where a line has `room` points.
export function lineCount(pieces, room, look) {
  let lines = 1;
  let used = 0;
  const space = widthOf(" ", look);
  for (const word of wordsOf(asPieces(pieces))) {
    const w = widthOf(word, look);
    if (used && used + space + w > room) { lines += 1; used = w; } else used += (used ? space : 0) + w;
    if (room > 0 && used > room) {                           // a long web address goes on inside the word
      const more = Math.ceil(used / room) - 1;
      lines += more;
      used -= more * room;
    }
  }
  return lines;
}

// The words of some pieces, each a list of pieces.
function wordsOf(pieces) {
  const out = [[]];
  for (const p of pieces) {
    p.t.split(/[ \n]+/).forEach((t, i) => {
      if (i) out.push([]);
      if (t) out[out.length - 1].push({ ...p, t });
    });
  }
  return out.filter((w) => w.length);
}

// The part of some pieces from character `from` to `to`.
export function slicePieces(pieces, from, to = Infinity) {
  const out = [];
  let at = 0;
  for (const p of pieces) {
    const t = p.t.slice(Math.max(0, from - at), Math.max(0, to - at));
    if (t) out.push({ ...p, t });
    at += p.t.length;
  }
  return out;
}

// ------------------------------------------------------------------ cutting a title
// A formatted reference doesn't say where its title is. So it is formatted a second time with one character in the title's
// place, and what stands around that character stands around the title too.
const HOLDER = "\uA66E";                                     // "ꙮ", a letter from one old manuscript: cite.js takes a line without letters for empty

export const withoutTitles = (items) => Object.fromEntries(Object.entries(items)
  .map(([id, item]) => [id, item && item.title ? { ...item, title: HOLDER } : item]));

// Where the title is in a line: [from, to], or null. `held`: the same reference from withoutTitles. Both are tidy.
export function titlePlace(line, held) {
  const text = plain(line);
  const around = plain(held);
  const from = around.indexOf(HOLDER);
  if (from < 0 || around.indexOf(HOLDER, from + 1) >= 0 || !text.startsWith(around.slice(0, from))) return null;
  let rest = around.slice(from + 1);
  if (!text.endsWith(rest)) rest = rest.replace(/^[.,;:]/, "");      // a title's own "?" takes the place of the style's "."
  const to = text.length - rest.length;
  return text.endsWith(rest) && to > from ? [from, to] : null;
}

const LEAST = 3;                                             // words of a title that must stay
const SMALL = /[\s([](a|an|and|as|at|by|for|from|in|into|of|on|or|the|to|via|with)$/i;       // no title is cut behind one of these

// The line with its title cut at a word, "Sorption of organic dyes on… Water Res. 2020", so that it is no wider than
// `room` points. As it was where it fits already, or where so little of the title would be left that it can as well wrap.
export function cutTitle(line, [from, to], room, look) {
  if (widthOf(line, look) <= room) return line;
  const text = plain(line);
  const after = slicePieces(line, text[to] === "." ? to + 1 : to);
  const ends = [...text.slice(from, to).matchAll(/\s+/g)].map((m) => from + m.index);
  for (let n = ends.length - 1; n >= LEAST - 1; n--) {
    const kept = text.slice(from, ends[n]).replace(/[\s.,;:([{\-–—]+$/, "");
    if (SMALL.test(kept)) continue;
    const end = from + kept.length;
    const cut = tidy([...slicePieces(line, 0, end), { t: "…" }, ...after]);
    if (widthOf(cut, look) <= room) return cut;
  }
  return line;
}

// The sources at the foot of a slide, for a slide style that puts no marks in the text. There the lines in the box are
// the citations: a tag on the box (SOURCES) says which paper each line stands for and what it said, and the box is read
// again after people have edited it. No Office here, so it can be tested.
//
// - A line that is gone, or a box, is a citation taken out. It is reported, never put back.
// - Words the person adds stay: lines of their own, and words around a reference, such as "Figure from: ".
// - A line changed inside is written again, and that is reported.
// - A box copied to another slide brings its tag, and a line copied into another such box is known by its text.
// - Lines stay in the order the person gives them. New ones go to the end.

import { flatten, tidy } from "./rich.js?v=0.8.0";

export const SOURCES = "FLOR_SOURCES";                       // shape: [[ID, text of its line], ...] (JSON)
export const LINES = "FLOR_LINES";                           // presentation: the same, for all boxes as the last Refresh left them
export const PLACE = "FLOR_PLACE";                           // shape: where Refresh has put the box, see parsePlace

// The tag's value for the lines [{id, text}] of a box, and back. null: no tag, because nothing is left in the box. One that
// has only the person's words left stays the slide's box ("[]").
export const footTag = (lines, text = "") => (lines.length || even(text) ? JSON.stringify(lines.map((l) => [l.id, l.text])) : null);
export function parseFoot(value) {
  try {
    const v = JSON.parse(value || "[]");
    return (Array.isArray(v) ? v : []).filter((x) => Array.isArray(x) && x[0] && typeof x[1] === "string" && x[1])
      .map(([id, text]) => ({ id: String(id), text }));
  } catch { return []; }
}

// "501 450.6 465": the lower edge in points, and the upper ones it has had with it, the last one first. PowerPoint moves only the
// lower edge when the text gets longer, so a box that still has the first of them wasn't moved by hand, whatever was typed. With
// another one an Undo may have stopped halfway. {low, tops} or null.
export function parsePlace(value) {
  const [low, ...tops] = String(value || "").split(" ").map(Number);
  return value && tops.length && [low, ...tops].every(Number.isFinite) ? { low, tops } : null;
}
export const isInPlace = (place, top) => Boolean(place) && place.tops.some((t) => Math.abs(t - top) < 0.75);
export function placeTag(had, top, low) {
  const near = (a, b) => Math.abs(a - b) < 0.75;
  const isSame = Boolean(had) && near(had.low, low);
  const tops = [top, ...(isSame ? had.tops : [])].filter((t, i, all) => all.findIndex((x) => near(x, t)) === i);
  return [isSame ? had.low : low, ...tops].slice(0, 5).map((n) => Math.round(n * 10) / 10).join(" ");
}

const BREAKS = /\r\n|[\r\n\v]/g;                            // PowerPoint gives a line break back in any of these ways
const even = (s) => String(s || "").replace(/\s+/g, " ").trim();
const kind = (c) => (c === undefined ? 0 : /\p{L}/u.test(c) ? 1 : /\p{N}/u.test(c) ? 2 : 0);
const glued = (a, b) => kind(a) > 0 && kind(a) === kind(b);  // "115678Lee" is two words: Backspace joins lines like that
const wordsIn = (s) => [...s.matchAll(/\p{L}+|\p{N}+/gu)].map((m) => ({ word: m[0].toLowerCase(), from: m.index, to: m.index + m[0].length }));

// The paragraphs of a text: [{from, to, text}].
function paragraphs(text) {
  const out = [];
  let from = 0;
  for (const m of text.matchAll(BREAKS)) {
    out.push({ from, to: m.index, text: text.slice(from, m.index) });
    from = m.index + m[0].length;
  }
  out.push({ from, to: text.length, text: text.slice(from) });
  return out;
}

// Where `want` (even) stands in `text` as words of their own, however the spaces have changed: [from, to] or null.
function placeOf(text, want) {
  let flat = "";
  const at = [];                                             // flat[i] is text[at[i]]
  for (let i = 0; i < text.length; i++) {
    const space = /\s/.test(text[i]);
    if (space && (!flat || flat.endsWith(" "))) continue;
    flat += space ? " " : text[i];
    at.push(i);
  }
  for (let i = flat.indexOf(want); want && i >= 0; i = flat.indexOf(want, i + 1)) {
    const end = i + want.length;
    if (!glued(flat[i - 1], want[0]) && !glued(want[want.length - 1], flat[end])) return [at[i], at[end - 1] + 1];
  }
  return null;
}

// How much of a line is left in `t`: 1 for all its words and no others, 0 for none.
function likeness(t, want) {
  const theirs = wordsIn(t).map((w) => w.word);
  const mine = wordsIn(want).map((w) => w.word);
  const left = mine.slice();
  const both = theirs.filter((w) => { const i = left.indexOf(w); if (i >= 0) left.splice(i, 1); return i >= 0; }).length;
  return both < Math.min(3, mine.length) ? 0 : (2 * both) / (theirs.length + mine.length);
}
const ALIKE = 0.55;

// Another paper by the same people, in much the same words: some other words and other numbers (volume, pages) at once.
function another(t, want) {
  const [theirs, mine] = [t, want].map((x) => wordsIn(x).map((w) => w.word));
  const only = (a, b, re) => a.filter((w) => re.test(w) && !b.includes(w)).length;
  return [[/^\p{N}/u, 2], [/^\p{L}/u, 1]].every(([re, n]) => only(theirs, mine, re) >= n && only(mine, theirs, re) >= n);
}

// Whether a word can be the other, mistyped or corrected: "Mueller" for "Müller", "53" for "52".
function kin(a, b) {
  if (kind(a[0]) === 2 && kind(b[0]) === 2) return true;
  let row = [...b].map((_c, i) => i + 1);
  [...a].forEach((c, i) => {
    let [left, corner] = [i + 1, i];
    row = row.map((up, j) => { left = Math.min(up + 1, left + 1, corner + (c === b[j] ? 0 : 1)); corner = up; return left; });
  });
  return row[row.length - 1] <= Math.max(a.length, b.length) / 3;
}

// What is left of the line `want` in `t`: [from, to]. The line's words are laid along those of the text where they fit best;
// what comes before and after is the person's. Points: 3 for the same word, 1 for one that can be it, less than nothing for
// another word in its place, a word that is gone, and one that came between.
function changedPlace(t, want) {
  const mine = wordsIn(want);
  const theirs = wordsIn(t);
  const points = (a, b) => (a === b ? 3 : kin(a, b) ? 1 : kind(a[0]) === kind(b[0]) ? -0.4 : -9);
  let row = [...theirs, null].map((_w, j) => ({ score: 0, from: j }));       // row[j]: up to their word j, from their word `from`
  for (const { word } of mine) {
    const next = [];
    row.forEach((gone, j) => {
      let best = { ...gone, score: gone.score - 0.5 };
      const put = j && { ...row[j - 1], score: row[j - 1].score + points(theirs[j - 1].word, word) };
      const between = j && { ...next[j - 1], score: next[j - 1].score - 1.5 };
      if (put && put.score > best.score) best = put;
      if (between && between.score > best.score) best = between;
      next.push(best);
    });
    row = next;
  }
  let end = row.reduce((best, r, j) => (r.score > row[best].score ? j : best), 0);
  let first = row[end].from;
  while (first < end - 1 && theirs[first].word !== mine[0].word && /^\s*:/.test(t.slice(theirs[first].to))) first += 1;      // "Figure from:"
  if (first >= end) [first, end] = [0, theirs.length];
  let [from, to] = [theirs[first].from, theirs[end - 1].to];
  const [head, tail] = [want.slice(0, mine[0].from), want.slice(mine[mine.length - 1].to)];
  if (head && t.slice(0, from).endsWith(head)) from -= head.length;
  if (tail && t.startsWith(tail, to)) to += tail.length;
  if (/^\s*[,.;][\s,.;]*$/.test(t.slice(0, from))) from = 0;         // left over from a first or last word that was deleted
  if (/^\s*[,.;–-][\s,.;–-]*$/.test(t.slice(to))) to = t.length;
  return [from, to];
}

// The part of a row where a line stands becomes three: before it, the line, after it.
function split(row, i, [from, to], line, changed) {
  const { own } = row.parts[i];
  const parts = [{ own: own.slice(0, from) }, { id: line.id, was: own.slice(from, to), text: line.text, changed }, { own: own.slice(to) }];
  row.parts.splice(i, 1, ...parts.filter((p) => p.id || p.own));
}

// Whether a short line, such as a web page's title, may just happen to stand in the person's words: not at their start, nor
// after a colon.
function byChance(own, want) {
  const t = even(own);
  return wordsIn(want).length < 8 && !/(^|: )$/.test(t.slice(0, t.indexOf(want)));
}

// Finds a line in what is the person's own so far. `not(own)`: where it isn't one.
function look(row, line, not) {
  for (let i = 0; i < row.parts.length; i++) {
    const place = row.parts[i].id ? null : placeOf(row.parts[i].own, line.want);
    if (place && !not(row.parts[i].own)) { split(row, i, place, line, false); return true; }
  }
  return false;
}

// Reads a box again. `lines`: what its tag says, [{id, text}]; `elsewhere`: the lines of the other boxes in the file.
// Returns:
//   rows     [{from, to, parts}] its paragraphs in order. A part is {own: text} or {id, was, text, changed}: `was`: what the
//            box says now, `text`: what the line said before, `changed`: by hand
//   dropped  [{id, text}] papers that no line cites any more
export function readFoot(text, lines = [], elsewhere = []) {
  const s = String(text || "");
  let rows = paragraphs(s).map((p) => ({ from: p.from, to: p.to, parts: [{ own: p.text }] }));
  const free = lines.map((l, k) => ({ ...l, k, want: even(l.text) })).filter((l) => l.want);
  const found = new Set();
  if (rows.length === free.length && rows.every((r, i) => even(r.parts[0].own) === free[i].want)) elsewhere = [];      // as it was: the usual case

  // 1. Lines as they were, the longest first. Two records of one paper have equal lines: those go by their order, and a copy
  // too many belongs to the last. A line that also stands in a longer one, such as the title of a page that a paper has as
  // well, waits until the longer ones are found, also those changed by hand.
  const known = [...free, ...elsewhere.map((l) => ({ ...l, k: null, want: even(l.text) })).filter((l) => l.want)];
  const byText = new Map();
  for (const l of known) byText.set(l.want, [...(byText.get(l.want) || []), l]);
  const texts = [...byText.keys()].sort((a, b) => b.length - a.length);
  const findAll = (early) => {
    for (const want of texts) {
      const same = byText.get(want).filter((l) => l.k !== null);
      const queue = same.length ? same.filter((l) => !found.has(l.k)) : byText.get(want).slice(0, 1);
      const longer = texts.filter((t) => t !== want && t.includes(want));
      const not = (own) => even(own) !== want && ((!same.length && byChance(own, want))
        || longer.some((t) => early || likeness(own, t) >= Math.max(ALIKE, likeness(own, want))));
      for (const row of rows) {
        while (look(row, queue[0] || same[same.length - 1], not)) { if (queue[0] && queue[0].k !== null) found.add(queue.shift().k); }
      }
    }
  };
  findAll(true);

  // Two or three paragraphs as one, if they hold no paper yet: a line broken by hand.
  const joined = (k, n) => {
    const some = rows.slice(k, k + n);
    if (some.length < n || some.some((r) => r.parts.length !== 1 || r.parts[0].id || !even(r.parts[0].own))) return null;
    const [from, to] = [some[0].from, some[n - 1].to];
    return { from, to, parts: [{ own: s.slice(from, to) }], first: some[0].to - from, last: some[n - 1].from - from };
  };
  const put = (k, n, row) => { rows = [...rows.slice(0, k), { from: row.from, to: row.to, parts: row.parts }, ...rows.slice(k + n)]; };

  // 2. Lines broken in two or three are one again.
  for (let n = 2; n <= 3; n++) {
    for (let k = 0; k + n <= rows.length; k++) {
      const row = joined(k, n);
      const whole = row && free.find((l) => {
        const place = found.has(l.k) ? null : placeOf(row.parts[0].own, l.want);
        return place && place[0] <= row.first && place[1] > row.last;
      });
      if (!whole) continue;
      look(row, whole, () => false);
      found.add(whole.k);
      put(k, n, row);
    }
  }

  // 3. Lines changed inside, the surest first; broken as well, if that is surer. Not where the text is more like a paper
  // from another box.
  const others = elsewhere.filter((l) => !lines.some((x) => x.id === l.id)).map((l) => even(l.text));
  for (;;) {
    let best = { score: 0 };
    const open = free.filter((l) => !found.has(l.k));
    for (let k = 0; open.length && k < rows.length; k++) {
      for (let n = 1; n <= 3; n++) {
        const row = n === 1 ? rows[k] : joined(k, n);
        for (const part of (row ? row.parts : []).filter((p) => p.own)) {
          for (const line of open) {
            const score = likeness(part.own, line.want);
            if (score >= ALIKE && (score > best.score || (score === best.score && n < best.n)) && !another(part.own, line.want)
              && !others.some((o) => likeness(part.own, o) > score)) best = { row, part, line, score, k, n };
          }
        }
      }
    }
    if (!best.score) break;
    split(best.row, best.row.parts.indexOf(best.part), changedPlace(best.part.own, best.line.want), best.line, true);
    found.add(best.line.k);
    put(best.k, best.n, best.row);
  }
  findAll(false);

  const cited = footIds({ rows });
  return { rows, dropped: free.filter((l) => !found.has(l.k) && !cited.includes(l.id)).map(({ id, text: t }) => ({ id, text: t })) };
}

// The papers a box cites, in the order of its lines.
export const footIds = ({ rows }) => [...new Set(rows.flatMap((r) => r.parts.filter((p) => p.id).map((p) => p.id)))];

// Its lines, as they were before anybody changed them.
export const footLines = ({ rows }) => rows.flatMap((r) => r.parts.filter((p) => p.id).map(({ id, text }) => ({ id, text })));

// What Refresh writes in a box. `read`: from readFoot; `add`: papers to cite as well; `entry(id, own)`: the pieces of
// (rich.js) a paper's line, null where its data is missing (its line stays as it is then), `own`: the person's words that
// share the line, or null where it shares it with other papers, so there is no use in making it fit. `said(id)`: what stands
// for a new paper without data. Returns:
//   edits    [{index, length, text}] last one first, for the text as it is now; none: nothing to write
//   text     the box after that, with "\n" between its lines ("": nothing is left)
//   lines    [{id, text}] for the tag
//   runs     italics and bold (flatten) of the papers' own words in `text`; the person's words keep their look
//   repairs  [{kind: "dropped" or "restored", ids, was, now}]
//   rows     [{from, text}] the paragraphs that stay, as they will be; `from`: where each starts now
export function writeFoot(text, read, { add = [], entry, scripts = true, said = () => "" }) {
  const s = String(text || "");
  const line = (part, own) => {
    const pieces = entry(part.id, own);
    return pieces ? flatten([tidy(pieces)], { scripts }) : { text: part.text || said(part.id), runs: null };
  };
  const back = (id) => add.includes(id) && Boolean(entry(id, ""));      // taken out and cited again at once
  const repairs = read.dropped.filter((d, i, all) => !back(d.id) && all.findIndex((x) => x.id === d.id) === i)
    .map((d) => ({ kind: "dropped", ids: [d.id], was: d.text }));
  const cited = footIds(read);
  let fresh = [...new Set(add)].filter((id) => !cited.includes(id)).map((id) => ({ id, ...line({ id, text: "" }, "") })).filter((l) => l.text);
  const old = read.rows.map((r) => ({ ...r, parts: r.parts.slice() }));
  fresh = fresh.filter((l) => {                              // the person has typed it already
    const want = even(l.text);
    return !old.some((row) => look(row, { ...l, want }, (own) => byChance(own, want)));
  });

  const lines = [];                                          // a paper can have two: a title can be cut in two ways
  const tell = (id, t) => { if (!lines.some((l) => l.id === id && l.text === t)) lines.push({ id, text: t }); };
  const correct = (p, now) => {                              // as the style has it without words beside it: an Undo has brought that back
    if (p.changed && even(p.was) !== even(line(p, "").text)) repairs.push({ kind: "restored", ids: [p.id], was: even(p.was), now });
  };
  const bare = new Set();                                    // papers that have a line to themselves
  const rows = [];
  for (const row of old) {
    const papers = row.parts.filter((p) => p.id);
    const own = row.parts.filter((p) => !p.id).map((p) => p.own).join("");
    if (!papers.length && !even(own)) continue;              // an empty line, such as a deleted one leaves behind
    if (papers.length === 1 && !even(own)) {
      if (bare.has(papers[0].id)) {                          // the same line twice
        correct(papers[0], line(papers[0], own).text);
        continue;
      }
      bare.add(papers[0].id);
    }
    const parts = row.parts.map((p) => {
      if (!p.id) return { text: p.own, was: p.own, runs: null };
      const now = line(p, papers.length > 1 ? null : own);
      const right = even(p.was) === even(now.text);
      if (!right) correct(p, now.text);
      tell(p.id, now.text);
      return right ? { text: p.was, was: p.was, runs: p.was === now.text ? now.runs : null } : { ...now, was: p.was };
    });
    rows.push({ from: row.from, to: row.to, parts });
  }
  fresh.forEach((l) => tell(l.id, l.text));

  // The text, and where its looks go.
  const all = [...rows.map((r) => r.parts), ...fresh.map((l) => [l])];
  let after = "";
  const runs = [];
  all.forEach((parts, k) => {
    if (k) after += "\n";
    for (const p of parts) {
      const at = after.length;
      (p.runs || []).forEach((r) => runs.push({ ...r, start: r.start + at }));
      after += p.text.replace(BREAKS, "\n");
    }
  });

  return { edits: editsFor(s, rows, fresh), text: after, runs, repairs, lines, rows: rows.map((r) => ({ from: r.from, text: r.parts.map((p) => p.text).join("") })) };
}

// The changes that turn the text into its new rows, last one first, as few as it takes: what isn't touched keeps its look.
function editsFor(s, rows, fresh) {
  const more = fresh.map((l) => l.text).join("\n");
  if (!rows.length) return s !== more ? [{ index: 0, length: s.length, text: more }] : [];
  const edits = [];
  let at = 0;                                                // everything before this is as it should be
  rows.forEach((r) => {
    if (r.from > at) edits.push({ index: at, length: r.from - at, text: "" });       // rows that went, with their breaks
    let index = r.from;
    for (const p of r.parts) {
      if (p.text !== p.was) edits.push({ index, length: p.was.length, text: p.text });
      index += p.was.length;
    }
    at = r.to + (/^(\r\n|[\r\n\v])/.exec(s.slice(r.to)) || [""])[0].length;
  });
  const last = rows[rows.length - 1];
  if (last.to === s.length && !more) return edits.reverse();
  // The end: rows that went take the break before them along, and new lines are written together with the last letter there
  // is, because a range without letters at the end of a box is one that PowerPoint may not know.
  let from = last.to;
  let text = more ? `\n${more}` : "";
  const end = edits[edits.length - 1];
  if (end && end.length && end.index + end.length === last.to) {
    edits.pop();
    from = end.index;
    text = end.text + text;
  } else if (more && last.to > last.from) {
    const n = /[\uDC00-\uDFFF]/.test(s[last.to - 1]) ? 2 : 1;
    from -= n;
    text = s.substr(from, n) + text;
  }
  edits.push({ index: from, length: s.length - from, text });
  return edits.reverse();
}

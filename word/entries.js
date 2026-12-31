// What has to change in a reference list that stands in the document already. A list is written anew when its style changes, but one
// more paper in a hundred shouldn't write the other ninety-nine again: in Word that takes half a minute, and every piece of text is a
// step of its own for Undo. No Office here.
import { mergeRuns, plainText, sameRuns, sameText } from "./richtext.js?v=0.8.0";

export const bare = (s) => s.replace(/[\s\u00a0\u200b\u200e\u200f]+/g, "");
export const NUMBER = /^([[(]?\d+[\])]?\.?)[\s\u00a0]+/;       // "12." or "(12)" or "[12]" in front of an entry
const numberOf = (text) => (NUMBER.exec(text) || [])[1] || "";
export const nameOf = (text) => bare(text.replace(NUMBER, ""));

// Runs with line breaks in them as a list of lines, each with its own runs.
export function linesOf(runs) {
  const lines = [[]];
  for (const r of runs) {
    r.text.split("\n").forEach((text, i) => {
      if (i) lines.push([]);
      if (text) lines[lines.length - 1].push({ ...r, text });
    });
  }
  return lines.map((line) => mergeRuns(line));
}
export const withoutNumber = (line) => {
  const n = line.length ? (NUMBER.exec(line[0].text) || [""])[0].length : 0;
  return line.map((r, i) => (i ? r : { ...r, text: r.text.slice(n) })).filter((r) => r.text);
};
// Whether two texts of an entry look the same, whatever the number is.
export const sameLook = (a, b) => {
  const [x, y] = [a, b].map((line) => (line.length && NUMBER.test(line[0].text) ? [{ ...line[0], text: "" }] : []));
  return sameRuns(withoutNumber(a), withoutNumber(b)) && (x.length !== y.length || sameRuns(x, y));
};

// `old`: the list's text as Word has it, a paragraph for each entry; `runs`: what it should be; `known`: the runs Florilegium wrote
// the last time, if it did: an entry whose text is the same may be in italics now that wasn't.
// `all`: every entry gets its text again, in its own place: a list that is emptied first and filled again is half a list for as long as that
// takes, and Word may save it just then.
// Returns null if too much is another, or if the list has one entry only, now or then; else what to do, in this order (Word may save, or stop,
// after any of it): first the entries that only get other formats, so that the list has another text than it should until all is
// done, and the next Update sees that; then the new entries, the texts and numbers, and at last what goes, so that a paper that moves is
// there twice for a moment and not gone. Of each kind from the end of the list to its beginning. [{at: which paragraph (of the old ones), and
//   number: {from, to}   if only its number changes
//   runs                 if it gets another text
//   gone: true           if it goes
//   after: [runs, …]     the new entries behind it, if any}].
// The first paragraph and the last one always stay, with another text if need be: the field starts in one and ends in the other. New
// ones only come behind a paragraph that isn't the last.
export function changesOf(old, runs, known = null, { all = false } = {}) {
  const were = old.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const lines = linesOf(runs);
  const [n, m] = [were.length, lines.length];
  if (n < 2 || m < 2) return null;
  const texts = lines.map(plainText);
  const before = new Map((known ? linesOf(known) : []).map((line) => [nameOf(plainText(line)), line]));
  // Which entries are the same, apart from their number: the longest row of them, between the first and the last paragraph.
  const [a, b] = [were.slice(1, -1).map(nameOf), texts.slice(1, -1).map(nameOf)];
  const best = Array.from({ length: a.length + 1 }, () => new Uint16Array(b.length + 1));
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let k = b.length - 1; k >= 0; k -= 1) best[i][k] = a[i] === b[k] ? best[i + 1][k + 1] + 1 : Math.max(best[i + 1][k], best[i][k + 1]);
  }
  const pairs = [[0, 0]];
  for (let [i, k] = [0, 0]; i < a.length && k < b.length;) {
    if (a[i] === b[k]) { pairs.push([i + 1, k + 1]); i += 1; k += 1; } else if (best[i + 1][k] >= best[i][k + 1]) i += 1; else k += 1;
  }
  pairs.push([n - 1, m - 1]);

  const steps = new Map();
  let written = 0;
  const step = (at, what) => steps.set(at, { at, ...steps.get(at), ...what });
  const put = (at, line) => { step(at, { runs: line }); written += 1; };
  pairs.forEach(([i, k], p) => {
    const [from, to] = [numberOf(were[i]), numberOf(texts[k])];
    const wrote = before.get(nameOf(texts[k]));
    if (all || !sameText(were[i].replace(NUMBER, ""), texts[k].replace(NUMBER, "")) || (wrote && !sameLook(wrote, lines[k])) || Boolean(from) !== Boolean(to)) put(i, lines[k]);
    else if (from !== to) step(i, { number: { from, to } });
    if (p === pairs.length - 1) return;
    // Between this one and the next: as many as there are both of get another text, the others go or are new.
    const [i2, k2] = pairs[p + 1];
    const both = Math.min(i2 - i, k2 - k) - 1;
    for (let x = 1; x <= both; x += 1) put(i + x, lines[k + x]);
    for (let x = i + both + 1; x < i2; x += 1) step(x, { gone: true });
    const after = lines.slice(k + both + 1, k2);
    if (after.length) { step(i + both, { after }); written += after.length; }
  });
  const turn = ({ at, runs: line, after, gone }) => (line && !after && plainText(line) === were[at] ? 0 : after ? 1 : gone ? 3 : 2);
  return !all && written > m / 2 ? null : [...steps.values()].sort((x, y) => turn(x) - turn(y) || y.at - x.at);
}

// What some changes take in writes: a new text takes one for each piece in a format, and about as many for the formats.
const MANY = 40;
const LONG = 40;                                       // entries. Word for Windows took 14 seconds for four new texts in a list of 185, and 1.3 for all of it in one piece (2026-12-31)
const writesOf = (changes) => changes.reduce((n, { number, runs, after = [], gone }) => (
  n + (number || gone ? 1 : 0) + [runs, ...after].reduce((k, line) => k + (line ? 2 * line.length : 0), 0)), 0);

// What this session has written of the lists: their entries are in the right italics then, as long as nobody changes or undoes anything.
export function createWritten() {
  const written = new Map();                           // index -> runs
  let misses = 0;                                      // how often in a row Word did something else with a few changes
  let misplaced = 0;                                   // and with every entry in its place
  let refused = 0;                                     // and with the whole list in one piece
  let isTrusted = false;                               // it took one of those as it should
  let isOutdated = false;                              // a list may be in the formats of another style
  return {
    // Gives each list that gets another text (`lists`: planRefresh's) its `changes`, or none if all of it has to be written, and `inPlace`:
    // whether to try that entry by entry. `texts`: the lists as they are; `whole`: write all of it; `thorough`: also if this session
    // doesn't know how it was written. `isMany`: the list is so long, or so much changes, that it is quicker in one piece (onepiece.js); `known`: how it was
    // written, for that; `isTrusted`: no need to look at its layout afterwards. With `thorough`, a list that this session doesn't know gets `compare`:
    // given how it looks (looksOf), that gives it all this. Returns what to call with applyPlan's result.
    plan(texts, lists, { whole = false, thorough = false, restyle = false } = {}) {
      const known = new Map([...written].filter(([i, runs]) => sameText(plainText(runs), texts[i])));
      const canChange = !whole && !restyle && misses < 2;
      const compare = (l, was, isRead = false) => {
        const changes = canChange && (isRead || !isOutdated) && (was || !thorough) ? changesOf(texts[l.index], l.runs, was) : null;
        const lines = linesOf(l.runs);
        const isMany = refused < 2 && (lines.length >= LONG || writesOf(changes || lines.map((line) => ({ runs: line }))) >= MANY);
        return { changes, isMany, known: was };
      };
      for (const l of lists) {
        Object.assign(l, compare(l, known.get(l.index) || null), { inPlace: misplaced < 2, isTrusted });
        if (canChange && thorough && !l.changes) l.compare = (looks) => compare(l, looks, true);
      }
      written.clear();                                 // if it fails, nobody knows how they are
      return ({ odd, ways = [] }) => {                 // `ways`: how the lists were written, see applyPlan
        const count = (way, before) => (ways.some((w) => w[way]) ? before + 1 : ways.some((w) => w.way === way) ? 0 : before);
        misses = count("few", misses);
        misplaced = count("inPlace", misplaced);
        refused = count("one", refused);
        // With a new layout, or a list of one entry until now, there was nothing to compare its layout with.
        const isLikeBefore = (w) => w.way === "one" && !whole && !restyle && /[\r\n][^\r\n]/.test(texts[w.index]);
        isTrusted = !refused && (isTrusted || ways.some(isLikeBefore));
        if (lists.length) isOutdated = false;
        if (!odd.length) {
          known.forEach((runs, i) => written.set(i, runs));
          const few = (l) => l.changes && ways.some((w) => w.index === l.index && ["few", "one"].includes(w.way));
          lists.filter((l) => !few(l) || known.has(l.index)).forEach((l) => written.set(l.index, l.runs));
        }
        if (restyle && texts.some((_, i) => !written.has(i))) isOutdated = true;           // both styles give it the same text
      };
    },
  };
}

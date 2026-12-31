// Words that somebody typed into entries of the reference list, with Track Changes on or without. The list is Florilegium's, so Update writes
// it as the style has it and says what it took out. But Cite, Edit Citation and While You Write only do what the person has asked them for, and
// leave such an entry alone but for its number. No Office here.
//
// An entry may also differ because its reference was corrected in the library, because a paper beside it gets it another letter ("2020b") or a
// dash instead of the authors, or because an Undo stopped halfway: nothing is lost then, and it is written again. So what counts is a word in
// the entry that is neither in the style's text of it, now or with the document's own data, nor in the reference itself.
import { plainText } from "./richtext.js?v=0.8.0";
import { NUMBER, bare, nameOf, withoutNumber } from "./entries.js?v=0.8.0";

const LETTER = /(\d{4})[a-z]{1,2}(?![\p{L}\p{N}])/gu;                                                            // of a year
const WORD = /[\p{L}\p{M}]+|\p{N}+|[^\p{L}\p{M}\p{N}\s\p{C}.,;:()[\]'"\u201c\u201d\u201e\u2018\u2019\u201a\u00ab\u00bb\u2039\u203a\u2010-\u2015&/<>_-]/gu;
const DASH = /^\s*[\u2013\u2014_-]{2}/;
const wordsOf = (text) => text.normalize("NFC").replace(LETTER, "$1").toLowerCase().match(WORD) || [];
function countOf(words) {
  const all = new Map();
  words.forEach((w) => all.set(w, (all.get(w) || 0) + 1));
  return all;
}
// How many words of the first one the second one hasn't.
const more = (a, b) => [...a].reduce((sum, [w, n]) => sum + Math.max(0, n - (b.get(w) || 0)), 0);
const UNPRINTED = new Set(["id", "type", "language", "abstract", "note", "keyword", "annote"]);
const textsIn = (v) => (v && typeof v === "object" ? Object.entries(v).filter(([k]) => !UNPRINTED.has(k)).flatMap(([, x]) => textsIn(x)) : [String(v ?? "")]);
const wordsIn = (data) => wordsOf(textsIn(data).join(" ").replace(/<[^>]*>/g, ""));

// Two papers by the same people have most words in common. When one is cited in the place of the other, the old entry must not pass for the new one with
// words typed into it. So what this session has written itself (`wrote`: Map of an entry's name, nameOf, -> {paper, text}) was typed by nobody, and words typed into
// the entry of a paper that is no longer in the list go with it. If it hasn't written the list yet, a line counts only if it has all words of its entry, or with
// Update (`isAsked`) all numbers: a year, a volume, a page. Or if it is the entry but for one word, or for letters put in at one place: another paper has
// another title, and other pages.
//
// `text`: the list as Word has it; `entries`: [{id, runs, paper}], as the style has it now; `paper`: a name that lasts; `about(id)`: {texts, data}, what else may stand there: the
// entry with the document's own data, and that of the reference. Returns [{entry: which one, line: its text in Word, words: what was typed}].
//
// A whole line of the person's own, such as a paper they added by hand, is no entry of the style's: `entry` is null then, and `after` the entry it stands behind (-1: in
// front of all). That is seen only in a list that this session has written, or it could be the entry of a paper that is no longer cited.
export function typedInto(text, entries, about, { wrote = new Map(), isAsked = false } = {}) {
  const lines = text.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const texts = entries.map(({ runs }) => plainText(runs));
  const [names, there] = [texts, lines].map((all) => new Set(all.map(nameOf)));
  const unknown = lines.filter((line) => bare(line) && !names.has(nameOf(line)) && !wrote.has(nameOf(line)) && !line.includes("[[flor:"));
  if (!unknown.length || unknown.length > Math.max(3, lines.length / 2)) return [];       // a list by another program, or in another style
  const open = texts.map((t, entry) => ({ entry, words: countOf(wordsOf(t.replace(NUMBER, ""))) })).filter(({ entry }) => !there.has(nameOf(texts[entry])));
  const papers = new Set(entries.map(({ paper }) => paper));
  const gone = [...wrote.values()].filter(({ paper }) => !papers.has(paper)).map((x) => ({ words: countOf(wordsOf(x.text.replace(NUMBER, ""))) }));
  const found = [];
  const printed = new Set([...texts, ...[...wrote.values()].map((x) => x.text)].flatMap(wordsOf));
  const isOwn = (line) => wordsOf(line).some((w) => !printed.has(w));
  const entryOf = (line) => { const typed = found.find((x) => x.entry !== null && x.line === line); return typed ? typed.entry : texts.findIndex((t) => nameOf(t) === nameOf(line)); };
  const before = (line) => lines.slice(0, lines.indexOf(line)).reduce((at, x) => { const entry = bare(x) ? entryOf(x) : -1; return entry < 0 ? at : entry; }, -1);
  for (const line of unknown) {
    const has = countOf(wordsOf(line.replace(NUMBER, "")));
    // The entry with most of its words here.
    const [best] = [...open, ...gone].map(({ entry, words }) => {
      let [both, all] = [0, 0];
      words.forEach((n, w) => { all += n; both += Math.min(n, has.get(w) || 0); });
      return { entry, words, part: all ? both / all : 0 };
    }).sort((a, b) => b.part - a.part);
    if (!best || best.part < (wrote.size ? 0.4 : 0.6)) { if (wrote.size && isOwn(line)) found.push({ entry: null, after: before(line), line, words: line.trim() }); continue; }     // 0.4: also with another title
    if (best.entry === undefined) continue;
    const { texts: also, data } = about(entries[best.entry].id);
    const mine = DASH.test(texts[best.entry].replace(NUMBER, "")) ? countOf(texts.flatMap(wordsOf)) : best.words;
    const others = also.map((t) => countOf(wordsOf(t.replace(NUMBER, ""))));
    const lacks = (words) => [...words].some(([w, n]) => (!isAsked || /^\p{N}/u.test(w)) && (has.get(w) || 0) < n);
    const isNear = (words) => more(words, has) <= 1 && more(has, words) <= 2;
    if (!wrote.size && [best.words, ...others].every((words) => lacks(words) && !isNear(words)) && !pieceIn(line, texts[best.entry])) continue;
    const known = [mine, ...others, ...data.map((d) => countOf(wordsIn(d)))];
    const initials = new Set(data.flatMap(wordsIn).map((w) => w[0]));
    const isTyped = [...has].some(([w, n]) => !(w.length === 1 && initials.has(w)) && known.every((k) => (k.get(w) || 0) < n));
    if (!isTyped) continue;
    open.splice(open.findIndex((x) => x.entry === best.entry), 1);
    found.push({ entry: best.entry, line, words: between(line.replace(NUMBER, ""), plainText(withoutNumber(entries[best.entry].runs))).words.trim() });
  }
  return found;
}

// Where `is` differs from `was`: how many characters are the same in front and behind, and the whole words in between.
function between(is, was) {
  const most = Math.min(is.length, was.length);
  let [front, back] = [0, 0];
  while (front < most && is[front] === was[front]) front += 1;
  while (back < most - front && is[is.length - 1 - back] === was[was.length - 1 - back]) back += 1;
  let [from, to] = [front, is.length - back];
  while (from > 0 && /\S/.test(is[from - 1]) && /\S/.test(is[from] || " ")) from -= 1;
  while (to < is.length && /\S/.test(is[to]) && /\S/.test(is[to - 1] || " ")) to += 1;
  return { front, back, words: is.slice(from, to) };
}

// The style's text of an entry (`runs`) with the person's words in it: what `line` says, with the entry's own number.
export function withTheirs(runs, line) {
  const own = withoutNumber(runs);
  const [is, was] = [line.replace(NUMBER, ""), plainText(own)];
  const { front, back } = between(is, was);
  const cut = (from, to) => {
    let at = 0;
    return own.map((r) => { const t = r.text.slice(Math.max(0, from - at), Math.max(0, to - at)); at += r.text.length; return { ...r, text: t }; }).filter((r) => r.text);
  };
  const first = cut(0, front);
  const look = first[first.length - 1] || {};
  const number = plainText(runs).slice(0, plainText(runs).length - was.length);
  return [{ text: number }, ...first, { ...look, text: is.slice(front, is.length - back) }, ...cut(was.length - back, was.length)].filter((r) => r.text);
}

// What `is` has that `was` hasn't, as one piece: the letters between what both have in front and behind.
export const newIn = (is, was) => { const { front, back } = between(is, was); return is.slice(front, is.length - back); };
// The same for a whole list: {line: the entry of `was` in which it is, words}.
export function typedBetween(is, was) {
  const { front } = between(is, was);
  return { line: linesIn(was)[linesIn(was.slice(0, front)).length - 1], words: newIn(is, was).replace(/\s+/g, " ").trim() };
}
const linesIn = (text) => text.split(/\r\n?|\n/);
// Which of `lines` is the entry `line`, maybe with another number, letter or name in it: its place, or -1.
export function entryLike(line, lines) {
  const [words, ...all] = [line, ...lines].map((x) => countOf(wordsOf(String(x || "").replace(NUMBER, ""))));
  const parts = all.map((has) => 1 - more(words, has) / Math.max(1, more(words, new Map())));
  const best = Math.max(...parts);
  return words.size && best >= 0.6 ? parts.indexOf(best) : -1;
}
// Whether somebody has typed into a list (`text`) while it was written: an entry is as it should be (`wanted`), with more in it. What Word leaves there by
// mistake is a longer piece of the list as it was (`old`).
export function isTypedInto(text, wanted, old) {
  const [is, should] = [text, wanted].map((all) => all.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/).map((line) => line.replace(NUMBER, "")));
  const [there, names, were] = [new Set(is.map(bare)), new Set(should.map(bare)), bare(old)];
  const missing = should.filter((line) => bare(line) && !there.has(bare(line)));
  return is.some((line) => !names.has(bare(line)) && missing.some((x) => {
    const piece = pieceIn(line, x);
    return piece && (piece.length < 10 || !were.includes(piece));
  }));
}
// The same for whatever they may have done: is there a word that the list never had (`old`) and shouldn't have? Word itself only puts pieces of both side by side,
// so two of these next to each other don't count. But a sign may get lost in Word's own hands, so this may be wrong.
export function hasNewWords(text, wanted, old) {
  const known = [...new Set([wanted, old].flatMap(wordsOf))];
  const all = new Set(known);
  const isJoined = (w) => [...w].some((_, i) => i && known.some((x) => x.endsWith(w.slice(0, i))) && known.some((x) => x.startsWith(w.slice(i))));
  return wordsOf(text).some((w) => !all.has(w) && !isJoined(w));
}
// What was put into an entry, if that is all: without spaces, and "" if anything else is different too.
function pieceIn(line, entry) {
  const [is, was] = [line, entry].map((text) => bare(text.replace(NUMBER, "")));
  const piece = newIn(is, was);
  return was && is.length === was.length + piece.length ? piece : "";
}

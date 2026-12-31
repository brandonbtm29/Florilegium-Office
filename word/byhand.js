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
const UNPRINTED = new Set(["id", "abstract", "note", "keyword", "annote"]);
const textsIn = (v) => (v && typeof v === "object" ? Object.entries(v).filter(([k]) => !UNPRINTED.has(k)).flatMap(([, x]) => textsIn(x)) : [String(v ?? "")]);
const wordsIn = (data) => wordsOf(textsIn(data).join(" ").replace(/<[^>]*>/g, ""));

// `text`: the list as Word has it; `entries`: [{id, runs}], as the style has it now; `about(id)`: {texts, data}, what else may stand there: the
// entry with the document's own data, and that of the reference. Returns [{entry: which one, line: its text in Word, words: what was typed}].
export function typedInto(text, entries, about) {
  const lines = text.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const texts = entries.map(({ runs }) => plainText(runs));
  const [names, there] = [texts, lines].map((all) => new Set(all.map(nameOf)));
  const others = lines.filter((line) => bare(line) && !names.has(nameOf(line)) && !line.includes("[[flor:"));
  if (!others.length || others.length > Math.max(3, lines.length / 2)) return [];       // a list by another program, or in another style
  const open = texts.map((t, entry) => ({ entry, words: countOf(wordsOf(t.replace(NUMBER, ""))) })).filter(({ entry }) => !there.has(nameOf(texts[entry])));
  const found = [];
  for (const line of others) {
    const has = countOf(wordsOf(line.replace(NUMBER, "")));
    // The entry with most of its words here.
    const [best] = open.map(({ entry, words }) => {
      let [both, all] = [0, 0];
      words.forEach((n, w) => { all += n; both += Math.min(n, has.get(w) || 0); });
      return { entry, words, part: all ? both / all : 0 };
    }).sort((a, b) => b.part - a.part);
    if (!best || best.part < 0.6) continue;
    const { texts: more, data } = about(entries[best.entry].id);
    const mine = DASH.test(texts[best.entry].replace(NUMBER, "")) ? countOf(texts.flatMap(wordsOf)) : best.words;
    const known = [mine, ...more.map((t) => countOf(wordsOf(t.replace(NUMBER, "")))), ...data.map((d) => countOf(wordsIn(d)))];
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

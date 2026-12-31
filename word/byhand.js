// Words that somebody typed into entries of the reference list, with Track Changes on or without. The list is Florilegium's, so Update writes
// it as the style has it and says what it took out. But Cite, Edit Citation and While You Write only do what the person has asked them for, and
// leave such an entry alone but for its number. No Office here.
//
// An entry may also differ because its reference was corrected in the library, because a paper beside it gets it another letter ("2020b") or a
// dash instead of the authors, or because an Undo stopped halfway: nothing is lost then, and it is written again. So what counts is a word in
// the entry that the style's text of it hasn't, neither now nor as it was before.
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

// The lines of a list's text. A manual line break (\v) is part of its line.
export const textLines = (text) => text.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
const unnumbered = (line) => line.replace(NUMBER, "");
const formOf = (line) => (NUMBER.exec(line) || [""])[0].replace(/\d+/, "#");      // "#." and a tab, say, or ""
const wordsOfLine = (line) => wordsOf(unnumbered(line));
const isNumber = (w) => /^\p{N}/u.test(w);
const namesIn = (data) => new Set(data.flatMap((d) => wordsIn({ of: [d.author, d.editor, d["container-author"], d.translator] })));
const PEOPLE = ["and", "et", "al"];                    // what a dash for the authors may stand for beside their names
const isDash = (line) => DASH.test(unnumbered(line));
// How much of the words of an entry (`words`, without some) is in a line that `has` these.
function partOf(words, has, without = new Set()) {
  let [both, all] = [0, 0];
  words.forEach((n, w) => { if (!without.has(w)) { all += n; both += Math.min(n, has.get(w) || 0); } });
  return all ? both / all : 0;
}

// What somebody typed into a list. `text`: the list as Word has it; `entries`: [{id, runs, paper}], as the style has it now; `paper`: a name that lasts; `about(id)`: {texts, data}, what
// else may stand there: the entry with the document's own data, and that of the reference. Returns [{entry: which one, line: its text in Word, words: what was typed, is: the line without the list's own number}].
//
// What this session has written itself was typed by nobody (`wrote`: Map of an entry's name, nameOf, -> {paper, text}). So in a list that it wrote, a line it doesn't know is the entry of a paper
// that was in the list (`last`: the papers), if that has no line now, and if most words fit; whatever is new in it was typed, though the reference may know that word. The best pairs of line and
// entry come first. Any other line is the person's own, however much it looks like an entry: they may add a reference by hand, or copy one that is there. After an Undo the list isn't the last
// one, so then more words have to fit.
// In a list that this session hasn't written yet, two papers by the same people have most words in common, and the entry of one that is cited no more must not pass for another with words
// typed into it. So a line counts as an entry with words in it only if it has all words of the entry, or its numbers: a year, a volume, a page (with Update, `isAsked`, a year is enough). Or if
// it is the entry but for one word, or for letters put in at one place: another paper has another title, and other pages.
//
// A line that is no entry has `entry: null`, and `after`: the entry it stands behind (-1: in front of all). It is the person's own, such as a paper they added by hand or a heading, or, in a list that
// this session hasn't written yet, the entry of a paper that is no longer cited. Nobody can tell these two apart (`isUnsure`), so Cite leaves such a line and says so, and Update says what
// it takes out. Only with Cite, in a style with numbers, a line whose number fits those around it (`isInRow`) is an entry, and goes without a word.
// The same (`isUnsure`) for words typed into the entry of a paper that is no longer cited, and for an entry that is changed in several places.
// `theirs`: Map of the names of the lines that were left before -> whether the person has been told; `isOther`: the list is in a style that isn't known.
// `near`: the words with some letters around them, without spaces: as long as the list has that, they are still there (`isStill`).
// `hasNumbers`: whether this session has left the list with numbers, null if it doesn't know. In `wrote`, `isBoth`: it has written this text with a number and without.
export function typedInto(text, entries, about, { wrote = new Map(), last = new Set([...wrote.values()].map((x) => x.paper)), isAsked = false, theirs = new Map(), isOther = false, hasNumbers = null } = {}) {
  const lines = textLines(text);
  const texts = entries.map(({ runs }) => plainText(runs));
  const isKnown = wrote.size > 0;                      // this session has written the list
  const placeOf = new Map(entries.map(({ paper }, entry) => [paper, entry]));
  // The entries whose text a line may be, by name: -1 for one that isn't among them any more.
  const places = new Map([...wrote].map(([name, { paper }]) => [name, placeOf.get(paper) ?? -1]));
  texts.forEach((t, entry) => [t, ...textLines(t)].forEach((x) => places.set(nameOf(x), entry)));
  const isNumbered = texts.some((t) => NUMBER.test(t));
  // A number alone, or what an empty list shows.
  const isNothing = (line) => { const [all, n = "0"] = /^[[(]?(\d*)[\])]?\.?$/.exec(bare(line)) || []; return all === undefined ? bare(line) === "{Bibliography}" : !all || (isNumbered && Number(n) <= Math.max(lines.length, last.size)); };
  // Two entries with the paragraph mark between them gone.
  const isJoined = (line) => { const all = nameOf(line); return [...places.keys()].some((x) => x && all.startsWith(x) && [all.slice(x.length), all.slice(x.length).replace(/^[[(]?\d+[\])]?\.?/, "")].some((y) => places.has(y))); };
  const isNew = (line) => !isNothing(line) && !places.has(nameOf(line)) && !isJoined(line);
  // A number in front of an entry, in a style without any: the person typed it, unless this session has written it. When the change from a style with numbers stops before the list is written, the
  // list still has those. Its other lines tell (`inNumbers`: null if they don't agree, as in a list that is half done), and if nobody has left them as they were, what this session did last. In a
  // list that it hasn't written, not if most lines have one: that is another style's.
  const isMost = lines.filter((line) => NUMBER.test(line)).length >= lines.length / 2;
  const isAsWritten = (line, own) => !NUMBER.test(own.text) || formOf(line) === formOf(own.text);
  const votes = new Set(lines.map((line) => [line, wrote.get(nameOf(line))]).filter(([line, own]) => own && !own.isBoth && isAsWritten(line, own)).map(([, own]) => NUMBER.test(own.text)));
  const inNumbers = votes.size ? (votes.size === 1 ? votes.has(true) : null) : hasNumbers;
  const isCounted = (line) => {
    if (isNumbered || !NUMBER.test(line)) return false;
    const own = wrote.get(nameOf(line));
    if (!isKnown) return !isMost;
    // Of a line in the old style that Cite has left as it was, the list's own number has gone by now.
    return own && !own.isBoth ? !NUMBER.test(own.text) || (inNumbers === false && !isAsWritten(line, own)) : inNumbers === false;
  };
  // Whether a line with words of theirs in it, the entry `e`, has a number of the list's own. If nothing else tells, that text of the entry does which is most like the line, and where both
  // styles print it alike, most lines.
  const nearest = (line, e) => e.texts.map((t) => ({ t, isOther: NUMBER.test(t) !== isMost, ...between(unnumbered(line), unnumbered(t)) }))
    .sort((a, b) => a.words.length - b.words.length || a.isOther - b.isOther)[0];
  const isListed = (line, e) => isNumbered || (!isKnown ? isMost : inNumbers === null ? NUMBER.test(nearest(line, e).t) : inNumbers);
  if (!lines.some((line) => isNew(line) || isCounted(line))) return [];
  // With the document's own data, if the library has other data by now: those are entries too.
  const older = entries.map(({ id }) => (isKnown || isOther ? [] : about(id).texts));
  older.forEach((all, entry) => all.forEach((t) => { if (!places.has(nameOf(t))) places.set(nameOf(t), entry); }));
  const unknown = lines.map((line, at) => ({ line, at })).filter(({ line }) => isNew(line));

  // The entries that have no line of their own in the list, and what they said before.
  const there = new Set(lines.map(nameOf));
  const former = new Map();
  if (isKnown) wrote.forEach(({ paper, text: t }) => { if (paper) former.set(paper, [...(former.get(paper) || []), t]); });
  const [taken, takenTexts] = [new Set(), new Set([...former].filter(([, all]) => all.some((t) => there.has(nameOf(t)))).map(([paper]) => paper))];
  lines.forEach((line) => { if (places.has(nameOf(line))) taken.add(places.get(nameOf(line))); });
  const candidate = (entry, paper, all) => ({ entry, paper, texts: all, words: all.map((t) => countOf(wordsOfLine(t))), letters: all.map((t) => bare(unnumbered(t))) });
  const open = entries.map(({ paper }, entry) => ({ paper, entry })).filter(({ entry, paper }) => !taken.has(entry) && (!isKnown || former.has(paper)))
    .map(({ paper, entry }) => candidate(entry, paper, [...new Set([texts[entry], ...(former.get(paper) || []), ...older[entry]])]));
  const gone = [...former].filter(([paper]) => !placeOf.has(paper) && !takenTexts.has(paper)).map(([paper, all]) => candidate(null, paper, all));
  // After an Undo the list isn't the last one: it has the entry of a paper again that had gone.
  let isUndone = [...takenTexts].some((paper) => !last.has(paper));

  // With nearly all entries in other words the list is another program's, or in another style, and its words say nothing. What is about none of the papers may still be the person's.
  // Not in a list that this session has written: there somebody has replaced a word everywhere, say.
  const seen = new Map();
  const aboutPaper = (e) => {
    if (!seen.has(e)) seen.set(e, new Set([...wordsOf(plainText(e.runs)), ...about(e.id).data.flatMap(wordsIn)]));
    return seen.get(e);
  };
  const isAbout = (line) => { const all = [...new Set(wordsOfLine(line))]; return entries.some((e) => all.filter((w) => aboutPaper(e).has(w)).length >= all.length / 2); };
  const isWithMore = (line, e) => { const all = bare(unnumbered(line)); return e.letters.some((x) => pieceOf(all, x)); };      // the entry, and something put in
  // Lines that are an entry with something put in, or but for a word or two: somebody typed there. `nearly`: Map of the line's place -> that entry.
  const nearly = isKnown ? new Map() : nearlyEntries(unknown, open, isWithMore, entries.length);
  const others = unknown.filter(({ line, at }) => !theirs.has(nameOf(line)) && !nearly.has(at));
  const isForeign = !isKnown && (isOther || Math.min(others.length, open.length - new Set(nearly.values()).size) > Math.max(3, 0.75 * entries.length));

  // Not one end of an entry: somebody may have pressed Enter in it. And not what an update that stopped halfway may leave: the beginning of an entry, with all of another one behind it.
  const printed = [...texts, ...[...wrote.values()].map((x) => x.text)];
  const pieces = printed.map((t) => bare(unnumbered(t)));
  const wholes = [...new Set([...printed.map(bare), ...pieces])].filter(Boolean);
  const isOwn = (line) => {
    const all = bare(unnumbered(line));
    if (/^\d+$/.test(all) || (wordsOfLine(line).length <= 3 && !/\p{N}/u.test(line))) return true;               // a heading may stand in some entry too
    return !pieces.some((t) => t.startsWith(all) || t.endsWith(all)) && !wholes.some((w) => all.endsWith(w) && pieces.some((t) => t.startsWith(all.slice(0, all.length - w.length))));
  };

  const found = [];
  const entryAt = new Map();                           // the lines that are an entry -> which one
  lines.forEach((line, at) => { const entry = places.get(nameOf(line)); if (entry >= 0) entryAt.set(at, entry); });
  const own = ({ line, at }, isUnsure, isInRow) => {
    let i = at - 1;
    while (i >= 0 && !entryAt.has(i)) i -= 1;
    found.push({ entry: null, after: i < 0 ? -1 : entryAt.get(i), at, line, words: line.trim(), near: bare(line), isUnsure: theirs.has(nameOf(line)) ? !theirs.get(nameOf(line)) : isUnsure, isInRow });
  };
  // Where a line of their own stands is known once all entries are.
  const [later, left] = [[], []];
  for (const x of unknown) (theirs.has(nameOf(x.line)) ? later : left).push(x);

  // Which line is which entry: the best pairs first.
  const has = new Map(left.map(({ line }) => [line, countOf(wordsOfLine(line))]));
  const pairs = left.flatMap((x) => [...open, ...gone].map((e) => {
    const without = isDash(x.line) && e.entry !== null ? namesIn(about(entries[e.entry].id).data) : new Set();
    const parts = e.words.map((words) => partOf(words, has.get(x.line), without));
    const part = Math.max(...parts);
    return { ...x, e, without, part, like: e.words[parts.indexOf(part)] };
  })).sort((a, b) => b.part - a.part);
  // A line that is more like an entry which has a line of its own is a copy of that, with something else in it.
  const entriesThere = lines.filter((line) => places.get(nameOf(line)) >= 0).map((line) => countOf(wordsOfLine(line)));
  const copied = new Map(left.map(({ line }) => [line, Math.max(0, ...entriesThere.map((words) => partOf(words, has.get(line))))]));
  const [done, used, alike] = [new Set(), new Set(), new Set()];
  const typed = [];
  for (const { line, at, e, without, part, like } of pairs) {
    if (done.has(at) || used.has(e)) continue;
    const isSure = isKnown && !isUndone && last.has(e.paper);
    if (isForeign ? nearly.get(at) !== e : part < (isSure || !isKnown ? 0.4 : 0.8) || part < copied.get(line)) continue;
    if (!isKnown && !isForeign && (part < 0.6 || (isTyped(line, e, like, without) && !e.words.some((words) => isEntry(line, words, without)) && !isWithMore(line, e)))) {
      if (hasTitle(line, e)) alike.add(at);
      continue;
    }
    done.add(at);
    used.add(e);
    isUndone = isUndone || (e.entry === null && !last.has(e.paper));
    // Written by hand after that paper's entry had gone, or that entry with more in it.
    if (e.entry === null) { if (!last.has(e.paper) || isTyped(line, e, like, without)) later.push({ line, at, isUnsure: last.has(e.paper) }); continue; }
    entryAt.set(at, e.entry);
    if ((NUMBER.test(line) && !isListed(line, e)) || isTyped(line, e, like, without)) typed.push({ line, at, e });
  }
  // Whether a line has a word that its entry hasn't, neither now nor in that one of its earlier texts that is most like the line (`like`). "J. Am. Chem. Soc." is typed too, though the
  // reference knows that name.
  function isTyped(line, e, like, without) {
    const { data } = e.entry === null ? { data: [] } : about(entries[e.entry].id);
    const names = e.texts.some(isDash) ? [...namesIn(data)] : [];
    const also = new Set(names.length ? [...PEOPLE, ...names, ...names.map((w) => w[0])] : []);
    const isIn = (all) => [...has.get(line)].every(([w, n]) => without.has(w) || also.has(w) || all.some((k) => (k.get(w) || 0) >= n));
    const all = e.entry === null ? [like] : isKnown ? [e.words[0], like] : e.words;
    return !isIn(all) && (e.entry === null || !isKnown || !isIn([...all, ...about(entries[e.entry].id).texts.map((t) => countOf(wordsOfLine(t)))]));
  }
  // In a list that this session hasn't written: whether it is this entry and not that of another paper by the same people.
  function isEntry(line, words, without) {
    const is = has.get(line);
    const lacks = (which) => [...words].some(([w, n]) => which(w) && !without.has(w) && (is.get(w) || 0) < n);
    return !lacks(() => true) || (more(words, is) <= 1 && more(is, words) <= 2) || ((isAsked || [...words.keys()].filter(isNumber).length > 1) && !lacks(isNumber));
  }
  // It may be this entry all the same, with more changed in it.
  function hasTitle(line, e) {
    return about(entries[e.entry].id).data.some((d) => d.title && partOf(countOf(wordsIn({ of: d.title })), has.get(line)) >= 0.8);
  }
  // Journals that are cut short in some entries, "J. Chem. Phys.": another program did that. In one or two the person did.
  const isCut = ({ line, e }) => {
    const { data } = about(entries[e.entry].id);
    const all = [...e.texts.flatMap(wordsOfLine), ...data.flatMap(wordsIn)];
    const [is, cut] = [countOf(all), new Set([...line.toLowerCase().matchAll(/(\p{L}+)\./gu)].map(([, w]) => w).filter((w) => all.some((x) => x.startsWith(w))))];
    return [...has.get(line)].every(([w, n]) => cut.has(w) || (is.get(w) || 0) >= n);
  };
  // One that has nothing but words of a paper without a line is an older entry of it.
  const olds = new Map(isKnown || isForeign ? [] : left.filter(({ line, at }) => !done.has(at) && has.get(line).size > 3)
    .map(({ line, at }) => [at, { line, e: open.find((e) => !used.has(e) && [...has.get(line).keys()].every((w) => aboutPaper(entries[e.entry]).has(w))) }]).filter(([, { e }]) => e));
  const byProgram = isKnown ? [] : typed.filter(isCut);
  const isProgram = byProgram.length > 0 && byProgram.length + [...olds.values()].filter(isCut).length > 2;
  for (const x of typed) {
    if (isProgram && byProgram.includes(x)) continue;
    const { line, at, e } = x;
    const { is, front } = isListed(line, e) ? withoutOwn(line, e.texts) : { is: line, front: "" };
    const { words, from } = between(is, unnumbered(nearest(line, e).t));
    const near = front ? bare(front) : bare(is.slice(0, from)).slice(-12) + bare(words);
    const cut = `${/\S*$/.exec(is.slice(0, from))[0]}${/^\S*/.exec(is.slice(from))[0]}`;      // only letters taken out: the word they were in
    found.push({ entry: e.entry, at, line, is, words: words.trim() || cut, near: from ? near : near + bare(is.slice(from + words.length)).slice(0, 12) });
  }
  lines.forEach((line, at) => {
    if (!isCounted(line) || isNew(line) || !(places.get(nameOf(line)) >= 0)) return;
    found.push({ entry: places.get(nameOf(line)), at, line, is: line, words: NUMBER.exec(line)[1], near: bare(line).slice(0, 24) });
  });
  for (const x of left) {
    if (done.has(x.at)) continue;
    if (isForeign) { if (has.get(x.line).size <= 3 ? isOwn(x.line) : !isAbout(x.line)) later.push(x); continue; }
    if (olds.has(x.at)) continue;
    if (alike.has(x.at) || isOwn(x.line)) later.push(x);
  }
  const inRow = isKnown ? new Set() : inRowOf(lines, entryAt);
  later.forEach((x) => { if (isAsked || alike.has(x.at) || theirs.has(nameOf(x.line)) || !inRow.has(x.at)) own(x, x.isUnsure || !isKnown, inRow.has(x.at)); });
  return found.sort((a, b) => a.at - b.at);
}

// A line without the list's own number, and `front`: all up to that number, if something was typed in front of it. `texts`: what the entry says. The list's own number looks as it does there ("3." and a
// tab, say) and is the first thing in the line, or stands right in front of the entry: "See 3.", but also "77. 3.".
function withoutOwn(line, texts) {
  const forms = texts.map(formOf).filter(Boolean);
  const starts = texts.map((t) => bare(unnumbered(t)).slice(0, 12)).filter(Boolean);
  for (const m of line.matchAll(/(^|[\s\u00a0])([[(]?\d+[\])]?\.?)(?=([\s\u00a0]+))/g)) {
    const [from, to] = [m.index + m[1].length, m.index + m[0].length + m[3].length];
    if (!forms.includes(formOf(line.slice(from, to)))) continue;
    if (!from) break;
    if (starts.some((t) => bare(line.slice(to, to + 60)).startsWith(t))) return { is: line.slice(0, from) + line.slice(to), front: line.slice(0, to) };
  }
  return { is: unnumbered(line), front: "" };
}

// Not if most entries have the same words in the place of others ("https", "org"): that was another program, or an older style.
function nearlyEntries(lines, open, isWithMore, count) {
  const found = lines.flatMap(({ line, at }) => {
    const is = countOf(wordsOfLine(line));
    const few = (words) => more(words, is) + more(is, words) <= 3;
    const all = open.find((x) => isWithMore(line, x));
    const e = all || open.find((x) => x.words.some(few));
    return e ? [{ at, e, typed: all ? [] : [...is].filter(([w, n]) => e.words.every((words) => (words.get(w) || 0) < n)).map(([w]) => w) }] : [];
  });
  const often = countOf(found.flatMap((x) => x.typed));
  const isUsual = (w) => often.get(w) > Math.max(3, count / 2);
  return new Map(found.filter(({ typed }) => !typed.length || !typed.every(isUsual)).map(({ at, e }) => [at, e]));
}
// Which lines have a number that fits those around them, up to an entry behind them (`entryAt`): behind the last one nobody can tell.
function inRowOf(lines, entryAt) {
  const all = lines.map((line, at) => ({ at, n: Number(((NUMBER.exec(line) || [])[1] || "").replace(/\D/g, "")) })).filter(({ n }) => n);
  const isLed = (i) => { let k = i + 1; while (k < all.length && all[k].n === all[k - 1].n + 1) { if (entryAt.has(all[k].at)) return true; k += 1; } return false; };
  return new Set(all.filter(({ n }, i) => (i ? all[i - 1].n === n - 1 : n === 1) && isLed(i)).map(({ at }) => at));
}
// Whether what an update was to take out (`x`, see typedInto) is still in a list (`text`). A short line of their own may be a part of some entry too.
export function isStill(x, text) {
  if (!x.isOwn || x.near.length > 40) return bare(text).includes(x.near);
  return textLines(text).some((line) => bare(line) === x.near);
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
  return { front, back, from, words: is.slice(from, to) };
}

// The style's text of an entry (`runs`) with the person's words in it: what `is` says, the line without the list's own number, with the entry's number.
export function withTheirs(runs, is) {
  const own = withoutNumber(runs);
  const was = plainText(own);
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
  const [is, should] = [text, wanted].map((all) => textLines(all).map((line) => line.replace(NUMBER, "")));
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
const pieceIn = (line, entry) => pieceOf(...[line, entry].map((text) => bare(unnumbered(text))));
function pieceOf(is, was) {
  if (!was || is.length <= was.length) return "";
  const piece = newIn(is, was);
  return is.length === was.length + piece.length ? piece : "";
}

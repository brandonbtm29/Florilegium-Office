// A citation written by itself while the rest of the document waits for Update ("Number as you go"). No Office here, so it can be tested.
//
// In a style with numbers, a paper that is cited already keeps its number, and a new one gets the next free one. In a style with names the
// same goes for the letters of "2020a". Both are read from what the document shows, and not worked out from the order of the text: since the
// last Update citations may have been added, moved or deleted. Nothing is noted in the document for this, so neither Undo nor a Refresh in
// Zotero can make such a note wrong.

import { citationCode } from "./zotero.js?v=0.8.0";
import { htmlRuns, plainText, runsRtf } from "./richtext.js?v=0.8.0";
import { isAsNoted, note, notedIn } from "./noted.js?v=0.8.0";
import { NO_YEAR, inOrder, leavesOutYear, yearless } from "./shown.js?v=0.8.0";
import { isUnprinted, prepare } from "./plan.js?v=0.8.0";

// Notes in `data`, a citation, the text it gets, and returns its runs, or null if the style prints nothing for it. The rest as in
// planRefresh (plan.js). `at`: the index of the citation it takes the place of, after an edit; a new one has none.
export function writeAlone(data, { citations, at = -1, lists = [], formatter, library = {}, listed = [] }) {
  const isNew = at < 0;
  // In a note style only a footnote can take it. Which one isn't known, but it is none of the others'.
  const lastNote = formatter.notes ? Math.max(0, ...citations.map((c) => c.noteIndex || 0)) + 2 : 0;
  const mine = { raw: citationCode(data), text: "", noteIndex: isNew ? lastNote : citations[at].noteIndex };
  const read = (all) => prepare({ citations: all, lists, library, listed });
  let runs = [];
  let noYear = null;
  let open = null;                                     // with a "#" for each number (noted.js)
  if (formatter.isNumbered) {
    const { good, given, data: papers } = read([...citations, mine]);      // what it replaces still shows a number
    const i = good.findIndex((c) => c.index === citations.length);
    const inList = (ids) => numbersInList(formatter.format([{ citationItems: ids.map((id) => ({ id })) }], papers).list, lists);
    if (i >= 0) {
      const made = formatter.withNumbers(given[i], numbersFor(given[i], { good, given, citations, lists, inList }), papers);
      runs = htmlRuns(made.html);
      open = made.open && htmlRuns(made.open);
    }
  } else {
    // Where a new one stands isn't known here. It is printed as the last one, as when the person writes on, but not as "ibid.": a paper that
    // doesn't exist stands between it and the one before. What an edited one was comes behind all, only for its letters.
    const { good, given, data: papers, uncited } = read([...citations.map((c, k) => (k === at ? mine : c)), isNew ? mine : citations[at]]);
    const place = good.findIndex((c) => c.index === (isNew ? citations.length : at));
    if (place >= 0) {
      const all = good.map((c, k) => ({ cite: given[k], good: c }));
      const was = !isNew && good[good.length - 1].index === citations.length ? all.pop() : null;
      if (isNew) {
        papers[BETWEEN] = { type: "article", title: BETWEEN };
        all.splice(place, 0, { cite: { noteIndex: Math.max(0, lastNote - 1), citationItems: [{ id: BETWEEN }] }, good: null });
      }
      const [cites, i] = [all.map((c) => c.cite), all.findIndex((c) => c.cite === given[place])];
      const print = (them, which, data) => formatter.withLetters(them, which, data, uncited, (made) => lettersFor(made, { all, i, was, papers, uncited, lists, formatter }));
      const { html, order } = print(cites, i, papers);
      noYear = yearless(cites.map((c, k) => (k === i ? inOrder(c, order) : c)), papers, uncited, formatter, { only: i, print: (...what) => print(...what).html }).get(i);
      runs = noYear || htmlRuns(html);
      data.citationItems = inOrder(data, order).citationItems;
    }
  }
  if (isUnprinted(runs)) return null;
  note(data.properties, runs, open);
  if (noYear) data.properties.custom = runsRtf(runs); else delete data.properties.custom;
  return runs;
}

// Whether a citation has the text the program gave it. `c`: as `prepare` returns it.
const isOurs = (c) => !isFixed(c) && isAsNoted(c.data.properties, c.text);
// Its text is the person's for good.
const isFixed = ({ data }) => Boolean(data.properties.dontUpdate || (data.properties.custom && !leavesOutYear(data)));
const BETWEEN = "between";
const idsOf = (citation) => [...new Set(citation.citationItems.map((it) => it.id))];
const linesOf = (lists) => lists.map(({ text }) => String(text || "").split(/[\r\n\v]+/).filter((l) => l.trim()));

// ------------------------------------------------------------------ numbers
// The numbers of a citation's papers: Map of ID -> number. `inList(ids)`: numbersInList.
function numbersFor(citation, { good, given, citations, lists, inList }) {
  const { shown, taken } = readNumbers(citations, good, given, lists, inList);
  const ids = idsOf(citation);
  const others = ids.filter((id) => !shown.has(id));
  const listed = others.length && lists.length ? inList(others) : new Map();         // still in the list, though no citation has it now
  // Beyond all that is shown, also in the list: a paper that was just deleted still stands there.
  const count = new Set(given.flatMap((c) => (c === citation ? [] : idsOf(c)))).size;
  let highest = Math.max(count, ...taken, ...entriesOf(lists).map((e) => e.number));
  return new Map(ids.map((id) => [id, shown.get(id) || (!taken.has(listed.get(id)) && listed.get(id)) || (highest += 1)]));
}

// What the citations show: {shown: Map of ID -> number, taken: Set of all numbers there are}.
function readNumbers(citations, good, given, lists, inList) {
  const seats = createSeats();
  const taken = new Set();
  const alone = new Map();                             // the papers cited by themselves: ID -> the numbers they show, in the order of the text
  const groups = [];                                   // citations of several papers: {ids, all: their numbers}
  const at = new Map(good.map((c, i) => [c.index, i]));
  // Digits in a text the person wrote may be a year or a page, and those are higher than any number a paper has now.
  const most = citations.length + entriesOf(lists).length + new Set(given.flatMap(idsOf)).size;
  citations.forEach(({ text }, index) => {
    const i = at.get(index);
    const items = i === undefined ? [] : given[i].citationItems;
    const ids = items.length ? idsOf(given[i]) : [];
    const own = !ids.length || isFixed(good[i]) ? null : isOurs(good[i]) ? text : notedIn(good[i].data.properties, text);
    const all = own && papersIn(own, items, ids.length);
    if (!all || (own !== text && all.some((n) => n > most))) {
      const left = withoutOwn(text, items);
      if (ONLY_NUMBERS.test(left)) numbersIn(left).filter((n) => n <= most).forEach((n) => taken.add(n));
      return;
    }
    all.forEach((n) => taken.add(n));
    if (ids.length > 1) groups.push({ ids, all }); else alone.set(ids[0], [...new Set([...(alone.get(ids[0]) || []), all[0]])]);
  });
  // Two papers with one number, as after pasting from another document: it stays with the one the list has under it, or else the first one.
  const owners = new Map();
  for (const [id, own] of alone) for (const n of own) owners.set(n, [...(owners.get(n) || []), id]);
  const rivals = [...owners.values()].filter((ids) => ids.length > 1).flat();
  const known = rivals.length && lists.length ? inList([...new Set(rivals)]) : new Map();
  for (const [id, own] of alone) if (own.includes(known.get(id))) seats.add(id, [known.get(id)]);
  for (const [id, own] of alone) if (!seats.has(id)) seats.add(id, own);
  if (groups.length) {
    groups.forEach((g) => seats.narrow(g));
    const open = [...new Set(groups.flatMap((g) => g.ids))].filter((id) => !alone.has(id));
    seats.settle(open.length && lists.length ? inList(open) : new Map());
  }
  return { shown: seats.numbers, taken };
}

// Gives each paper one of the numbers it may have, and no number to two papers. "3–5" doesn't say which of its papers is 4: other
// citations may, then the list does, and at last the order in the citation.
function createSeats() {
  const may = new Map();                               // ID -> the numbers it may have, the likely one first
  const numbers = new Map();                           // ID -> its number
  const papers = new Map();                            // number -> the paper that has it
  const fixed = new Set();                             // the numbers that stay where they are
  // Whoever has the number a paper needs gets another one, if there is one.
  const seat = (id, tried = new Set()) => {
    for (const n of may.get(id)) {
      if (tried.has(n) || fixed.has(n)) continue;
      tried.add(n);
      if (papers.has(n) && !seat(papers.get(n), tried)) continue;
      papers.set(n, id);
      numbers.set(id, n);
      return true;
    }
    return false;
  };
  const leave = (id) => { if (numbers.has(id)) papers.delete(numbers.get(id)); numbers.delete(id); };
  const want = (id, n) => {
    const [m, other] = [numbers.get(id), papers.get(n)];
    if (fixed.has(n)) return false;
    fixed.add(n);
    if (m === n) return true;
    papers.delete(m);
    if (other !== undefined && !seat(other)) { papers.set(m, id); fixed.delete(n); return false; }
    papers.set(n, id);
    numbers.set(id, n);
    return true;
  };
  return {
    numbers,
    has: (id) => may.has(id),
    add(id, own) { may.set(id, own); if (!seat(id)) may.delete(id); },
    // A citation of several papers: they have its numbers and no others. One that contradicts those before, as after an Update that stopped
    // halfway, says nothing.
    narrow({ ids, all }) {
      const before = ids.map((id) => may.get(id));
      ids.forEach((id, k) => may.set(id, (before[k] || [all[k], ...all.filter((n) => n !== all[k])]).filter((n) => all.includes(n))));
      const loose = ids.filter((id) => !may.get(id).includes(numbers.get(id)));
      loose.forEach(leave);
      if (loose.every((id) => seat(id))) return;
      ids.forEach((id, k) => { if (before[k]) may.set(id, before[k]); else { leave(id); may.delete(id); } });
      ids.filter((id) => may.has(id) && !numbers.has(id)).forEach((id) => seat(id));
    },
    // Of all ways that fit, the likely one. `listed`: Map of ID -> number in the list.
    settle(listed) {
      const done = [...may].filter(([id, own]) => own.includes(listed.get(id)) && want(id, listed.get(id))).map(([id]) => id);
      for (const [id, own] of may) if (!done.includes(id)) own.some((n) => want(id, n));
    },
  };
}

// "[3, 5–7]" -> 3, 5, 6, 7. Also "[5]–[7]" and "S5–S7".
const ONLY_NUMBERS = /^(?:\p{L}{1,3}(?=\d)|[\s\d()[\],;.\u2010-\u2015\u2212-])*$/u;
function numbersIn(text) {
  return [...text.matchAll(/(\d+)(?:[\s\])]*[\u2010-\u2015\u2212-][\s[(]*\p{L}{0,3}(\d+))?/gu)].flatMap(([, from, to]) => {
    const [a, b] = [Number(from), Number(to || from)];
    return b >= a && b - a < 1000 ? Array.from({ length: b - a + 1 }, (_, i) => a + i) : [a, b];
  });
}
// The numbers in a citation's own pages, prefixes and suffixes: [{n, isRange}]. A range counts by its start: a style may print 123-127 as
// 123-7, and the other way round. The pages come last: not every style prints them.
const ownNumbers = (items) => [...items.flatMap(({ prefix, suffix }) => [prefix, suffix]), ...items.map(({ locator }) => locator)].flatMap((text) => (
  [...String(text || "").matchAll(/(\d+)(\s*[\u2010-\u2015\u2212-]+\s*\d+)?/g)].map(([, n, range]) => ({ n, isRange: Boolean(range) }))));
// The places of one in a text: [{index, length}]. Not as a part of another number.
const placesOf = ({ n, isRange }, text) => [...text.matchAll(isRange ? /(\d+)(?:\s*[\u2010-\u2015\u2212-]\s*\d+)?/g : /(\d+)/g)]
  .filter(([, found]) => found === n).map(({ index, 0: all }) => ({ index, length: all.length }));
const without = (text, index, length) => `${text.slice(0, index)} ; ${text.slice(index + length)}`;
// A text without the citation's own pages, prefixes and suffixes, where it has them as they were typed: page 20 isn't the 20 of 2020.
function withoutOwn(text, items) {
  const isPart = (i, digit, side) => digit.test(side) && /\d/.test(text[i] || "");
  for (const own of items.flatMap(({ prefix, suffix, locator }) => [prefix, suffix, locator]).map((x) => String(x || "").trim()).filter(Boolean)) {
    let i = text.indexOf(own);
    while (i >= 0 && (isPart(i - 1, /^\d/, own) || isPart(i + own.length, /\d$/, own))) i = text.indexOf(own, i + 1);
    if (i >= 0) text = without(text, i, own.length);
  }
  return text;
}
const MOST = 5000;                                     // printing a number takes as many made-up papers in front of it (cite.js)
// The numbers of a citation's papers, `count` of them, from the lowest, or null: "5, p. 12" -> 5. Not every style prints pages, and one may
// be the same number as a paper's.
function papersIn(text, items, count) {
  const own = ownNumbers(items);
  let steps = 0;
  const find = (left, k) => {
    const all = [...new Set(numbersIn(left))];
    if (all.length === count) return all;
    if (k === own.length || (steps += 1) > 2000) return null;
    for (const { index, length } of placesOf(own[k], left)) {
      const found = find(without(left, index, length), k + 1);
      if (found) return found;
    }
    return find(left, k + 1);
  };
  const all = find(text, 0);
  return all && !all.some((n) => n < 1 || n > MOST) ? all.sort((a, b) => a - b) : null;
}

// The entries of the lists as Word shows them: [{number: what an entry starts with, or 0, text: the rest}]. No entry has a higher number
// than there are entries.
const ENTRY = /^[^\p{L}\p{N}]{0,3}(?:\p{L}{1,3}(?=\d))?(\d+)[^\p{L}\p{N}]*/u;
const rest = (line) => line.replace(ENTRY, "").replace(/\s+/g, " ").trim();
const entriesOf = (lists) => linesOf(lists).flatMap((lines) => (
  lines.map((l) => ({ number: Number((ENTRY.exec(l) || [])[1] || 0), text: rest(l) })).filter((e) => e.number <= lines.length)));
// The papers' numbers in the lists: Map of ID -> number. `made`: the list as the formatter makes it now.
function numbersInList(made, lists) {
  const numbers = new Map(entriesOf(lists).filter((e) => e.number).map((e) => [e.text, e.number]));
  return new Map((made ? made.entries : []).map((e) => [e.id, numbers.get(rest(plainText(htmlRuns(e.html))))]).filter(([, n]) => n));
}

// ------------------------------------------------------------------ the letters of "2020a": 1 for a, 27 for aa, 0 for none
// Which letter in a text is whose is told by printing the citation, or the entry of the list, once more with a mark in the place of each paper's
// letter (cite.js). No lookbehind in these files: Safari has it since 16.4 only, and Word for Mac uses the Safari of the Mac.
const MARKS = /([\ue000-\uf8ff])/;
const valueOf = (letter) => [...(letter || "").replace("-", "")].reduce((n, c) => 26 * n + c.charCodeAt(0) - 96, 0);
const inOneLine = (text) => text.replace(/\s+/g, " ").trim();
const DASHES = "\u2010-\u2015\u2212-";
const asPattern = (text) => text.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&").replace(new RegExp(`[${DASHES}]`, "g"), `[${DASHES}]`);
// The mark behind a year, as in "2020a" or "n.d.-a", stands for a letter or none. In "2020a, b" there is always one: with none, nothing would stand there.
const LETTER = "(-?[a-z]{1,2})";
const letterAfter = (before) => (/[^\s,;:]$/.test(before) ? `${LETTER}?` : LETTER);
// {parts: the pieces of text around the marks, ids: whose mark is behind each of them but the last}.
function piecesOf(html, ids) {
  const all = inOneLine(plainText(htmlRuns(html))).split(MARKS);
  const parts = all.filter((_, k) => k % 2 === 0);
  return { parts: parts.map((p, k) => (k < parts.length - 1 ? p.replace(/-$/, "") : p)), ids: all.filter((_, k) => k % 2).map((c) => ids[(c.charCodeAt(0) - 0xe000)]) };
}
// The letters in `text`, or null: Map of ID -> letter.
function match(pattern, ids, text) {
  const m = pattern.exec(text);
  return m && new Map(ids.map((id, k) => [id, valueOf(m[k + 1])]).reverse());
}
function whole({ parts, ids }) {
  const isOneStop = (k) => k < ids.length && /\.$/.test(parts[k]) && parts[k + 1].startsWith(".");       // "n.d.-a. Title", but "n.d. Title"
  return new RegExp(`^${parts.map((p, k) => asPattern(k && isOneStop(k - 1) ? p.slice(1) : p) +
    (isOneStop(k) ? `(?:${LETTER}\\.)?` : k < ids.length ? letterAfter(p) : "")).join("")}$`);
}
// The same where the names are others now than when the text was written, or the person has typed something into it: only the years count, and
// between them the citation's own words and pages, which may hold a year too. `items`: the citation's.
function loose({ parts, ids }, items) {
  const used = ids.map((id, k) => items.filter((it) => it.id === id)[ids.slice(0, k).filter((x) => x === id).length] || {});
  let out = "";
  let before = [];                                     // what belongs behind the last mark
  const kept = [];
  ids.forEach((id, k) => {
    const [part, item] = [parts[k], used[k]];
    let at = 0;
    for (const own of [...before, item.prefix].map((x) => inOneLine(String(x || ""))).filter(Boolean)) {
      const found = new RegExp(asPattern(own)).exec(part.slice(at));
      if (!found) continue;
      out += `[^]*?${asPattern(own)}`;
      at += found.index + found[0].length;
    }
    before = item["author-only"] === false ? [...before, item.prefix, item.locator, item.suffix] : [item.locator, item.suffix];
    if (item["author-only"] === false) return;         // no year in the text (shown.js)
    const word = (/[\p{L}\d.]+$/u.exec(part.slice(at)) || [""])[0];
    out += word ? `[^]*?${asPattern(word)}${LETTER}?(?![\\p{L}\\d])` : `[^\\p{L}\\d]*?${LETTER}(?![\\p{L}\\d])`;
    kept.push(id);
  });
  return { pattern: new RegExp(out, "u"), ids: kept };
}
// "2020a\u2013c, 2021" -> "2020a,b,c, 2021", with what the style puts between two letters.
function inFull(text, { parts }) {
  const between = parts.slice(1, -1).find((p) => !/[\p{L}\d]/u.test(p)) || ",";
  return text.replace(new RegExp(`([\\d\\s,;-])([a-z])\\s?[${DASHES}]\\s?([a-z])(?![\\p{L}\\d])`, "gu"), (all, before, a, b) => {
    const [from, to] = [valueOf(a), valueOf(b)];
    return to <= from ? all : before + Array.from({ length: to - from + 1 }, (_, k) => String.fromCharCode(96 + from + k)).join(between);
  });
}
// The letters of a citation's papers in `text`: Map of ID -> letter, empty if they can't be told. `print(structure)`: the citation with marks.
function readLetters(text, print, { items, structures, isRanged }) {
  const line = inOneLine(text);
  const made = structures.map((s) => { const { html, ids } = print(s); return piecesOf(html, ids); }).filter((p) => p.ids.length)
    .map((pieces) => ({ pieces, text: isRanged ? inFull(line, pieces) : line }));
  for (const { pieces, text: t } of made) { const found = match(whole(pieces), pieces.ids, t); if (found) return found; }
  for (const { pieces, text: t } of made) {
    const { pattern, ids } = loose(pieces, items);
    const found = ids.length ? match(pattern, ids, t) : null;
    if (found) return found;
  }
  return new Map();
}

// The letters of the citation `place` of those that are printed: Map of ID -> 1 for a, 0 for none. `made`: see `withLetters` in cite.js. `all`: [{cite,
// good: what `prepare` returned of it}]; `i`: which of them is written; `was`: the citation before an edit, as in `all`, or null.
function lettersFor(made, { all, i, was, papers, uncited, lists, formatter }) {
  const mine = made.ids.filter((id) => !id.startsWith(NO_YEAR));
  const groups = new Map(mine.map((id) => [id, made.mates(id)]));
  const wanted = new Set([...groups.values()].flat());
  const mates = (id) => groups.get(id) || [...groups.values()].find((g) => g.includes(id));
  const { inList, inUse } = lettersInList([...wanted], made, lists);
  // What the citations show, those of one paper first, and of these the ones that the list agrees with. No letter goes to two papers.
  const [alone, several] = [[], []];
  const read = ({ cite, good }, print) => {
    if (!cite.citationItems.some((it) => wanted.has(it.id))) return;
    const { data: { properties }, text } = good;
    const lettersOf = (t) => readLetters(t, print, { items: cite.citationItems, structures: formatter.structures, isRanged: made.isRanged });
    const found = lettersOf(text);
    // In one that the person changed, only what it had before. A letter there is in use in any case.
    const noted = isOurs(good) ? found : isFixed(good) || !properties.plainCitation ? new Map() : lettersOf(properties.plainCitation);
    const isOne = new Set(cite.citationItems.map((it) => it.id)).size === 1;
    for (const [id, n] of found) {
      if (!wanted.has(id)) continue;
      if (n) mates(id).forEach((x) => inUse.set(x, [...(inUse.get(x) || []), n]));
      if (noted.get(id) === n) (isOne ? alone : several).push([id, n]);
    }
  };
  all.forEach((c, k) => { if (k !== i && c.good) read(c, (s) => made.cite(k, s)); });
  if (was) read(was, (s) => formatter.marked(was.cite, papers, s));
  const shown = new Map();
  for (const [id, n] of [...alone.filter(([x, m]) => inList.get(x) === m), ...alone, ...inList, ...several]) {
    if (!shown.has(id) && !mates(id).some((x) => shown.get(x) === n)) shown.set(id, n);
  }
  const elsewhere = new Set([...uncited, ...all.flatMap(({ cite }, k) => (k === i ? [] : idsOf(cite)))]);
  for (const id of mine.filter((x) => !shown.has(x))) {
    const others = mates(id).filter((x) => x !== id);
    const n = 1 + Math.max(others.filter((x) => elsewhere.has(x) || shown.has(x)).length, ...others.map((x) => shown.get(x) || 0), ...(inUse.get(id) || []));
    shown.set(id, n > 1 || others.some((x) => mine.includes(x)) ? n : 0);
  }
  return new Map(mine.map((id) => [id, shown.get(id)]));
}
// {inList: Map of ID -> the letter the paper has in the lists, inUse: Map of ID -> all letters that its author and year have there}.
function lettersInList(ids, made, lists) {
  const [inList, inUse] = [new Map(), new Map()];
  const lines = linesOf(lists).flat().map(inOneLine);
  if (!lines.length) return { inList, inUse };
  const left = lines.slice();
  for (const { id, html } of made.entries(ids).filter((e) => ids.includes(e.id))) {
    const pieces = piecesOf(html, ids);
    if (!pieces.ids.length) continue;
    const pattern = whole(pieces);
    const k = left.findIndex((l) => pattern.test(l));
    if (k >= 0) inList.set(id, match(pattern, pieces.ids, left.splice(k, 1)[0]).get(id));
    const start = new RegExp(`^${asPattern(pieces.parts[0])}${LETTER}?(?![\\p{L}\\d])`, "u");                // one without a letter counts as a
    inUse.set(id, lines.map((l) => start.exec(l)).filter(Boolean).map((m) => valueOf(m[1]) || 1));
  }
  return { inList, inUse };
}

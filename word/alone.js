// A citation written by itself while the rest of the document waits for Update ("Number as you go"). No Office here, so it can be tested.
//
// In a style with numbers, a paper that is cited already keeps its number, and a new one gets the next free one. In a style with names the
// same goes for the letters of "2020a". Both are read from what the document shows, and not worked out from the order of the text: since the
// last Update citations may have been added, moved or deleted. Nothing is noted in the document for this, so neither Undo nor a Refresh in
// Zotero can make such a note wrong.

import { citationCode } from "./zotero.js?v=0.8.0";
import { htmlRuns, plainText, runsRtf } from "./richtext.js?v=0.8.0";
import { isAsNoted, note } from "./noted.js?v=0.8.0";
import { leavesOutYear, yearless } from "./shown.js?v=0.8.0";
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
      const all = good.map((c, k) => ({ cite: given[k], text: k !== place && isOurs(c) ? withoutOwn(c.text, given[k].citationItems) : "" }));
      const was = !isNew && good[good.length - 1].index === citations.length ? all.pop() : null;
      if (isNew) {
        papers[BETWEEN] = { type: "article", title: BETWEEN };
        all.splice(place, 0, { cite: { noteIndex: Math.max(0, lastNote - 1), citationItems: [{ id: BETWEEN }] }, text: "" });
      }
      const [cites, i] = [all.map((c) => c.cite), all.findIndex((c) => c.cite === given[place])];
      noYear = yearless(cites, papers, uncited, formatter).get(i);
      runs = noYear || htmlRuns(formatter.withLetters(cites, i, papers, uncited, (made) => lettersFor(made, { all, i, was, uncited, lists })));
    }
  }
  if (isUnprinted(runs)) return null;
  note(data.properties, runs, open);
  if (noYear) data.properties.custom = runsRtf(runs); else delete data.properties.custom;
  return runs;
}

// Whether a citation has the text the program gave it. `c`: as `prepare` returns it.
function isOurs({ data, text }) {
  const { dontUpdate, custom } = data.properties;
  return !dontUpdate && (!custom || leavesOutYear(data)) && isAsNoted(data.properties, text);
}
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
    const all = ids.length && isOurs(good[i]) ? papersIn(text, items, ids.length) : null;
    if (!all) {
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

// ------------------------------------------------------------------ the letters of "2020a": 1 for a, 2 for b, 0 for none
// Behind a year, or as in "n.d.-a", also with a full stop behind it, as in a list. Labels, as in "KiLe20a", have two digits (`hasLabels`). No
// lookbehind in these files: Safari has it since 16.4 only, and Word for Mac uses the Safari of the Mac.
const letters = (before) => new RegExp(`(${before})([a-z](?:\\s?[,\\u2010-\\u2015-]\\s?[a-z](?![\\p{L}\\d.]))*)(?![\\p{L}\\d]|\\.\\p{L})`, "gu");
const [LETTERS, LABELS] = [letters("\\d{4}-?|\\p{L}\\.?-"), letters("\\d{4}-?|\\p{L}\\.?-|\\p{L}\\d\\d")];
const inOneLine = (text) => text.replace(/\s+/g, " ").trim();
const withoutLetters = (text, hasLabels) => text.replace(hasLabels ? LABELS : LETTERS, (_, before) => before.replace(/-$/, ""));
// [{n, at: where it is}], and each one of "a–c".
function lettersIn(text, hasLabels) {
  return [...text.matchAll(hasLabels ? LABELS : LETTERS)].flatMap((m) => {
    const all = m[2].match(/[a-z]|[\u2010-\u2015-]/g).map((c) => (/[a-z]/.test(c) ? c.charCodeAt(0) - 96 : null));
    return all.flatMap((n, k) => (n !== null ? [n] : Array.from({ length: Math.max(0, all[k + 1] - all[k - 1] - 1) }, (_, j) => all[k - 1] + j + 1)))
      .map((n) => ({ n, at: m.index + m[1].length }));
  });
}
// What stands in front of the letters in `text`: "2020", "n.d." or, for a label, "KiLe20".
const inFrontOfLetters = (text, hasLabels) => lettersIn(text, hasLabels).map(({ at }) => (/[\p{L}\d.]+$/u.exec(text.slice(0, at).replace(/-$/, "")) || [""])[0]);
// The letters behind such words in `text`, 0 where there is none: a letter may have come later than the text. null if one of the words isn't there.
function lettersBehind(words, text) {
  const found = [];
  for (const word of words) {
    const m = word ? new RegExp(`${word.replace(/\./g, "\\.")}(?:-?([a-z]))?(?![\\p{L}\\d])`, "u").exec(text) : null;
    if (!m) return null;
    text = text.slice(m.index + m[0].length);
    found.push(m[1] ? m[1].charCodeAt(0) - 96 : 0);
  }
  return found;
}

// The letters of the citation `i` of `all` ([{cite, text: what it shows, "" if that doesn't count}]): Map of ID -> 1 for a, 0 for none. `made`:
// what an Update would print now (cite.js); `was`: the citation before an edit, as in `all`, or null.
function lettersFor({ texts, papers, mates, letterOf, entries, hasLabels }, { all, i, was, uncited, lists }) {
  const mine = [...new Set(papers[i])].sort((a, b) => letterOf(a) - letterOf(b));
  const wanted = new Set(mine.flatMap(mates));
  const { inList, taken } = lettersInList(entries.filter((e) => wanted.has(e.id)), letterOf, lists, hasLabels);
  // What the citations show, those of one paper first, and of these the ones that the list agrees with. No letter goes to two papers.
  const isWanted = (ids) => ids.some((id) => wanted.has(id));
  const seen = all.map(({ text }, k) => ({ text, ids: papers[k] }));
  if (was) {
    const ids = was.cite.citationItems.map((it) => it.id).filter((id) => wanted.has(id));
    seen.push({ text: was.text, ids: ids.length === papers[i].length && ids.every((id) => papers[i].includes(id)) ? papers[i] : ids });
  }
  const words = new Map();                             // ID -> what stands in front of its letter
  papers.forEach((ids, k) => {
    if (!isWanted(ids)) return;
    const own = inFrontOfLetters(withoutOwn(plainText(htmlRuns(texts[k])), all[k].cite.citationItems), hasLabels);
    if (own.length === ids.length) ids.forEach((id, x) => words.set(id, own[x]));
  });
  const [alone, several] = [[], []];
  for (const { text, ids } of seen.filter((c) => c.text && isWanted(c.ids))) {
    let found = lettersIn(text, hasLabels).map((l) => l.n);
    const isOne = new Set(ids).size === 1;
    if (found.length !== ids.length) {
      found = lettersBehind(ids.map((id) => words.get(id)), text) || (isOne && !found.length && /\d{4}/.test(text) ? ids.map(() => 0) : []);
    }
    if (found.length) (isOne ? alone : several).push(...ids.map((id, x) => [id, found[x]]));
  }
  const shown = new Map();
  for (const [id, n] of [...alone.filter(([x, m]) => inList.get(x) === m), ...alone, ...inList, ...several]) {
    if (wanted.has(id) && !shown.has(id) && !mates(id).some((x) => shown.get(x) === n)) shown.set(id, n);
  }
  const elsewhere = new Set([...uncited, ...all.flatMap(({ cite }, k) => (k === i ? [] : idsOf(cite)))]);
  for (const id of mine.filter((x) => !shown.has(x))) {
    const group = mates(id);
    shown.set(id, 1 + Math.max(group.filter((x) => elsewhere.has(x)).length, ...group.flatMap((x) => [shown.get(x) || 0, ...(taken.get(x) || [])])));
  }
  return new Map(mine.map((id) => [id, shown.get(id)]));
}
// {inList: Map of ID -> the letter the paper has in the lists, taken: Map of ID -> all letters that its author and year have there}.
function lettersInList(entries, letterOf, lists, hasLabels) {
  const [inList, taken] = [new Map(), new Map()];
  const lines = linesOf(lists).flat().map(inOneLine);
  for (const { id, html } of entries) {
    const text = inOneLine(plainText(htmlRuns(html)));
    const own = lettersIn(text, hasLabels);
    const k = own.findIndex(({ n }) => n === letterOf(id));
    if (k < 0) continue;
    const bare = withoutLetters(text, hasLabels);
    const line = lines.find((l) => withoutLetters(l, hasLabels) === bare);
    const there = line === undefined ? null : lettersIn(line, hasLabels);
    if (there && there.length === own.length) inList.set(id, there[k].n);
    else if (there && there.length === own.length - 1) inList.set(id, 0);
    const start = text.slice(0, own[k].at);
    taken.set(id, lines.filter((l) => l.startsWith(start)).map((l) => lettersIn(l, hasLabels)[k]).filter((x) => x && x.at === start.length).map((x) => x.n));
  }
  return { inList, taken };
}

// Works out what a Refresh has to write, from what the document holds now. No Office here, so it can be tested.
//
// The rules, the same as Zotero's:
// - Citations count in the order they stand in the document. References that share a URI are one reference.
// - A citation's text belongs to the program, unless the person changed it. Zotero notes the text it wrote
//   (plainCitation); if the document shows something else, the person is asked, and nothing is written until they
//   answer. "Keep mine" is noted as dontUpdate, which Zotero respects too.
// - A citation without its year is the exception: Zotero needs its text noted as the person's own (shown.js), but the program
//   wrote it, so it is written again like all others.
// - Only what differs is written: in a style with numbers, a citation that only gets another number keeps its data (noted.js).

import {
  ITEM_URI, citationCode, florilegiumId, itemForDocument, listCode, namesOf, newCitation, onlyInDocument, parseCitation,
  parseList, randomId, sameWork,
} from "./zotero.js?v=0.8.0";
import { bareOf, isBare, saysNothing } from "../shared/bibliography.js?v=0.8.0";
import { FLAGS, htmlRuns, mergeRuns, plainText, rtfRuns, runsRtf, sameRuns, sameText } from "./richtext.js?v=0.8.0";
import { isAsNoted, isOpen, note, notedRuns } from "./noted.js?v=0.8.0";
import { inOrder, inSentence, leaveOutYear, leavesOutYear, yearless } from "./shown.js?v=0.8.0";
import { citedTheSame, readMarker } from "./typed.js?v=0.8.0";
import { areNumbered, newEntries, textLines, typedInto, withTheirs, writtenFront } from "./byhand.js?v=0.8.0";

// A citation as the person knows it, to find it again after they answered a question about it.
export const nameOfCitation = (c) => `${c.raw}\n${c.text}`;

// Whether a citation (its code) cites what a text marker says.
export function saysTheSame(text, raw) {
  const marker = readMarker(text);
  if (!marker) return false;
  const { data, problem } = parseCitation(raw);
  if (problem || marker.papers.length !== data.citationItems.length) return false;
  // Papers of one author and year may have changed places since (inLetterOrder in cite.js).
  const isInOrder = marker.unsorted || data.properties.unsorted;
  const left = marker.papers.slice();
  return data.citationItems.every((it, i) => {
    const k = left.findIndex((p) => p && citedTheSame({ ...it, id: florilegiumId(it.uris || []) }, p) && (!isInOrder || p === marker.papers[i]));
    if (k >= 0) left[k] = null;
    return k >= 0;
  });
}
// Whether Undo stopped in the middle of what Florilegium wrote there: "[?]", which a new citation shows until its text is there, or
// the citation's own text marker, which it shows until it is text (writeMarkers in document.js). Nobody changed that by hand.
export const isHalfDone = ({ raw, text }) => text === "[?]" || saysTheSame(text, raw);

// Parts of a reference's data that no style prints: a difference there is no reason to write a citation again.
const UNPRINTED = new Set(["id", "abstract", "note", "source", "call-number", "keyword", "annote", "citation-key"]);
const plainly = (v) => (Array.isArray(v) ? v.map(plainly) : v && typeof v === "object"
  ? Object.keys(v).sort().map((k) => [k, plainly(v[k])]) : String(v));
const printed = (item) => JSON.stringify(plainly(Object.fromEntries(
  Object.entries(item || {}).filter(([k]) => !UNPRINTED.has(k)))));

// ------------------------------------------------------------------ which references a document cites
// `citations`: [{raw, text, noteIndex}] in document order. Returns {cites, refs}: each citation with its parsed data
// (or its problem) and its items' references; each reference with every URI it goes by and the first data found.
export function readReferences(citations) {
  const byName = new Map();
  const live = (ref) => { while (ref.into) ref = ref.into; return ref; };
  const all = [];
  const cites = citations.map((c, index) => {
    const { data, problem } = parseCitation(c.raw);
    if (problem) return { ...c, index, problem, items: [] };
    const items = data.citationItems.map((item) => {
      const names = namesOf(item);
      const known = [...new Set(names.filter((n) => byName.has(n)).map((n) => live(byName.get(n))))];
      let ref = known[0];
      if (!ref) { ref = { key: "r" + all.length, uris: [], data: null }; all.push(ref); }
      for (const other of known.slice(1)) {            // this item shows that two of them are one
        other.into = ref;
        ref.uris.push(...other.uris.filter((u) => !ref.uris.includes(u)));
        ref.data = ref.data || other.data;
      }
      names.forEach((n) => byName.set(n, ref));
      ref.uris.push(...item.uris.filter((u) => !ref.uris.includes(u)));
      ref.data = ref.data || item.itemData || null;
      return { item, ref };
    });
    return { ...c, index, data, items };
  });
  for (const c of cites) for (const it of c.items) it.ref = live(it.ref);
  const refs = all.filter((r) => !r.into);
  for (const r of refs) r.id = florilegiumId(r.uris);
  return { cites, refs, find: (name) => (byName.has(name) ? live(byName.get(name)) : null) };
}

// The references to ask Florilegium for, by their ID there.
export function idsToFetch(citations, lists = [], listed = []) {
  const ids = [...readReferences(citations).refs.map((r) => r.id), ...listed.map((k) => florilegiumId(k.uris))];
  for (const l of lists) {
    const { data } = parseList(l.raw);
    for (const uris of (data ? data.uncited : [])) ids.push(florilegiumId(uris));
  }
  return [...new Set(ids.filter(Boolean))];
}

// ------------------------------------------------------------------ a Refresh
// `citations` and `lists` (reference lists): [{raw, text, noteIndex}] in document order; `formatter`: see cite.js;
// `library`: Florilegium's data by ID, for what it still knows (empty when it is closed); `answers`: Map of
// nameOfCitation -> "keep" or "replace", for citations the person changed by hand.
// `listed`: the papers Florilegium put only in the reference list, with their data ([{uris, itemData}], unformatted.js).
// `ours`: what Florilegium has written into citations before (createOurs): an Undo may have stopped at one of those texts.
// `byHand`: what becomes of words that were typed into an entry of a list (byhand.js): "keep" leaves them, "tell" writes the entry anew
// and gives them as `typedOver`: [{line, words}]. `before`: with another style, the formatter of the old one: such words are found by that.
// `wrote`: the entries this session has written into the lists, and `last`: the papers they had last (see typedInto), to tell such words from another paper's entry.
// `theirs`: the lines that are no entry and were left in a list before (typedInto); `stays`: those that are left now, [{line, isUnsure}], with "keep".
// `isOther`: the lists are in a style that isn't known.
// Returns {citations: [{index, code?, runs?, text}], lists: [...], questions, kept, broken, listProblems, references,
// onlyListed, twins, unprinted, unlisted: the papers for which the style has nothing to print in the list, without authors and title, layout, reread, typedOver, stays, entries: [{paper, text, front}] of the lists, for `wrote`, `front` being the list's own number as it stands there, texts: what the lists say then,
// uncopied: the papers that Florilegium put only in the list, but `listed` has no copy of (a Florilegium from before 0.7.0 throws those away)}. An `index` counts in the `citations` or `lists` given here. `reread`: Zotero has
// to read the whole document again (zotero.js says when).
export function planRefresh({ citations, lists = [], formatter, library = {}, answers = new Map(), listed = [], ours = createOurs(), byHand = "", before = null, wrote = new Map(), last, theirs = new Map(), isOther = false }) {
  const { good, broken, data, listPlans, uncited, given, papers } = prepare({ citations, lists, library, listed });
  const made = formatter.format(given, data, uncited);
  const noYears = yearless(given.map((c, i) => inOrder(c, made.orders[i])), data, uncited, formatter);

  const out = { citations: [], lists: [], questions: [], kept: [], broken, listProblems: [], unprinted: [], unlisted: [],
    references: new Set(good.flatMap((c) => c.items.map((it) => it.ref.key))).size, onlyListed: uncited.length,
    twins: twins(good, data), layout: made.list, reread: false, typedOver: [], stays: [], entries: [], texts: [], uncopied: (listPlans[0] || {}).uncopied || [] };
  const usedIds = new Set();
  good.forEach((c, i) => {
    const runs = noYears.get(i) || htmlRuns(made.citations[i]);
    if (isUnprinted(runs)) {
      out.unprinted.push({ index: c.index, text: c.text });      // the style prints nothing for it: its text stays
      usedIds.add(c.data.citationID);
      return;
    }
    const open = !noYears.has(i) && made.open[i] ? htmlRuns(made.open[i]) : null;
    planCitation(c, runs, { answers, library, usedIds, out, ours, noYear: noYears.has(i), open, order: made.orders[i] });
  });
  const about = createAbout({ citations, lists, listed, library, formatter, data, count: good.length });
  const was = before && listPlans.length ? before.format(given, data, uncited).list : null;
  listPlans.forEach((l, index) => planList(l, index, made.list, out, good.length + uncited.length, { byHand, about, was, wrote, last, theirs, isOther, papers, data }));
  return out;
}

// What else an entry of the list may say, by its paper's key: {texts, data} (byhand.js). With the document's own data, if the library has
// other data by now; that takes citeproc a while, so only if somebody asks. And with all data the citations of a paper carry: a new one in front may have
// what the library says now, while the list still has what the others say.
function createAbout({ citations, lists, listed, library, formatter, data, count }) {
  let [own, made] = [null, null];
  const look = () => {
    const was = prepare({ citations, lists, listed });
    const items = new Map();
    was.good.forEach((c) => c.items.forEach(({ item, ref }) => { if (item.itemData) items.set(ref.key, (items.get(ref.key) || new Set()).add(item.itemData)); }));
    return { ...was, items };
  };
  const print = () => {
    const isOther = own.good.length === count && Object.keys(own.data).some((key) => printed(own.data[key]) !== printed(data[key]));
    const list = isOther ? formatter.format(own.given, own.data, own.uncited).list : null;
    return new Map(((list && list.entries) || []).map((e) => [e.id, plainText(htmlRuns(e.html))]));
  };
  return (id) => {
    own = own || look();
    return {
      get texts() { made = made || print(); return made.has(id) ? [made.get(id)] : []; },
      data: [...new Set([data[id], own.data[id], ...(own.items.get(id) || [])])].filter(Boolean),
    };
  };
}

export const isUnprinted = (runs) => !runs.length || /\[CSL STYLE ERROR|\[NO_PRINTED_FORM\]/.test(plainText(runs));

// The citations that can't be read: [{index, text, why}]. `cites`: from readReferences.
export function unreadable(cites, library = {}) {
  return cites.flatMap((c) => {
    const why = c.problem || (c.items.some((it) => !it.ref.data && !library[it.ref.id]) ? "it doesn't carry its reference" : "");
    return why ? [{ index: c.index, text: c.text, why }] : [];
  });
}

// What the formatter needs to know of the whole document: {good: the citations that can be read, broken, data: key -> CSL-JSON,
// uncited: the keys only the list shows, given: the citations as cite.js takes them, listPlans, papers: key -> a name of the paper that lasts}.
export function prepare({ citations, lists = [], library = {}, listed = [] }) {
  const { cites, refs, find } = readReferences(citations);
  const broken = unreadable(cites, library);
  const stuck = new Set(broken.map((b) => b.index));
  const good = cites.filter((c) => !stuck.has(c.index));

  const data = {};
  for (const r of refs) {
    const now = library[r.id] || r.data;
    if (now) data[r.key] = oneLine(now);
  }
  const listPlans = lists.map((l, i) => readList(l, find, library, data, good, i ? [] : listed));
  const uncited = [...new Set(listPlans.flatMap((l) => l.uncited || []))];
  const given = good.map((c) => ({
    noteIndex: c.noteIndex,
    unsorted: Boolean(c.data.properties.unsorted),
    keepsOrder: isKept(c.data),
    citationItems: c.items.map(({ item, ref }) => citeItem(item, ref.key)),
  }));
  const papers = new Map([...refs.map((r) => [r.key, r.id || r.uris[0]]), ...uncited.map((key) => [key, key.slice(2)])]);
  return { good, broken, data, listPlans, uncited, given, papers };
}
// Whether the person wants to keep its text: "kept" or "custom", or "" if it is Florilegium's.
const isKept = ({ properties, ...data }) => (properties.dontUpdate ? "kept" : properties.custom && !leavesOutYear({ properties, ...data }) ? "custom" : "");

// "Kim et al. (2020)" for new citations of one paper each (`fresh`: their data): the pieces to put in the text, {text} or {data},
// a citation without its author. The rest as in planRefresh.
export function sentenceOf(fresh, { citations, lists = [], formatter, library = {}, listed = [], and }) {
  const news = fresh.map((data) => ({ raw: citationCode(data), text: "", noteIndex: 0 }));
  const { good, given, data, uncited } = prepare({ citations: [...citations, ...news], lists, library, listed });
  const keys = good.slice(-news.length).map((c) => c.items[0].ref.key);
  let k = -1;
  return inSentence(keys, { citations: given.slice(0, -news.length), data, uncited, formatter, and }).map((p) => {
    if (p.text !== undefined) return p;
    k += 1;
    fresh[k].citationItems[0]["suppress-author"] = true;
    return { data: fresh[k] };
  });
}

const citeItem = (item, id) => {
  const out = { id };
  for (const k of ["locator", "label", "prefix", "suffix", "suppress-author", "author-only"]) {
    if (item[k] !== undefined && item[k] !== "" && item[k] !== false) out[k] = item[k];
  }
  if (item["author-only"] === false) out["author-only"] = false;     // without the year (shown.js)
  return out;
};
const oneLine = (item) => (/[\r\n]/.test(item.title || "")
  ? { ...item, title: item.title.replace(/\s*[\r\n]+\s*/g, " ") } : item);

// The texts Florilegium has written into citations, by their IDs. Its text and its code are two steps for Undo, and an Undo of a new
// number can stop between them: nobody changed that citation by hand, though its code says another text.
export function createOurs() {
  const texts = new Map();                             // ID -> Map of text -> runs
  const learn = (id, runs) => { if (id && runs.length) texts.set(id, (texts.get(id) || new Map()).set(plainText(runs), runs)); };
  return {
    find: (id, text) => [...(texts.get(id) || new Map())].filter(([known]) => sameText(known, text)).map(([, runs]) => runs)[0] || null,
    // `written`: planRefresh's citations.
    learn(written) {
      for (const { runs, before, data, was, isAsked } of written) {
        if (!runs) continue;
        [was, data.citationID].forEach((id) => { learn(id, runs); if (!isAsked) learn(id, before); });
      }
    },
  };
}

// `runs`: its text now; `open`: the same with a "#" for each number, or null (noted.js); `order`: that of its papers, if they get another
// (inLetterOrder in cite.js). The data has it too then, or Zotero would print them the other way round.
function planCitation(c, runs, { answers, library, usedIds, out, ours: written, noYear, open, order }) {
  const props = c.data.properties;
  const text = plainText(runs);
  // Copying a citation in the text copies its ID too: from the second one on, it gets its own.
  const copied = !c.data.citationID || usedIds.has(c.data.citationID);
  usedIds.add(c.data.citationID);
  const ours = leavesOutYear(c.data);                  // its own text (`custom`) is Florilegium's then
  const kept = isKept(c.data);
  const data = JSON.parse(JSON.stringify(c.data));
  const halfDone = isHalfDone(c);
  const isOther = !isAsNoted(props, c.text);
  const earlier = !kept && isOther ? written.find(c.data.citationID, c.text) : null;
  const changedByHand = !kept && isOther && !sameText(text, c.text) && !halfDone && !earlier;
  const answer = changedByHand ? answers.get(nameOfCitation(c)) : null;
  if (changedByHand && !answer) {
    out.questions.push({ index: c.index, name: nameOfCitation(c), now: c.text, would: text });
    return;
  }
  // Its data, also where the text is kept: the first citation of a paper decides which details Zotero uses. What changes here
  // needs a new ID (zotero.js).
  let again = copied;
  data.properties.noteIndex = c.noteIndex;
  c.items.forEach(({ ref }, k) => {
    const it = data.citationItems[k];
    const embedded = onlyInDocument(it);
    const joined = ref.uris.filter((u) => !it.uris.includes(u));
    if (joined.length) { it.uris.push(...joined); again = true; out.reread = true; }
    if (!it.uris.length) it.uris = [ref.anonymous || (ref.anonymous = "urn:florilegium:embedded:" + randomId())];
    const fresh = library[ref.id];
    if (!it.itemData) it.itemData = fresh || ref.data;
    else if (fresh && printed(fresh) !== printed(it.itemData)) {
      it.itemData = fresh;
      again = true;
      if (embedded) out.reread = true;
    }
    if (it.id === undefined) it.id = it.itemData.id;
  });
  if (ours && !kept && answer !== "keep") {
    if (noYear) data.properties.custom = runsRtf(runs); else delete data.properties.custom;
    if (data.properties.custom !== props.custom) again = true;
  }
  if (order && !kept && answer !== "keep") { data.citationItems = inOrder(data, order).citationItems; again = true; }
  if (again) data.citationID = randomId();

  const write = { index: c.index, text: c.text, was: c.data.citationID, isAsked: changedByHand };
  if (answer === "keep") Object.assign(data.properties, { dontUpdate: true, plainCitation: c.text });
  if (kept || answer === "keep") {
    out.kept.push({ index: c.index, text: c.text, would: text, why: kept || "kept" });
  } else {
    const before = notedRuns(props, c.text);
    const sameLook = sameRuns(before, runs) || (unformatted(before) && unformatted(runs));
    if (!sameText(text, c.text) || !sameLook) Object.assign(write, { text, runs, before: halfDone ? [] : earlier || before });
    if (open && isOpen(props) && sameRuns(rtfRuns(props.formattedCitation), open)) {
      // Whatever its numbers are now, its data is right.
    } else if (open && (write.runs || isOpen(props) || citationCode(data) !== citationCode(c.data))) {
      note(data.properties, runs, open);
    } else {
      data.properties.formattedCitation = sameRuns(before, runs) && !isOpen(props) ? props.formattedCitation : runsRtf(runs);
      data.properties.plainCitation = write.runs ? text : c.text;
    }
  }
  const code = citationCode(data);
  if (code !== citationCode(c.data)) write.code = code;
  if (write.code || write.runs) out.citations.push({ ...write, data });
}

const unformatted = (runs) => !runs.some((r) => FLAGS.some((f) => r[f]));

// ------------------------------------------------------------------ the reference list
function readList(l, find, library, data, good, listed) {
  const { data: settings, problem } = parseList(l.raw);
  if (problem) return { ...l, problem };
  const refOf = (uris) => namesOf({ uris }).map(find).find(Boolean);
  const cited = new Set(good.flatMap((c) => c.items.map((it) => it.ref.key)));
  const [uncited, uncopied] = [[], []];
  let absent = 0;
  const isCited = (uris) => { const ref = refOf(uris); return Boolean(ref && cited.has(ref.key)); };
  // Zotero takes papers it doesn't know out of the list; what Florilegium put there comes back.
  const back = listed.filter((k) => !isCited(k.uris) && !settings.uncited.some((uris) => sharesUri(uris, k.uris)));
  settings.uncited.push(...back.map((k) => k.uris));
  const omitted = settings.omitted.filter((uris) => isCited(uris) || !listed.some((k) => sharesUri(uris, k.uris)));
  const listKey = (uris) => "u:" + (florilegiumId(uris) || uris[0]);
  for (const uris of settings.uncited) {
    if (isCited(uris)) continue;
    const [own, copy] = [library[florilegiumId(uris)], listed.find((k) => sharesUri(uris, k.uris))];
    const item = own || (copy || {}).itemData;
    if (!item) { absent += 1; continue; }
    if (own && !copy && uris.some((u) => String(u).startsWith(ITEM_URI))) uncopied.push({ uris, itemData: own });
    data[listKey(uris)] = oneLine(item);
    uncited.push(listKey(uris));
  }
  const keysOf = (uris) => { const ref = refOf(uris); return ref ? ref.key : listKey(uris); };
  return { ...l, settings: { ...settings, omitted }, uncited, uncopied, absent, restored: back.length > 0 || omitted.length < settings.omitted.length,
    omitted: new Set(omitted.map(keysOf)),
    custom: new Map(settings.custom.map(([uris, rtf]) => [keysOf(uris), rtf])) };
}

const ownLine = ({ line }) => ({ runs: [{ text: line }] });
const sharesUri = (a, b) => a.some((u) => b.includes(u));

function planList(l, index, made, out, toList, { byHand, about, was, wrote, last, theirs, isOther, papers, data }) {
  const leave = (why) => out.listProblems.push({ index, why });
  if (l.problem) { leave(l.problem); return; }
  if (l.absent) { leave(`it shows ${l.absent} reference(s) added by hand in Zotero, which this file doesn't carry`); return; }
  if (!toList) return;
  if (!made) { leave("this style has no reference list"); return; }
  const entriesOf = (list) => list.entries.map((e, i) => ({ ...e, number: i + 1 })).filter((e) => !l.omitted.has(e.id))
    .map((e) => ({ id: e.id, paper: papers.get(e.id), runs: l.custom.has(e.id) ? numbered(rtfRuns(l.custom.get(e.id)), htmlRuns(e.html), e.number) : htmlRuns(e.html) }));
  const entries = entriesOf(made);
  const all = entries.filter((e) => !isUnprinted(e.runs));
  out.unlisted = [...new Set([...out.unlisted, ...entries.filter((e) => (isUnprinted(e.runs) || saysNothing(plainText(e.runs))) && isBare(data[e.id])).map((e) => bareOf(data[e.id]))])];
  if (entries.length && !all.length) { leave("this style prints nothing in it for the papers of this document, so what stands in it may be out of date"); return; }
  const old = was ? entriesOf(was).filter((e) => !isUnprinted(e.runs)) : [];
  // With the entries of the old style: if this stops halfway, the next Update finds them in the list, and the settings say the new style by then.
  const [inOld, inAll] = [[old, was], [all, made]].map(([some, list]) => some.length > 0 && areNumbered(some.map(({ runs }) => plainText(runs)), list.entries.length));
  const mine = [[old, inOld], [all, inAll]].flatMap(([some, isNumbered]) => some.map(({ paper, runs }) => ({ paper, text: plainText(runs), front: writtenFront(plainText(runs), isNumbered) })));
  const typed = byHand ? typedInto(l.text, was ? old : all, about, { wrote, last, theirs, isOther, isNumbered: was ? inOld : inAll, isAsked: byHand === "tell" }) : [];
  // What the list says when this session writes it for the first time was typed by nobody either, as far as it knows: an Undo may bring it back.
  if (!wrote.size) mine.push(...textLines(l.text).filter((line) => line.trim() && !typed.some((x) => x.line === line)).map((text) => ({ paper: null, text, front: writtenFront(text, true) })));
  out.entries.push(...mine);
  if (byHand === "keep") {
    typed.filter((x) => x.entry !== null).forEach(({ entry, is }) => { all[entry].runs = withTheirs(all[entry].runs, is, inAll); });
    const whole = typed.filter((x) => x.entry === null);                                // lines of their own stay where they are
    out.stays.push(...whole.map(({ line, isUnsure }) => ({ line, isUnsure })));
    all.splice(0, all.length, ...whole.filter((x) => x.after < 0).map(ownLine), ...all.flatMap((e, i) => [e, ...whole.filter((x) => x.after === i).map(ownLine)]));
  }
  else out.typedOver.push(...typed.map(({ entry, line, words, near, isUnsure, isInRow }) => ({ line, words, near, ...(entry === null ? { isOwn: true, isUnsure, isInRow } : {}) })));
  const merged = mergeRuns(all.flatMap(({ runs }, i) => (i ? [{ text: "\n" }, ...runs] : runs)));
  const text = plainText(merged);
  out.texts.push(text);
  // Zotero misses a list's settings when the space in front of its code is gone, and Mendeley's code has none.
  const settings = l.settings.uncited.length + l.settings.omitted.length + l.settings.custom.length;
  const code = l.restored || !/^\s*ADDIN ZOTERO_BIBL\b/.test(l.raw) || (settings && !l.raw.startsWith(" ")) ? listCode(l.settings) : null;
  const write = { index, ...(code ? { code } : {}) };
  if (!sameText(text, l.text)) Object.assign(write, { text, runs: merged, fresh: newEntries(l.text, all, wrote) });
  if (write.code || write.runs) out.lists.push(write);
}

// An entry changed by hand in Zotero carries the number it had then. `now`: what the style writes for it. Its number, `number`, is
// taken where both start with one in the same way, "(3)" or "3." and so on.
const NUMBER = /^([^\p{L}\p{N}]{0,2})(\d+)([^\p{L}\p{N}])/u;
function numbered(runs, now, number) {
  const [was, is] = [runs, now].map((all) => NUMBER.exec(plainText(all)));
  if (!was || !is || was[1] !== is[1] || was[3].trim() !== is[3].trim() || Number(is[2]) !== number) return runs;
  let at = 0;
  return runs.map((r) => {
    const from = was[1].length - at;
    at += r.text.length;
    return from >= 0 && from + was[2].length <= r.text.length
      ? { ...r, text: r.text.slice(0, from) + is[2] + r.text.slice(from + was[2].length) } : r;
  });
}

// References with the same DOI but no shared URI (cited from two libraries): Zotero lists both, so Florilegium does too,
// and says so.
function twins(good, data) {
  const seen = [...new Set(good.flatMap((c) => c.items.map((it) => it.ref.key)))];
  const out = [];
  seen.forEach((a, i) => seen.slice(i + 1).forEach((b) => {
    if (sameWork(data[a], data[b])) out.push(String(data[a].title || data[a].DOI));
  }));
  return out;
}

// ------------------------------------------------------------------ citing and editing
// A new citation of Florilegium's `items` (CSL-JSON). If the document already cites the same work under other URIs (a
// coauthor's Zotero), it gets those too, so both programs keep it as one reference.
export function citationOf(items, citations = []) {
  const { refs } = readReferences(citations);
  return newCitation(items.map((item) => {
    const uris = [ITEM_URI + item.id];
    if (!refs.some((r) => r.uris.includes(uris[0]))) {
      const twin = refs.find((r) => r.uris.length && sameWork(r.data, item));
      if (twin) uris.push(...twin.uris);
    }
    return { id: item.id, uris, itemData: itemForDocument(item) };
  }));
}

export const LOCATORS = ["page", "chapter", "section", "paragraph", "figure", "table", "equation", "appendix", "part",
  "volume", "line", "note", "verse"];

// A paper in words, for the windows: {title, line: "Kim et al. 2020"}.
export function inWords(item) {
  const d = item || {};
  const who = (d.author || d.editor || []).map((n) => n.family || n.literal || n.given || "").filter(Boolean);
  const year = d.issued && d.issued["date-parts"] && d.issued["date-parts"][0] ? d.issued["date-parts"][0][0] : "";
  const title = String(d.title || "").replace(/<\/?(?:i|b|em|strong|sub|sup|sc|span)\b[^>]*>/gi, "");
  return { title: title || "(no title)", line: [who.length > 2 ? `${who[0]} et al.` : who.join(" and "), year].filter(Boolean).join(" ") };
}

// What the pane shows of a citation to edit, and that citation again after the edit. `items` keep their place in the
// original (`from`), so moving and removing them is safe.
export function editModel(raw, text) {
  const { data, problem } = parseCitation(raw);
  if (problem) throw new Error(`This citation can't be edited here: ${problem}.`);
  const p = data.properties;
  return {
    raw, text,
    byHand: Boolean(p.dontUpdate || (p.custom && !leavesOutYear(data)) || (!isAsNoted(p, text) && !isHalfDone({ raw, text }))),
    unsorted: Boolean(p.unsorted),
    items: data.citationItems.map((it, from) => ({ from, ...inWords(it.itemData),
      locator: it.locator || "", label: it.label || "page", prefix: it.prefix || "", suffix: it.suffix || "",
      suppressAuthor: Boolean(it["suppress-author"]), leaveOutYear: it["author-only"] === false })),
  };
}

export function applyEdit(model) {
  const { data } = parseCitation(model.raw);
  if (!model.items.length) throw new Error("A citation needs at least one paper. To remove it, delete it in the text.");
  data.citationID = randomId();                        // so Zotero reads it again (zotero.js)
  data.citationItems = model.items.map((m) => {
    const it = { ...data.citationItems[m.from] };
    const set = (key, value) => { if (value) it[key] = value; else delete it[key]; };
    const locator = String(m.locator || "").trim();
    set("locator", locator);
    set("label", locator ? m.label || "page" : "");
    set("prefix", m.prefix);
    set("suffix", m.suffix);
    set("suppress-author", Boolean(m.suppressAuthor));
    return it;
  });
  model.items.forEach((m, k) => leaveOutYear(data, Boolean(m.leaveOutYear), [k]));
  // The next Refresh writes its text again, also if it was changed by hand before: the pane says so.
  if (!isAsNoted(data.properties, model.text)) data.properties.plainCitation = model.text;
  delete data.properties.dontUpdate;
  delete data.properties.custom;
  if (model.unsorted) data.properties.unsorted = true; else delete data.properties.unsorted;
  return citationCode(data);
}

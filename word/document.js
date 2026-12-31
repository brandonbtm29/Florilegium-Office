// Reads and changes the open Word document (Word JavaScript API). What the fields hold is in zotero.js, what a Refresh
// has to write in plan.js; this file only finds the fields and writes what it is told.
//
// Rules it keeps, because a damaged dissertation is worse than a stale number:
// - It writes only in Word on a Mac or a PC. In Word for the web, setting the text of an Addin field can throw and freeze
//   the document (office-js #4891, open in December 2026), so there it only reads.
// - Fields are fetched again in every Word.run and after every step; none is kept from one run to the next.
// - Before writing it checks that the document is still what the plan was made from. The first change is written alone,
//   read back, and only if Word took it do the others follow. At the end everything is read back once more.
// - Track Changes is paused while it writes: with it on, a field shows its old and new text together, and Zotero then
//   takes every citation for one changed by hand.

import { EXTRAS_NS, PREF_KEY, citationCode, extrasXml, fieldKind, listCode, parseCitation, parseExtras } from "./zotero.js?v=0.8.0";
import { FLAGS, breaksFirst, plainText, sameText } from "./richtext.js?v=0.8.0";
import { END, MARKERS, START, beginningOf, looksLike, looksRight, whyNoMarker } from "./typed.js?v=0.8.0";
import { isAsNoted, isOpen } from "./noted.js?v=0.8.0";
import { saysTheSame } from "./plan.js?v=0.8.0";
import { changesOf, nameOf } from "./entries.js?v=0.8.0";
import { entryLike, hasNewWords, isTypedInto, newIn, typedBetween } from "./byhand.js?v=0.8.0";
import { LIST_STYLES, looksOf, onePiece, stylesOf, trackedIn } from "./onepiece.js?v=0.8.0";

/* global Office, Word */

const BATCH = 20;                                      // citations written per round trip
const LIST_BATCH = 150;                                // pieces of text of the reference list per round trip
export const EMPTY_LIST_TEXT = "{Bibliography}";       // what Zotero shows in a list that has nothing to list yet

// ------------------------------------------------------------------ what this Word can do
export function support() {
  const { requirements, platform } = Office.context;
  const is = (name) => platform === ((Office.PlatformType || {})[name] || name);
  if (!requirements.isSetSupported("WordApi", "1.5")) {
    return { read: false, write: false, why: "This Word is too old for citations. It needs Microsoft 365 or Word 2024: " +
      "version 2302 or later on Windows, 16.70 or later on a Mac. Nothing in this document is changed." };
  }
  if (is("Mac") || is("PC")) return { read: true, write: true, why: "" };
  if (is("OfficeOnline")) {
    return { read: true, write: false, why: "Word for the web can't change citations safely yet: a known Microsoft bug can " +
      "freeze the document. Your citations are safe here and you can keep writing. To cite, edit or refresh, open " +
      "this document in Word on your computer." };
  }
  return { read: true, write: false, why: "Citations can be changed in Word on a Mac or a PC. Here they can only be read." };
}
export function mustWrite() {
  const s = support();
  if (!s.write) throw new Error(s.why);
}

// ------------------------------------------------------------------ finding the text markers
// Word hangs for good when it searches with wildcards and letters of a marker were deleted with Track Changes; its own Find window does too
// (Word for Mac 16.121). So it is asked for plain text only: where markers start, and then the first "]]" behind each in its paragraph.
// The caller syncs after each of the three; `found` is [{range, home: its paragraph}] then, with `range.text` to read. One that doesn't
// look right (typed.js) reaches to the first "]]", or to the end of its paragraph.
function startsIn(where) {
  const starts = where.search(START);
  starts.load("items/text");
  return { starts, found: [] };
}
function endsOf(hunt) {
  hunt.found = hunt.starts.items.map((start) => {
    const home = start.paragraphs.getFirst();
    const rest = start.expandTo(home.getRange("End"));
    const end = rest.search(END).getFirstOrNullObject();
    end.load("text");
    return { start, home, rest, end };
  });
}
function textsOf(hunt) {
  for (const f of hunt.found) {
    f.range = f.end.isNullObject ? f.rest : f.start.expandTo(f.end);
    f.range.load("text");
  }
}

// ------------------------------------------------------------------ finding the fields
// Every citation and reference list, in document order: {citations, lists} of {raw, text, noteIndex, story, field, at},
// and how many fields of other kinds matter here. A citation in a footnote counts where the footnote's number stands.
// `typed`: the text markers too, in document order: [{text, story, noteIndex, range, before, holds, back}], `before` how many citations
// stand in front of it, `holds`: a field, a note or a picture is in it, `back`: Undo has brought it back (`cameFrom`), `inList`: it stands
// in a reference list. `strays`: what starts like one and can't be one, {text: its beginning, why, inList}. `unfinished`: see fieldKind.
// `headings`: also where the headings stand among them: `sections`, see `sectionsOf`.
// `along`: more to load at the start; a function it returns runs after the first round trip.
// Everything that can go in one round trip does: each takes a noticeable time in Word for Mac.
// Once in a Word.run: when a collection is loaded again, Word doesn't know the fields from the time before ("GeneralException at
// Document._GetObjectByReferenceId", Word for Mac 16.121). Who needs a second look takes another run (inTurns).
async function collect(context, { typed = false, headings = false, along = () => () => {}, where: body = context.document.body } = {}) {
  body.fields.load("items/code");
  const { paragraphs } = body;
  if (headings) paragraphs.load("items/outlineLevel");
  const notes = [body.footnotes, body.endnotes];
  notes.forEach((n) => n.load("items/type"));
  const hunts = typed ? [[{ ...startsIn(body), story: "text", noteIndex: 0, at: null }], [], []] : [];
  // What there is to know about each text marker found.
  const more = (list) => list.forEach((hunt) => {
    textsOf(hunt);
    for (const { range, home } of hunt.found) {
      homes.set(range, home);
      range.fields.load("items/code");
      if (cameFrom.size) home.load("text");
    }
  });
  const next = along();
  await context.sync();
  next();
  const inNotes = notes.map((n, k) => n.items.map((note, i) => {
    const { fields } = note.body;
    fields.load("items/code");
    if (typed) hunts[k + 1].push({ ...startsIn(note.body), story: k ? "endnote" : "footnote", noteIndex: i + 1, at: note.reference });
    return { note, fields };
  }));

  const heads = headings ? paragraphs.items.filter((p) => p.outlineLevel >= 1 && p.outlineLevel <= DEEPEST) : [];
  heads.forEach((p) => p.load("text"));

  const other = { endnote: 0, temp: 0 };
  const unfinished = [];
  const records = (fields, story, noteIndex, at) => fields.items.map((field) => {
    const kind = fieldKind(field.code);
    if (kind === "endnote" || kind === "temp") { other[kind] += 1; return null; }
    if (!kind) return null;
    field.result.load("text");
    if (kind === "unfinished") { unfinished.push({ field, story, noteIndex }); return null; }
    return { kind, field, raw: field.code, story, noteIndex, at: at || field.result };
  }).filter(Boolean);
  let all = records(body.fields, "text", 0, null);
  if (typed) hunts[0].forEach(endsOf);
  await context.sync();
  const later = inNotes.map((list, k) => list.flatMap(({ note, fields }, i) => (
    records(fields, k ? "endnote" : "footnote", i + 1, note.reference))));
  const inNotesToo = hunts.slice(1).flat();
  if (typed) more(hunts[0]);
  inNotesToo.forEach(endsOf);
  const isThere = (list) => list.some(({ found }) => found.length);
  if (later.flat().length || unfinished.some((u) => u.story !== "text") || isThere(hunts.flat())) await context.sync();
  if (isThere(inNotesToo)) { more(inNotesToo); await context.sync(); }
  for (const list of later) all = await merge(context, all, list);
  all.forEach((r) => { r.text = r.field.result.text; });
  const citations = all.filter((r) => r.kind === "citation");
  const holds = (range) => range.fields.items.length > 0 || /[\u0001\u0002]/.test(range.text);     // also a picture, a footnote's number
  const typedIn = hunts.map((list) => list.flatMap(({ found, story, noteIndex, at }) => found.filter(({ range }) => looksRight(range.text)).map(({ range }) => (
    { story, noteIndex, at: at || range, range, text: range.text, isMarker: true, holds: holds(range),
      back: cameFrom.size > 0 && cameFrom.has(cameAs(range, range.text)) }))));
  const own = await inside(context, citations, typedIn.flat());
  const lists = all.filter((r) => r.kind === "bibliography");
  const strays = hunts.flat().flatMap(({ found, story, noteIndex }) => found
    .filter(({ range: { text } }) => looksLike(text) && !looksRight(text) && !citations.some((c) => c.text.includes(text)))
    .map(({ start, range }) => ({ story, noteIndex, range: start, text: start.text, whole: range })));
  (await inside(context, lists, [...typedIn.flat(), ...strays])).forEach((m) => { m.inList = true; });
  // Its citation would stand inside that field: it waits until the field is gone (clearUnfinished).
  const halves = unfinished.map((u) => ({ ...u, text: u.field.result.text }));
  (await inside(context, halves, typedIn.flat())).forEach((m) => { Object.assign(m, { isHalfway: true, isInHalf: true }); });
  const free = typedIn.map((list) => list.filter((m) => !own.has(m)));
  const { markers, placed } = free.flat().length ? await among(context, citations, free) : { markers: [], placed: citations };
  const sections = heads.length ? await sectionsOf(context, placed, heads) : [];
  for (const s of strays) Object.assign(s, { text: beginningOf(s.whole.text), why: whyNoMarker(s.whole.text, holds(s.whole)) });
  return { citations, lists, other, unfinished, markers, strays, sections };
}
const DEEPEST = 3;                                     // the headings to sort citations under: 1.2.3 yes, 1.2.3.4 no

// The headings: [{text, level, citations, markers}], the last two being how many of each stand in front of it.
async function sectionsOf(context, placed, heads) {
  const marks = heads.map((p) => ({ isHeading: true, text: p.text, level: p.outlineLevel, at: p.getRange("Start") }));
  const count = { citations: 0, markers: 0 };
  const out = [];
  for (const r of await merge(context, placed, marks)) {
    if (r.isHeading) out.push({ text: r.text.trim(), level: r.level, ...count });
    else count[r.isMarker ? "markers" : "citations"] += 1;
  }
  return out.filter((h) => h.text);
}

// The markers inside some citations or lists (a Set). An Undo of writeMarkers may stop where a citation shows its text marker. Word finds
// that too, but it is the citation's own text: a citation put in its place would stand inside the other one. A marker that begins in one and ends
// behind it, or the other way round, holds a part of that field, though Word names no field in its range.
async function inside(context, places, markers) {
  const isCut = (text) => /\[\[(?![\s\S]*\]\])|^(?:(?!\[\[)[\s\S])*\]\]/.test(text);
  const pairs = places.filter((c) => /\[\[|\]\]/.test(c.text)).flatMap((c) => markers
    .filter((m) => m.story === c.story && m.noteIndex === c.noteIndex && (c.text.includes(m.text) || isCut(c.text)))
    .map((m) => ({ m, where: m.range.compareLocationWith(c.field.result) })));
  if (pairs.length) await context.sync();
  const [across, all] = [pairs.filter(({ where }) => ACROSS.test(where.value)), pairs.filter(({ where }) => !APART.test(where.value))];
  across.forEach(({ m }) => { m.holds = true; });
  return new Set(all.filter((x) => !across.includes(x)).map(({ m }) => m));
}
const ACROSS = /^Overlaps(Before|After)$/;
const APART = /^(Before|After|AdjacentBefore|AdjacentAfter|Unrelated)$/;

// The text markers replaceMarkers has made citations of, each with the paragraph it stood in then. One that is there again just like
// that was brought back by an Undo, and While You Write leaves it alone until the person clicks Update.
const cameFrom = new Set();
const homes = new WeakMap();                           // the same object every time, so that what was loaded can be read
function paragraphOf(range) {
  if (!homes.has(range)) homes.set(range, range.paragraphs.getFirst());
  return homes.get(range);
}
const cameAs = (range, text) => `${text}\n${paragraphOf(range).text}`;
function remember(range, text) {
  try { cameFrom.add(cameAs(range, text)); } catch { /* its paragraph couldn't be read */ }
  take(stillBack, text);
}
// The texts of those that were there by an Undo at the last look. They still are when more changes in their paragraph: a further
// Undo, or what the person types.
let stillBack = [];
const take = (list, x) => { const i = list.indexOf(x); if (i >= 0) list.splice(i, 1); return i >= 0; };
function knowBack(markers) {
  markers.filter((m) => m.back).forEach((m) => take(stillBack, m.text));
  markers.filter((m) => !m.back).forEach((m) => { m.back = take(stillBack, m.text); });
  stillBack = markers.filter((m) => m.back || m.twin === "undone" || (m.isHalfway && !m.isInHalf)).map((m) => m.text);
}

// {markers: in document order, each with how many citations stand in front of it, placed: both, in document order}.
async function among(context, citations, markers) {
  let all = citations;
  for (const list of markers) all = await merge(context, all, list);
  let before = 0;
  for (const r of all) if (r.isMarker) r.before = before; else before += 1;
  const found = all.filter((r) => r.isMarker);
  // A note counts as one place there. Those behind a marker in the same note don't stand in front of it.
  const sides = found.filter((m) => m.story !== "text").flatMap((m) => citations
    .filter((c) => c.story === m.story && c.noteIndex === m.noteIndex)
    .map((c) => ({ m, where: m.range.compareLocationWith(c.field.result) })));
  if (sides.length) await context.sync();
  sides.forEach(({ m, where }) => { if (IN_FRONT.test(where.value)) m.before -= 1; });
  return { markers: found, placed: all };
}
const IN_FRONT = /^(Before|AdjacentBefore|OverlapsBefore)$/;

// Puts `movers` (in order) among `fixed` (in order) by where they stand in the text. All are looked up at once, each compared with
// several places at a time while there are few of them: among 500 citations that takes three round trips for some markers, and nine
// for hundreds of notes.
async function merge(context, fixed, movers) {
  if (!movers.length || !fixed.length) return fixed.concat(movers);
  const look = movers.map((m) => ({ m, lo: 0, hi: fixed.length }));
  const few = Math.max(1, Math.min(9, Math.floor(200 / movers.length)));
  while (look.some((x) => x.lo < x.hi)) {
    const asked = look.filter((x) => x.lo < x.hi).map((x) => {
      const n = Math.min(few, x.hi - x.lo);
      const places = Array.from({ length: n }, (_, i) => x.lo + Math.floor(((i + 1) * (x.hi - x.lo)) / (n + 1)));
      return { x, places: [...new Set(places)].map((k) => ({ k, where: x.m.at.compareLocationWith(fixed[k].at) })) };
    });
    await context.sync();
    for (const { x, places } of asked) {
      const first = places.find(({ where }) => IN_FRONT.test(where.value));
      const last = places.filter(({ k }) => !first || k < first.k).pop();
      if (first) x.hi = first.k;
      if (last) x.lo = last.k + 1;
    }
  }
  const out = [];
  let k = 0;
  for (let i = 0; i <= fixed.length; i++) {
    while (k < look.length && look[k].lo <= i) out.push(look[k++].m);
    if (i < fixed.length) out.push(fixed[i]);
  }
  return out;
}

const plain = ({ raw, text, noteIndex, story }) => ({ raw, text, noteIndex, story });

// Asks for the settings. The function it returns asks for the rest after a round trip, and gives a function for the result after
// one more.
function askSettings(context) {
  const props = context.document.properties.customProperties;
  props.load("items/key,items/value");
  const parts = context.document.customXmlParts.getByNamespace(EXTRAS_NS);
  parts.load("items/id");
  return () => {
    const xml = parts.items.length ? parts.items[0].getXml() : null;
    return () => ({
      properties: props.items.filter((p) => String(p.key).toUpperCase().startsWith(PREF_KEY + "_"))
        .map((p) => ({ key: p.key, value: String(p.value) })),
      extras: parseExtras(xml ? xml.value : ""),
    });
  };
}
export const readSettings = () => Word.run(async (context) => {
  const next = askSettings(context);
  await context.sync();
  const result = next();
  await context.sync();
  return result();
});

// What the document holds: {citations, lists, other, properties, extras}, all plain data. `typed`: also its text `markers` (and `strays`, see collect),
// [{text, story, noteIndex, before, holds, inList, isTracked, back, twin}], and `markerProblem`: why Word couldn't look for them. An Undo that stopped
// halfway through replaceMarkers leaves a marker with its citation right behind it (`twin`, see `twins`), or with a field that isn't
// one yet (`isHalfway`, also for a marker typed into such a field). `unfinished`: how many such fields there are.
// `headings`: also its `sections` (sectionsOf); without them if Word can't tell.
export async function readDocument({ typed = false, headings = false } = {}) {
  if (headings) try { return await readParts({ typed, headings }); } catch { /* once more without what it may have refused */ }
  if (!typed) return readParts({});
  try { return await readParts({ typed }); } catch (err) { return { ...(await readParts({})), markerProblem: wordError(err) }; }
}
function readParts(what) {
  return Word.run(async (context) => {
    let kept;
    const ask = () => { const next = askSettings(context); return () => { kept = next(); }; };
    const { citations, lists, other, unfinished, markers, strays, sections } = await collect(context, { ...what, along: ask });
    await twins(context, markers, citations, unfinished);
    if (what.typed) knowBack(markers);
    await reviewed(context, [...markers.filter((m) => !m.holds), ...strays]);
    return { citations: citations.map(plain), lists: lists.map(plain), other, unfinished: unfinished.length, ...kept(),
      markers: markers.map(({ range, at, isMarker, isInHalf, twin = "", isHalfway = false, ...m }) => ({ ...m, twin, isHalfway })),
      strays: strays.filter((s) => !s.isGone).map(({ text, why, inList = false }) => ({ text, why, inList })), sections };
  });
}

// With Track Changes, a marker's text has the deleted letters in it until that is accepted, also when all of it was deleted. If Word shows
// deletions in balloons, it hasn't, and the marker is what the person sees.
// Two things never to ask Word for:
// - anything about tracked changes with a field in the range, of whatever kind: Word for Mac may hang for good where a field ends in a change
//   that it doesn't start in (office-js 7085, seen with getTrackedChanges in 16.115). So of a stray, which may reach to the end of its
//   paragraph, only the first letters are asked for, and a citation that was deleted with Track Changes counts until that is accepted.
// - the "Original" text: Word for Mac may crash if there is a form field anywhere in the document (office-js 6085, open in December 2026).
async function reviewed(context, all) {
  if (!all.length || !Office.context.requirements.isSetSupported("WordApi", "1.4")) return;
  try {
    const now = all.map((m) => m.range.getReviewedText("Current"));
    await context.sync();
    all.forEach((m, i) => {
      m.isTracked = now[i].value !== m.text;
      m.isGone = !now[i].value.trim();
    });
  } catch { /* Word can't tell: as it stands, then */ }
}

// Markers with a citation right behind them that says the same, and nothing between the two. Their `twin` is
//   "undone"  if replaceMarkers made that citation of this very marker, so an Undo has brought the marker back: Update takes it out
//   "unsure"  if not: the person may have typed it there, or the add-in was started again since. Update leaves both and says so
// A new line, a tab or the edge of a table cell between them is something: then they are two citations of the same paper.
const madeOf = new Map();                              // the ID of a citation replaceMarkers made -> its marker
async function twins(context, markers, citations, unfinished = []) {
  const together = ({ m, next }) => next && next.story === m.story && next.noteIndex === m.noteIndex;
  const pairs = [...markers.map((m) => ({ m, next: citations[m.before] })).filter((p) => together(p) && (isOf(p.next, p.m) || saysTheSame(p.m.text, p.next.raw))),
    ...markers.flatMap((m) => unfinished.map(({ field, ...u }) => ({ m, next: { ...u, field, raw: field.code, text: field.result.text }, isHalf: true }))).filter(together)];
  if (!pairs.length) return;
  pairs.forEach((p) => { p.whole = p.m.range.expandTo(p.next.field.result); p.whole.load("text"); });
  try { await context.sync(); } catch {                // Word can't stretch a range that far, or can't tell its text
    pairs.forEach(({ m, next, isHalf }) => { if (isHalf) m.isHalfway = true; else if (isOf(next, m)) m.twin = "unsure"; });
    return;
  }
  for (const { m, next, whole, isHalf } of pairs) {
    const [all, marker, text] = [whole.text, m.text, next.text].map((s) => seenText(s));
    const between = all.slice(marker.length, all.length - text.length);
    const code = seenText(next.raw).trimEnd();         // its first space may be missing, but one the person typed counts
    const isNothing = between === "" || [code, code.trimStart()].includes(between.trimEnd());
    if (!all.startsWith(marker) || !all.endsWith(text) || !isNothing) continue;
    if (isHalf) m.isHalfway = true; else m.twin = isOf(next, m) ? "undone" : "unsure";
  }
}
const isOf = (citation, marker) => madeOf.get((parseCitation(citation.raw).data || {}).citationID) === marker.text;
// A range's text without the field marks in it, and without the field's code where Word gives that too. What a person sees stays:
// the end of a paragraph, a line, a page or a table cell, a tab, a picture, a footnote's number, a hyphen that doesn't break.
const seenText = (text, code = "") => {
  const clean = (s) => String(s || "").replace(/[\u0000\u0003-\u0006\u0008\u000f-\u001d\u001f\u200b\u200e\u200f]+/g, "");
  return code ? clean(text).replace(clean(code), "") : clean(text);
};

// ------------------------------------------------------------------ settings
// Zotero's settings (custom properties, see prefsProperties in zotero.js) and Florilegium's own part.
export async function writeSettings({ properties, extras }) {
  mustWrite();
  await Word.run(async (context) => {
    const props = context.document.properties.customProperties;
    props.load("items/key");
    const parts = context.document.customXmlParts.getByNamespace(EXTRAS_NS);
    parts.load("items/id");
    await context.sync();
    if (properties) {
      const wanted = new Set(properties.map((p) => p.key));
      props.items.filter((p) => /^ZOTERO_PREF_\d+$/i.test(p.key) && !wanted.has(p.key)).forEach((p) => p.delete());
      properties.forEach((p) => props.add(p.key, p.value));
    }
    if (extras) {
      if (parts.items.length) parts.items[0].setXml(extrasXml(extras));
      else context.document.customXmlParts.add(extrasXml(extras));
      parts.items.slice(1).forEach((p) => p.delete());
    }
    await context.sync();
  });
}

// ------------------------------------------------------------------ writing
// Track Changes rests while `work` writes. `meanwhile`: the person goes on writing, and what they write has to be tracked. So it is off
// only while Word takes what one round trip brings, not from one to the next.
async function untracked(context, work, meanwhile = false) {
  const mode = await trackingOf(context);
  if (!mode) return work();
  const goOn = meanwhile ? restAtEachTrip(context, mode) : () => {};
  if (!meanwhile) await setTracking(context, "Off");
  return ofRest(work, async () => { goOn(); await setTracking(context, mode); });
}
async function trackingOf(context) {                   // "" if it is off
  const doc = context.document;
  doc.load("changeTrackingMode");
  await context.sync();
  return doc.changeTrackingMode === "Off" ? "" : doc.changeTrackingMode;
}
async function setTracking(context, mode) { context.document.changeTrackingMode = mode; await context.sync(); }
function restAtEachTrip(context, mode) {
  const doc = context.document;
  const { sync } = context;
  doc.changeTrackingMode = "Off";
  context.sync = async () => {
    doc.changeTrackingMode = mode;
    try { await sync.call(context); } catch (err) {    // it stopped before that
      doc.changeTrackingMode = mode;
      await sync.call(context).catch(() => {});
      throw err;
    } finally { doc.changeTrackingMode = "Off"; }      // the first thing in the next one
  };
  return () => { context.sync = sync; doc.changeTrackingMode = mode; };
}
async function ofRest(work, wake) {
  let result;
  let failed = null;
  try { result = await work(); } catch (err) { failed = err; }
  try { await wake(); } catch {
    failed = new Error(`${failed ? failed.message + " " : ""}Track Changes was paused and couldn't be turned on again: ` +
      "turn it on in Word's Review tab.");
  }
  if (failed) throw failed;
  return result;
}

// Work that looks at the document several times takes a Word.run for each: `work(turns)`, with `turns.context`, and `turns.next()` for a new
// one. Word keeps what it gave in a run until the run ends. Once a collection is loaded again, what it gave before is unknown to Word, while
// office.js still gives it back at the end of the run: if Word refuses one, office.js gives up, and all the rest stays in Word until it is
// closed (read in office.js in Dec 2026, not seen in Word; whether that made Word for Windows slow over a session isn't known).
// So nothing is ever loaded twice in one run. The stand-in for Word fails when something is.
async function inTurns(work, meanwhile = false) {
  let turn = null;                                     // {context, finish, done}
  const end = async () => {
    const { finish, done } = turn || {};
    turn = null;
    if (finish) { finish(); await done; }
  };
  const start = () => new Promise((resolve, reject) => {
    const mine = {};
    mine.done = Word.run((context) => new Promise((finish) => { Object.assign(mine, { context, finish }); turn = mine; resolve(); }));
    mine.done.catch(reject);
  });
  let rest = () => () => {};
  const turns = {
    get context() { return turn.context; },
    async next() { turn.goOn(); await end(); await start(); turn.goOn = rest(turn.context); },
  };
  await start();
  turn.goOn = () => {};
  try {
    const mode = await trackingOf(turn.context);
    if (mode && meanwhile) { rest = (context) => restAtEachTrip(context, mode); turn.goOn = rest(turn.context); }
    if (mode && !meanwhile) await setTracking(turn.context, "Off");
    return await ofRest(() => work(turns), async () => {
      if (!mode) return;
      if (turn) turn.goOn();
      if (!turn) await start();
      await setTracking(turn.context, mode);
    });
  } finally { await end().catch(() => {}); }
}

const FONT = { i: "italic", b: "bold", sup: "superscript", sub: "subscript", sc: "smallCaps", u: "underline" };

// Replaces the text of `range` with `runs`, or adds them after `piece`, the last piece written before. A new piece takes
// over the format of the one before it, so only the differences are set and the document's own font stays. `before`: the
// formats the text in front (or the old text) has, with null for each that nobody knows, or null for all. A format the first piece needs is
// set on the old text already, so that an Undo doesn't stop at a number that isn't raised yet. `isList`: the entries of a reference list.
// The last letter of each comes when the formats of the others are set, so an Undo that leaves an entry's text whole leaves its formats
// right. Returns the last piece.
function writeRuns(range, runs, before, piece = null, { where = "Replace", isList = false } = {}) {
  const smallCaps = Office.context.requirements.isSetSupported("WordApiDesktop", "1.3");
  let last = before;
  const set = (some, f, on) => { some.font[FONT[f]] = f === "u" ? (on ? "Single" : "None") : on; };
  // Raised and lowered are one thing in Word: raised text isn't lowered, and to say so makes it plain (seen in Word for Mac on 2026-12-31).
  const isOther = (run, f) => (f === "sup" && run.sub) || (f === "sub" && run.sup);
  const put = (text) => { if (text) piece = piece ? piece.insertText(text, "End") : range.insertText(text, where); };
  for (const [k, run] of runs.entries()) {
    let other = FLAGS.filter((f) => (!last || last[f] === null || Boolean(run[f]) !== Boolean(last[f])) && (f !== "sc" || smallCaps) && !isOther(run, f));
    if (!piece && where === "Replace") {
      other.filter((f) => run[f]).forEach((f) => set(range, f, true));
      if (last) other = other.filter((f) => !run[f]);    // changed by hand: once more on the new text, whatever it took over
    }
    const line = run.text.indexOf("\n", 1);
    const end = line > 0 ? line : k === runs.length - 1 || runs[k + 1].text.startsWith("\n") ? run.text.length : 0;     // of an entry
    const cut = isList && other.length && end > 1 ? end - 1 : run.text.length;
    put(run.text.slice(0, cut));
    other.forEach((f) => set(piece, f, Boolean(run[f])));
    put(run.text.slice(cut));
    last = run;
  }
  return piece;
}
// What to say of a text's formats `before`: one that only a part of it has may be missing where the new text takes over.
const formatsOf = (runs) => Object.fromEntries(FLAGS.map((f) => [f, runs.every((r) => !r[f]) ? false : runs.every((r) => r[f]) || null]));

const bare = (s) => String(s || "").replace(/[\s\u00a0\u200b\u200e\u200f\u0000-\u001f]+/g, "");
// The entries of a list, whatever breaks Word puts between them: joined entries must not pass for the same.
const entriesOf = (s) => String(s || "").split(/[\r\n\v]+/).map(bare).filter(Boolean);
const sameEntries = (a, b) => entriesOf(a).join("\n") === entriesOf(b).join("\n");
const breaksAfter = (s) => /[\r\n\v]*$/.exec(String(s || ""))[0].replace(/\r\n/g, "\n").length;
const sameCode = (a, b) => String(a || "").trim() === String(b || "").trim();
const unchanged = (now, then) => now.length === then.length &&
  now.every((r, i) => sameCode(r.raw, then[i].raw) && r.text === then[i].text);
const MOVED = "The document changed while Florilegium was working on it, so it stopped. Click Update again.";
// The person types in a list just now. `ways`: how it was written until then, if that didn't go as it should: maybe Word made a mistake after all.
class Moved extends Error { constructor(ways) { super(MOVED); if (ways) this.ways = ways; } }
const NO_ENTRY = "an entry isn't a paragraph of its own";
const isTypedOrOver = (...texts) => isTypedInto(...texts) || hasNewWords(...texts);

// Writes a plan (planRefresh in plan.js) made from `seen` (readDocument). Returns {written, listsWritten, odd: [{text,
// wanted}], unstyled, laidOut}: `odd` is where Word shows something else than it was given, `unstyled` why the reference list
// didn't get its paragraph style or its layout ("" if it did). `listStyle`: set the layout (indents, spacing) of the list too;
// `laidOut` says that Word took it. `lookInFront`: the indexes of citations; `inFront`: Map of those -> what stands in front of it in its
// paragraph, or null if Word can't tell. `meanwhile`: see `untracked`. `trial`: one citation is written first and looked at, before the
// others; in a long document that look takes seconds. Without it they are looked at once, with the list. A list's `changes` say what to
// write of it (entries.js), and with `isMany` it goes in in one piece (onepiece.js). If neither gives the right text, every entry is written in
// its place (unless `inPlace` is false), and at last the list as a whole. `ways`: which of these it was, [{index, way: "one", "few", "inPlace" or
// "whole", one, few, inPlace: why not}]. Where the person types in a list just then, it stops: the error has `ways` too. `took`: how
// long the citations, the lists and their layout took, in ms, and each round trip with citations in it. `isAsked`: the person asked for this, so an
// entry in another paragraph style than the others gets theirs, also when nothing else is to be written.
export async function applyPlan(seen, plan, { onProgress = () => {}, listStyle = false, lookInFront = [], meanwhile = false, trial = true, isAsked = false } = {}) {
  mustWrite();
  if (!plan.citations.length && !plan.lists.length && !listStyle) {
    const unstyled = isAsked && seen.lists.length ? await evenLists(seen.lists) : "";
    return { written: 0, listsWritten: 0, odd: [], unstyled, laidOut: false, inFront: new Map(), ways: [], took: { citations: 0, lists: 0, layout: 0, trips: [] } };
  }
  const start = Date.now();
  const latest = plan.citations.slice().sort((a, b) => b.index - a.index);    // from the end of the document
  const first = latest.find((w) => w.runs && w.runs.length > 1) || latest.find((w) => w.runs) || latest[0];
  const steps = !first ? [] : trial ? [[first], latest.filter((w) => w !== first)].filter((s) => s.length) : [latest];

  let isListBegun = false;                             // for whoever wants to know what an update that stopped may have taken out of a list
  const begin = () => { isListBegun = true; };
  return inTurns(async (turns) => {
    const holds = seen.citations.map(plain);           // what the citations should be, step by step
    let now = await collect(turns.context);
    if (!unchanged(now.citations, holds) || !unchanged(now.lists, seen.lists)) throw new Error(MOVED);
    const look = async () => { await turns.next(); now = await collect(turns.context); };
    const odd = [];
    let done = 0;
    let unstyled = "";
    let unseen = [];                                   // written, and not looked at yet
    const trips = [];
    for (const step of steps) {
      for (let i = 0; i < step.length; i += BATCH) {
        const some = step.slice(i, i + BATCH);
        if (i) {                                       // the person may have typed in one of them since they were read
          some.forEach((w) => now.citations[w.index].field.result.load("text"));
          await turns.context.sync();
          if (some.some((w) => now.citations[w.index].field.result.text !== holds[w.index].text)) throw new Error(MOVED);
        }
        for (const w of some) {
          const { field } = now.citations[w.index];    // the text first: with only that undone, it isn't one changed by hand
          if (w.runs) writeRuns(field.result, w.runs, w.isAsked ? null : formatsOf(w.before));      // changed by hand: in any format
          if (w.code) field.code = w.code;
        }
        const from = Date.now();
        await turns.context.sync();
        trips.push(Date.now() - from);
        done += some.length;
        onProgress(`Writing citations: ${done} of ${plan.citations.length}…`);
      }
      if (!trial && plan.lists.length) { unseen = step; continue; }
      await look();
      const wrong = await check(turns.context, now, step, holds);
      if (trial && step === steps[0] && wrong.length) {
        const [{ text, wanted }] = wrong;
        throw new Error(`Word didn't take the change of a citation: ${text === wanted ? "its data isn't stored as written"
          : `it shows "${text}" where Florilegium wrote "${wanted}"`}. No other citation was changed. Undo in Word takes ` +
          "it back.");
      }
      odd.push(...wrong);
    }

    const written = Date.now();
    const ways = [];
    const again = async () => {                        // every way of writing a list looks the fields up again
      await look();
      if (now.citations.length !== holds.length) throw lost(holds, now);
      if (now.lists.length !== seen.lists.length) throw new Error(MOVED);
    };
    // Takes the list in one piece back. The last step may also be the person's, typed since then. That comes back, but only if they haven't typed more
    // meanwhile, so nothing else is asked in between. Returns whether the list is as it was.
    const takeBack = async (index, was) => {
      turns.context.document.undo(1);
      const list = await listNow(turns.context, seen.lists, index).catch(() => null);
      const isBack = Boolean(list) && list.result.text === was;
      if (!isBack) { turns.context.document.redo(1); await turns.context.sync(); }
      await look();
      return isBack;
    };
    // Words that were typed into a list right before all of it was written, `was`: its text just then, go to the end of their entry, unless that has gone. An Undo
    // would take what the person has typed since.
    const giveBack = async (index, was, old) => {
      await look();
      const { line, words } = typedBetween(was, old);
      if (!isThere() || !words) return;
      const { field, text } = now.lists[index];
      const lines = linesIn(text);
      const at = entryLike(line, lines);
      if (at < 0) return;
      const { paragraphs } = field.result;
      paragraphs.load("items/text");
      await turns.context.sync();
      const range = paragraphs.items[at].getRange("Content");
      (at && at < lines.length - 1 ? range : range.intersectWith(field.result)).insertText(` ${words}`, "End");
      await turns.context.sync();
    };
    const isThere = () => now.citations.length === holds.length && now.lists.length === seen.lists.length;
    // The list in one piece (onepiece.js). Returns {isDone} if it is right then, else {why: what was wrong, if anything}, with the list as it was.
    const inOnePiece = async (index, w, old, wrong) => {
      const { problem, isWritten, isTried, were, tracked, alike, was } = await writeInOnePiece(turns.context, now.lists[index], w, listStyle, meanwhile, begin);
      if (isWritten && was !== old) { await giveBack(index, was, old); throw new Moved(); }  // typed since the list was read
      await look();
      if (!isWritten && isThere() && now.lists[index].text === old) return { why: problem };
      if (!isWritten && !isTried && isThere()) throw new Moved();
      let why = problem || (isThere() ? await wrong({ isRead: true }) : "the list was gone");
      const isLate = !why;                             // what comes next takes Word a while
      if (!why && breaksAfter(now.lists[index].text) !== breaksAfter(old)) why = "an empty line at its end";
      if (!why && were) why = otherLook(were, await lookOf(turns.context, now.lists[index], alike ? alike[1] : 1));
      if (!why && tracked && tracked !== await trackedNow(turns.context, now.lists[index])) why = "a tracked change in it was gone";
      if (!why) return { isDone: true };
      if (isLate) await look();
      const isTyped = isThere() && (meanwhile ? isTypedOrOver : isTypedInto)(now.lists[index].text, w.text, old);
      const { text } = now.lists[index] || {};
      if (isTyped) throw new Moved([{ index, one: why }]);
      const isBack = meanwhile || await takeBack(index, old);         // it could take the person's letters while they write
      if (!isThere()) throw new Error("Word lost the reference list while it was written. Undo in Word brings it back. The citations are done.");
      if (isBack && !meanwhile && now.lists[index].text !== old) throw new Moved([{ index, one: why }]);       // typed right after that
      if (isBack) return { why };
      if (hasNewWords(text, w.text, old)) throw new Moved([{ index, one: why }]);
      throw Object.assign(new Error(`Word didn't write the reference list as it should (${why}), and couldn't take that back because you were typing. ` +
        "Undo in Word until the list is as it was, then click Update. The citations are done."), { ways: [{ index, one: why }] });
    };
    if (now.lists.length !== seen.lists.length) throw new Error(MOVED);
    for (const w of plan.lists.slice().sort((a, b) => b.index - a.index)) {
      const { index } = w;
      const how = { index };
      if (now.lists[index].text !== seen.lists[index].text) throw new Moved();
      const tell = (part) => onProgress(`Writing the reference list: ${Math.round(100 * part)}%…`);
      // "" if the list is right now, else what is wrong.
      const wrong = async ({ isRead = false } = {}) => {
        if (!isRead) await again();
        if (!isRead && isLeftOver(now.lists[index].text, w.text)) { await dropEmpty(turns.context, now.lists[index], w.text); await again(); }
        const [is, wanted] = [now.lists[index].text, w.text].map(entriesIn);
        return is !== wanted ? `${is} entries instead of ${wanted}` : sameEntries(now.lists[index].text, w.text) ? "" : "another text";
      };
      if (w.runs) tell(0);
      const { text: old } = now.lists[index];
      if (w.compare) {
        const looks = await looksNow(turns.context, now.lists[index]);
        if (looks) Object.assign(w, w.compare(looks));
      }
      // While the person writes only if this Word has already shown that it can: that is taken back with an Undo.
      if (w.runs && w.isMany && canTakeXml() && bare(old) && (w.isTrusted || !meanwhile)) {
        const { isDone, why } = await inOnePiece(index, w, old, wrong);
        if (why || isDone) how.one = why || "";
        if (isDone) how.way = "one";
        if (isDone && entriesIn(old) < 2) { await look(); unstyled = await evenStyle(turns.context, now.lists[index], { asLast: true }) || unstyled; }
      }
      for (const way of w.runs && !how.way ? ["few", "inPlace"] : []) {
        const { text } = now.lists[index];
        if (way === "few" && text !== old) continue;   // what is left of the one piece
        const changes = way === "few" ? !w.code && w.changes : w.inPlace !== false && changesOf(text, w.runs, null, { all: true });
        if (!changes) continue;
        const why = await writeChanges(turns.context, now.lists[index], changes, text, { code: w.code, isAll: way === "inPlace", tell, begin });
        const is = await wrong();
        how[way] = why || is;
        if (how[way]) {
          if ((why === NO_ENTRY && now.lists[index].text !== text) || isTypedOrOver(now.lists[index].text, w.text, text)) throw new Moved([how]);
          continue;
        }
        how.way = way;
        break;
      }
      if (!how.way) {
        how.way = "whole";
        const { text } = now.lists[index];
        const made = await writeList(turns.context, now.lists, w, text, tell, begin);
        unstyled = made.unstyled || unstyled;
        if (made.was !== undefined && made.was !== text) { await giveBack(index, made.was, text); throw new Moved(); }
        await again();
      }
      if (w.runs) ways.push(how);
    }
    if (plan.lists.length) {
      if (unseen.length) odd.push(...await check(turns.context, now, unseen, holds));
      for (const w of plan.lists.filter((x) => x.runs)) {
        const { text } = now.lists[w.index];
        if (!sameEntries(text, w.text)) odd.push({ list: true, text, wanted: w.text });
      }
    }
    const inFront = await textInFront(turns.context, now.citations, lookInFront);
    // The styles come last: whatever the person does from here on is no mistake of Word's. Without a click on Update they are an extra, so nothing is said if that fails.
    for (const index of now.lists.keys()) {
      const { way } = ways.find((x) => x.index === index) || {};
      const only = isAsked || way === "inPlace" ? null : way ? placedIn(seen.lists[index].text, plan.lists.find((x) => x.index === index), way, plan.stays) : NOWHERE;
      if (only === NOWHERE) continue;
      try {
        const about = await stylesNow(turns.context, now.lists[index], { only });
        if (about ? !about.isMixed : way !== "inPlace" && !isPair(now.lists[index].text)) continue;
        await look();
        if (!isThere()) throw new Error(MOVED);
        const why = await evenStyle(turns.context, now.lists[index], { only });
        unstyled = (!only && why) || unstyled;
      } catch (err) { if (isAsked) throw err; break; }
    }
    const listed = Date.now();
    const refused = listStyle ? await setListLayout(turns.context, now.lists, plan.layout) : "";
    return { written: plan.citations.length, listsWritten: plan.lists.length, odd, unstyled: refused || unstyled,
      laidOut: listStyle && !refused, inFront, ways, took: { citations: written - start, lists: listed - written, layout: Date.now() - listed, trips } };
  }, meanwhile).catch((err) => { throw Object.assign(err, { isListBegun }); });
}

async function textInFront(context, citations, indexes) {
  const asked = indexes.map((i) => {
    const { field, text } = citations[i];
    const whole = field.result.paragraphs.getFirst().getRange("Start").expandTo(field.result);
    whole.load("text");
    return { i, field, text, whole };
  });
  try { if (asked.length) await context.sync(); } catch { return new Map(indexes.map((i) => [i, null])); }
  return new Map(asked.map(({ i, field, text, whole }) => {
    const all = seenText(whole.text, field.code);
    return [i, all.endsWith(seenText(text)) ? all.slice(0, all.length - seenText(text).length) : null];
  }));
}

const lost = (holds, now) => new Error(`The document had ${holds.length} citations and now has ${now.citations.length}. ` +
  "Undo in Word takes the last changes back. Nothing more was written.");

// Compares what Word holds with what was written, and brings `holds` up to date. If Word changed a character on its way in
// (a kind of space, say), the citation's note of its own text is corrected, so Zotero doesn't take it for a change by hand.
async function check(context, now, step, holds) {
  if (now.citations.length !== holds.length) throw lost(holds, now);
  const written = new Map(step.map((w) => [w.index, w]));
  if (now.citations.some((r, i) => !written.has(i) && !unchanged([r], [holds[i]]))) throw new Error(MOVED);
  const odd = [];
  let fixed = false;
  for (const w of step) {
    const r = now.citations[w.index];
    const wanted = w.runs ? w.runs.map((x) => x.text).join("") : w.text;
    if (bare(r.text) !== bare(wanted) || (w.code && !sameCode(r.raw, w.code))) {
      odd.push({ text: r.text, wanted });
    } else if (w.runs && !isOpen(w.data.properties) && r.text !== w.data.properties.plainCitation) {
      w.data.properties.plainCitation = r.text;
      r.raw = citationCode(w.data);
      r.field.code = r.raw;
      fixed = true;
    }
    holds[w.index] = plain(r);
  }
  if (fixed) await context.sync();
  return odd;
}

// Writes a reference list in one piece, but not one with tracked changes while the person writes (`meanwhile`): whether Word keeps those shows only afterwards, and an
// Undo could take the person's letters then. Returns {isWritten, isTried, problem: why not, or "", was: its text right before, were: its look before, until Word is trusted with this, tracked and alike: see onePiece}.
const canTakeXml = () => ["PC", "Mac"].includes(String(Office.context.platform)) && Office.context.requirements.isSetSupported("WordApiDesktop", "1.4");
async function writeInOnePiece(context, list, { runs, code, changes, known, isTrusted }, restyle, meanwhile, begin) {
  const { field, text } = list;
  let isTried = false;
  try {
    const given = field.result.getOoxml();
    const first = entriesIn(text) > 1 ? { value: "" } : field.result.paragraphs.getFirst().getRange("Whole").getOoxml();
    const were = isTrusted ? null : await lookOf(context, list);
    if (isTrusted) await context.sync();
    const { xml, why, tracked, alike } = onePiece(given.value, text, runs, { known, all: !changes, first: first.value, restyle });
    if (were && alike && alike[0] !== 1) Object.assign(were, await lookOf(context, list, alike[0]));
    // The layout comes next (setListLayout), or the style (evenStyle): a list of one has that of the line it was put in.
    if (were && (entriesIn(text) < 2 || !alike)) LOOK.forEach((name) => delete were[name]); else if (were && restyle) LAYOUT.forEach((name) => delete were[name]);
    if (!xml) return { problem: why };
    if (tracked && meanwhile) return { problem: "" };
    const before = field.result;
    before.load("text");                               // what the person has typed since then would go
    if (code) field.code = code;
    before.insertOoxml(xml, "Replace");
    isTried = true;
    begin();
    await context.sync();
    return { isWritten: true, problem: "", were, tracked, alike, was: before.text };
  } catch (err) { return { problem: wordError(err), isTried }; }
}
async function trackedNow(context, { field }) {
  const xml = field.result.getOoxml();
  await context.sync();
  return trackedIn(xml.value);
}
// A list's runs as they are, or null if Word can't tell (looksOf).
async function looksNow(context, { field, text }) {
  if (!["PC", "Mac"].includes(String(Office.context.platform))) return null;
  try {
    const xml = field.result.getOoxml();
    await context.sync();
    return looksOf(xml.value, text);
  } catch { return null; }
}
// What a list looks like, by its second entry (or by another one, `at`, counted from 0), and how many paragraphs there are beside its own: neither the layout of another document nor a line
// too many would be seen in its text. Nothing here is asked of every paragraph: in Word for Windows that took about 10 seconds with 150 entries (2026-12-31).
const LAYOUT = ["leftIndent", "firstLineIndent", "lineSpacing", "spaceAfter"];
const LOOK = ["style", ...LAYOUT];
async function lookOf(context, { field, text }, at = 1) {
  const { font, paragraphs } = field.result;
  const { body } = context.document;
  const own = entriesIn(text);
  const first = paragraphs.getFirst();                 // Word gives no style for this one
  let one = first;
  for (let i = 0; i < Math.min(at, own - 1); i += 1) one = one.getNextOrNullObject();
  font.load("name,size");
  one.load(LOOK.join(","));
  body.load("text");
  await context.sync();
  return { ...Object.fromEntries(LOOK.map((name) => [name, one[name]])), font: font.name, "font size": font.size, "paragraphs beside it": body.text.split(/\r\n?|\n/).length - own };
}
const otherLook = (a, b) => Object.keys(a).filter((name) => (typeof a[name] === "number" ? Math.abs(a[name] - b[name]) > 0.1 : a[name] && b[name] && a[name] !== b[name]))
  .map((name) => `${name} ${b[name]} instead of ${a[name]}`).join(", ");

// Writes changes to a reference list (see changesOf), and its field's `code` if there is a new one. `old`: its text until now. `isAll`:
// the changes are all of its entries; `begin`: called right before the first one goes. Returns "", or why the list has to be written in another way.
const STEPS = 25;                                      // changes per round trip
const STEPS_OF_ALL = 8;
async function writeChanges(context, { field, raw: was }, changes, old, { code = null, isAll = false, tell = () => {}, begin }) {
  if (code) field.code = code;
  const raw = code || was;
  const lines = linesIn(old);
  const end = lines.length - 1;
  const { result } = field;
  const { paragraphs } = result;
  try {
    paragraphs.load("items/text");
    await context.sync();
    const entries = paragraphs.items;
    // Its text: without the marks of the field, which are in the first one and the last.
    const textOf = (i) => { const range = entries[i].getRange("Content"); return i && i < end ? range : range.intersectWith(result); };
    // Each entry has a paragraph of its own. Words of the person's may stand in front of the first one and behind the last one.
    const isOther = (text, i) => bare(seenText(text, i ? "" : raw)) !== bare(lines[i]);
    if (entries.length <= end || lines.some((_, i) => i && i < end && isOther(entries[i].text, i))) return NO_ENTRY;
    if ([0, end].some((i) => isOther(entries[i].text, i))) {
      const own = [0, end].map((i) => textOf(i));
      own.forEach((range) => range.load("text"));
      await context.sync();
      if (own.some((range, k) => isOther(range.text, k * end))) return NO_ENTRY;
    }
    const before = isAll ? await formatsIn(context, result) : null;
    const steps = isAll ? STEPS_OF_ALL : STEPS;
    // The text of each entry right before it gets another one or goes. If the person has typed there since it was read, their words go to the end of
    // the entry, wherever that is now. With a paper that isn't cited any more they go too.
    let texts = [];
    const send = async () => {
      begin();
      await context.sync();
      const others = texts.filter(({ at, range }) => isOther(range.text, at)).map(({ at, range, runs }) => ({ range, line: lines[at],
        to: changes.find((x) => [x.runs, ...(x.after || [])].some((line) => line && nameOf(plainText(line)) === nameOf(lines[at]))) || (runs && { at }) })).filter(({ to }) => to);
      texts = [];
      if (!others.length) return;
      for (const { to, range, line } of others) {
        const words = newIn(seenText(range.text, line === lines[0] ? raw : ""), line).trim();
        if (words) textOf(to.at).insertText(` ${words}`, "End");
      }
      await context.sync();
      throw new Moved();
    };
    for (const [n, { at, number, runs, after = [], gone }] of changes.entries()) {
      const more = after.flatMap((line) => [{ text: "\n" }, ...line]);
      if (runs || gone) { const range = textOf(at); range.load("text"); texts.push({ at, runs, range }); }
      if (gone) entries[at].delete();
      if (number) textOf(at).search(number.from).getFirst().insertText(number.to, "Replace");
      if (runs && at === end) {                        // text at the very end of the field may land behind it (see writeList), so it goes in
        const piece = writeRuns(textOf(at), runs, before, null, { where: "Start", isList: true });       // front of the old one
        piece.getRange("End").expandTo(textOf(at).getRange("End")).delete();
      } else if (runs) writeRuns(textOf(at), breaksFirst([...runs, ...more]), before, null, { where: lines[at] ? "Replace" : "Start", isList: true });
      else if (after.length) { const range = textOf(at); writeRuns(range, breaksFirst(more), null, range, { isList: true }); }
      if (n % steps < steps - 1) continue;
      await send();
      tell((n + 1) / changes.length);
    }
    await send();
    return "";
  } catch (err) { if (err instanceof Moved) throw err; return wordError(err); }             // this Word can't do one of them
}
// The formats a text has, for writeRuns: null for one that only a part of it has, or if Word can't tell.
async function formatsIn(context, range) {
  try {
    const { font } = range;
    const known = FLAGS.filter((f) => f !== "sc" || Office.context.requirements.isSetSupported("WordApiDesktop", "1.3"));
    font.load(known.map((f) => FONT[f]).join(","));
    await context.sync();
    return Object.fromEntries(known.map((f) => [f, { false: false, None: false, true: true, Single: true }[font[FONT[f]]] ?? null]));
  } catch { return null; }
}

// Word may leave an entry's line when the entry is deleted.
const isLeftOver = (text, wanted) => entriesIn(text) > entriesIn(wanted) && sameEntries(text, wanted);
async function dropEmpty(context, { field, text }, wanted) {
  try {
    const { paragraphs } = field.result;
    paragraphs.load("items/text");
    await context.sync();
    const own = paragraphs.items.slice(0, entriesIn(text));
    const empty = own.map((p, i) => i).filter((i) => i > 0 && i < own.length - 1 && !bare(own[i].text));
    if (empty.length !== own.length - entriesIn(wanted)) return;       // a style may want empty lines
    // Lines side by side go together: without its mark, Word doesn't know the paragraph in front anymore.
    for (const last of empty.filter((i) => !empty.includes(i + 1)).reverse()) {
      let first = last;
      while (empty.includes(first - 1)) first -= 1;
      own[first - 1].getRange("End").expandTo(own[last].getRange("End")).delete();
    }
    await context.sync();
  } catch { /* whatever it did: the caller looks again */ }
}

// Word gives no style ("") for the paragraph in which a list's field starts, nor for the one in which it ends. It takes one for them, though, and says which they have when it
// is asked about the place where the paragraph starts (Word for Windows and for Mac, 2026-12-31).
function startOf(p) {
  const start = p.getRange("Start");
  start.load("style");
  return start;
}
// What Word calls the styles of a reference list in its own language: [{style: its English name, name}]. To be read after the next round trip.
function listStyles(context) {
  const found = LIST_STYLES.map((name) => context.document.getStyles().getByNameOrNullObject(name));
  found.forEach((style) => style.load("nameLocal"));
  return () => LIST_STYLES.map((style, i) => ({ style, name: found[i].isNullObject ? style : found[i].nameLocal }));
}
const linesIn = (text) => text.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
const lineOf = (text, isLast) => { const all = linesIn(text); return bare(all[isLast ? all.length - 1 : 0]); };
// The paragraph styles of a list's first and last entry. "" for one that has something else in its paragraph: what stands in front of the list or behind it is the person's (`isAny`: never mind).
// Also "" where the style of the place is one of letters (an entry marked as Strong, say): it says nothing of the paragraph. `starts`: see startOf; `others`: styles that entries between them have.
async function endStyles(context, ends, starts, { field, text }, others, { isAny = false } = {}) {
  const styles = ends.map((p, i) => (isAny || bare(seenText(p.text, i ? "" : field.code)) === lineOf(text, i > 0) ? starts[i].style : ""));
  const unsure = [...new Set(styles)].filter((name) => name && !others.includes(name));
  if (!unsure.length) return styles;
  const found = unsure.map((name) => context.document.getStyles().getByNameOrNullObject(name));
  found.forEach((style) => style.load("type"));
  await context.sync();
  const ofLetters = unsure.filter((_, i) => !found[i].isNullObject && found[i].type === "Character");
  return styles.map((name) => (ofLetters.includes(name) ? "" : name));
}
// The style that all entries should be in, or "" if nothing is to be done. `styles`: that of each entry, "" where it isn't known. An entry in another one (pasted in, say) gets the one that
// most entries have: it would miss the list's indents. With as many in the one as in the other, that is the list's own style, and where only a few entries have that, nothing is done: the person
// may have wanted it so. `ours`: the names of the list's own styles.
function usualStyle(styles, ours = LIST_STYLES) {
  const known = styles.filter(Boolean);
  const count = new Map();
  known.forEach((style) => count.set(style, (count.get(style) || 0) + 1));
  if (count.size < 2) return "";
  const own = ours.find((style) => count.has(style));
  const [[most, times]] = [...count].sort((a, b) => b[1] - a[1] || (b[0] === own) - (a[0] === own));
  return (own && most !== own) || 2 * times < known.length + (own ? 0 : 1) ? "" : most;
}
// Which entries of a list have the paragraph style of another entry since it was written: {names, isFirst, isLast}, or NOWHERE. A new entry, or one that has moved, is in the style of the one it
// was put behind, and the paper that comes to stand first or last in that of the one before it, because these two paragraphs stay whatever becomes of the list. Without a click on Update only
// these are put right: all others are as the person has them, also one that got another text in its own paragraph. `old`: the list's text before; `text`, `changes`: what was written, and `way`: how;
// `stays`: the lines of the person's own.
const NOWHERE = { names: new Set() };
function placedIn(old, { text, changes }, way, stays = []) {
  const [were, are] = [old, text].map((all) => linesIn(all).map(nameOf));
  const own = new Set(stays.map(({ line }) => nameOf(line)));
  // What an entry was before: the same text, or the one that is most like it if that is gone: a year got a letter, or a title was corrected.
  const [before, fresh] = [new Map(were.map((name) => [name, name])), linesIn(text).filter((line) => !were.includes(nameOf(line)))];
  linesIn(old).filter((line) => !are.includes(nameOf(line))).forEach((line) => {
    const like = entryLike(line, fresh);
    const at = like >= 0 ? like : fresh.findIndex((x) => entryLike(x, [line]) === 0);
    if (at >= 0) before.set(nameOf(fresh[at]), nameOf(line));
  });
  const isOther = (name, place) => !own.has(name) && before.get(name) !== were[place];
  const names = new Set();
  for (const { at, runs, after = [] } of (way === "few" && changes) || []) {
    for (const name of [...(runs && at > 0 && at < were.length - 1 ? [runs] : []), ...after].map((line) => nameOf(plainText(line)))) if (isOther(name, at)) names.add(name);
  }
  const [isFirst, isLast] = [isOther(are[0], 0), isOther(are[are.length - 1], were.length - 1)];
  return names.size || isFirst || isLast ? { names, isFirst, isLast } : NOWHERE;
}
// Whether the entry `i` of `count` is one of these (`only`; null: all of them).
const isPlaced = (only, i, count, line) => !only || (i === 0 && only.isFirst) || (i === count - 1 && only.isLast) || only.names.has(nameOf(line));
const isOdd = (style, usual) => Boolean(style) && style !== usual;
// Gives every entry the usual style. `asLast`: that of the last entry, the only paragraph that a list of one had before; `only`: which entries may get it
// (placedIn), or null for all. Returns why Word didn't take it, or "".
async function evenStyle(context, { field, text }, { asLast = false, only = null } = {}) {
  try {
    const { result } = field;
    const { paragraphs } = result;
    paragraphs.load("items/style");
    result.load("text");
    await context.sync();
    if (only && result.text !== text) return "";                                  // the person has typed there since then: the next Update looks at all of them
    const lines = linesIn(text);
    const all = paragraphs.items.slice(0, entriesIn(text));
    const ends = [all[0], all[all.length - 1]];
    const starts = ends.map(startOf);
    ends.forEach((p) => p.load("text"));
    const ours = listStyles(context);
    await context.sync();
    const between = all.slice(1, -1).map((p) => p.style);
    const [first, last] = await endStyles(context, ends, starts, { field, text }, between, { isAny: asLast });
    const styles = all.length > 1 ? [first, ...between, last] : [last];
    const usual = asLast ? last : usualStyle(styles, ours().map(({ name }) => name));
    if (!usual) return "";
    all.forEach((p, i) => { if (isOdd(styles[i], usual) && isPlaced(only, i, all.length, lines[i])) p.style = usual; });
    await context.sync();
    return "";
  } catch (err) { return wordError(err); }
}

// The same for all lists of a document in which nothing else is to be written. `lists`: as they were read; one that has changed since then waits.
const evenLists = (lists) => inTurns(async (turns) => {
  let unstyled = "";
  for (const [index, { text }] of lists.entries()) {
    if (index) await turns.next();
    try {
      const field = await listNow(turns.context, lists, index).catch(() => null);                   // it has gone meanwhile
      const about = field && field.result.text === text ? await stylesNow(turns.context, { field, text }) : null;
      if (about ? about.isMixed : field && field.result.text === text && isPair(text)) unstyled = await evenStyle(turns.context, { field, text }) || unstyled;
    } catch (err) { unstyled = wordError(err); }
  }
  return unstyled;
});

// The reference list. Paragraph marks at the end of the old text stay: in lists Zotero made, the last one belongs to the
// list, and without it the text after the list would join its last entry. Word on a Mac leaves the very last one there
// itself, so only what is missing is added; otherwise the list would get an empty line with every change.
// Text added at the very end of a range isn't in that range, though it is in the field: a new list has no paragraph mark at its
// end to stop it (Word for Mac 16.121). So after the first words the list is looked up in the document again.
// Returns {unstyled: why the paragraphs didn't get their style, or "", was: the list's text right before the first write}.
// `lists`: all of them, and `index` which one: the text's own are quick to look up, one in a note isn't among those.
// The body once more, for collections of its own (see inTurns).
const afresh = (context) => context.document.body.getRange("Whole");
async function listNow(context, lists, index) {
  let field = null;
  if (lists[index].story === "text") {
    const { fields } = afresh(context);
    fields.load("items/code");
    await context.sync();
    field = fields.items.filter((f) => fieldKind(f.code) === "bibliography")[lists.slice(0, index).filter((l) => l.story === "text").length];
  }
  field = field || ((await collect(context, { where: afresh(context) })).lists[index] || {}).field;
  if (!field) throw new Error(MOVED);                  // it has gone
  field.result.load("text");
  await context.sync();
  return field;
}
async function writeList(context, lists, w, old, tell, begin) {
  const { field } = lists[w.index];
  if (w.code) field.code = w.code;
  if (!w.runs) { await context.sync(); return { unstyled: "" }; }
  const result = field.result;
  const were = result.paragraphs;
  were.load("items/style");
  await context.sync();
  // Word gives no style ("") for the paragraph the list starts in, and doesn't take that back either.
  const { style } = were.items.slice(0, entriesIn(old)).find((p) => p.style) || { style: "" };

  const runs = breaksFirst(w.runs);
  let missing = 0;
  let before = null;                                   // the old text may start in any format
  let piece = null;
  let list = field;
  let was;
  result.load("text");
  for (let i = 0; i < runs.length;) {
    const some = runs.slice(i, i + (i ? LIST_BATCH : 3));
    piece = writeRuns(result, some, before, piece, { isList: true });
    before = some[some.length - 1];
    begin();
    await context.sync();
    if (!i) was = result.text;
    if (!i) list = await listNow(context, lists, w.index);
    if (!i && bare(list.result.text) !== bare(some.map((r) => r.text).join(""))) {
      throw new Error("Word didn't take the new reference list: its first words landed somewhere else. Undo in Word takes them " +
        "back. The citations are done.");
    }
    if (!i) missing = breaksAfter(old) - breaksAfter(list.result.text);
    i += some.length;
    tell(i / runs.length);
  }

  if (missing > 0) { piece.insertText("\n".repeat(missing), "End"); await context.sync(); }

  // The text is right by now, and new paragraphs mostly take the style by themselves. So if Word refuses, it goes on.
  let unstyled = "";
  if (style) {
    try {
      const { paragraphs } = (await listNow(context, lists, w.index)).result;
      paragraphs.load("items/style");
      await context.sync();
      const entries = w.text.split("\n").length;       // a paragraph after them isn't the list's
      paragraphs.items.slice(0, entries).forEach((p) => { if (p.style && p.style !== style) p.style = style; });
      await context.sync();
    } catch (err) { unstyled = wordError(err); }
  }
  return { unstyled, was };
}

// Word's own errors say little ("InvalidArgument"); where it happened is beside it.
export function wordError(err) {
  const at = err && err.debugInfo && err.debugInfo.errorLocation;
  const name = (err && (err.code || err.message)) || String(err);
  return at ? `${name} at ${at}` : name;
}

// The indents and spacing of a reference list are those of its paragraph style: "Bibliography", or EndNote's own in a document
// that was converted. Any other style may be in use elsewhere in the document, so it stays as it is.
// What a paragraph says itself wins over its style: EndNote writes "first line 0" on every entry of its list. So an entry that
// still differs gets the value itself. The others don't, so that later changes to the style still reach them.
// The space above an entry and its right indent aren't the citation style's: they are what the paragraph style says. In a list in one piece only the first and the
// last entry can still have others of their own.
// Returns why Word didn't take them, or "".
const OF_THE_STYLE = ["spaceBefore", "rightIndent"];
async function setListLayout(context, lists, layout) {
  const wanted = { leftIndent: layout.indent, firstLineIndent: layout.firstLine, lineSpacing: layout.lineSpacing, spaceAfter: layout.spaceAfter };
  const [LIST, ENDNOTE_LIST] = LIST_STYLES;
  try {
    const seen = [];
    for (const list of lists) { const about = await stylesNow(context, list); seen.push(about && about.styles && about); }
    // The entries of each list that have to be asked: only the first and the last one if the XML has told about the others.
    const entriesWith = async (what) => {
      const all = lists.map(({ field }, i) => (seen[i] ? null : field.result.getRange("Whole").paragraphs));
      all.forEach((p, i) => { if (p) p.load(what.map((name) => `items/${name}`).join(",")); else seen[i].ends.forEach((x) => x.load(what.join(","))); });
      await context.sync();
      return all.map((p, i) => (p ? p.items.slice(0, entriesIn(lists[i].text)) : seen[i].ends));
    };
    const stylesIn = (entries, i) => [...(seen[i] ? seen[i].styles : []), ...entries.map((p) => p.style)].filter(Boolean);
    const names = [LIST];
    // Word gives no style for the paragraph a list starts in (see writeList). With only that one, it may be EndNote's.
    if ((await entriesWith(["style"])).map(stylesIn).some((all) => !all.length || all.includes(ENDNOTE_LIST))) names.push(ENDNOTE_LIST);
    const styles = names.map((name) => context.document.getStyles().getByNameOrNullObject(name));
    styles.forEach((style) => style.load("nameLocal"));
    await context.sync();
    styles.filter((style) => !style.isNullObject).forEach((style) => Object.assign(style.paragraphFormat, wanted));
    styles.forEach((style) => style.paragraphFormat.load(OF_THE_STYLE.join(",")));
    await context.sync();
    const layoutIn = new Map(names.flatMap((name, i) => (styles[i].isNullObject ? [] : [[name, { ...wanted, ...Object.fromEntries(OF_THE_STYLE.map((x) => [x, styles[i].paragraphFormat[x]])) }]])));

    for (const [i, entries] of (await entriesWith(["style", ...Object.keys(wanted), ...OF_THE_STYLE])).entries()) {
      const all = stylesIn(entries, i);
      if (all.length && !all.some((style) => names.includes(style))) continue;
      for (const p of entries.filter((x) => !x.style || names.includes(x.style))) {
        const own = layoutIn.get(p.style || all.find((style) => layoutIn.has(style)) || LIST) || wanted;
        for (const [name, value] of Object.entries(own)) if (Math.abs(p[name] - value) > 0.1) p[name] = value;
      }
    }
    await context.sync();
    return "";
  } catch (err) { return wordError(err); }
}
// {styles: those of its entries, or null if an entry has a layout of its own, ends: its first entry and its last one, of which the XML doesn't say that, isMixed: whether
// an entry is in another style than it should be (`only`: see evenStyle)}, or null if each entry has to be asked.
async function stylesNow(context, { field, text }, { only = null } = {}) {
  if (!["PC", "Mac"].includes(String(Office.context.platform)) || entriesIn(text) < 3) return null;
  try {
    const xml = field.result.getOoxml();
    const { paragraphs } = field.result.getRange("Whole");
    const [first, last] = [paragraphs.getFirst(), paragraphs.getLast()];
    const before = last.getPreviousOrNullObject();                                             // Word also gives the one behind a list that ends in a paragraph mark
    const ends = [first, last, before];
    ends.forEach((p) => p.load("text"));
    const starts = ends.map(startOf);
    const second = first.getNextOrNullObject();
    second.load("style");
    const ours = listStyles(context);
    await context.sync();
    const line = lineOf(text, true);
    const at = [1, 2].find((i) => line && bare(ends[i].text).includes(line));
    const styles = stylesOf(xml.value, text);
    if (!styles || !at) return null;
    // The XML has the English names of Word's own styles, whatever the person's language is, and everything else has theirs.
    const inEnglish = new Map([[second.style, styles[0]], ...ours().map(({ style, name }) => [name, style])]);
    const own = (await endStyles(context, [first, ends[at]], [starts[0], starts[at]], { field, text }, [second.style])).map((name) => inEnglish.get(name) || name);
    const all = [own[0], ...styles, own[1]];
    const usual = usualStyle(all);
    const lines = linesIn(text);
    return { styles: stylesOf(xml.value, text, { isPlain: true }), ends: [first, ends[at]], isMixed: Boolean(usual) && all.some((style, i) => isOdd(style, usual) && isPlaced(only, i, all.length, lines[i])) };
  } catch { return null; }
}
// How many paragraphs of a list's range are its own: Word also gives the one after them if the list ends in a paragraph mark.
const entriesIn = (text) => text.replace(/[\r\n]+$/, "").split(/\r\n?|\n/).length;
// Of two entries the XML tells nothing (stylesOf), and asking about both is quick.
const isPair = (text) => entriesIn(text) === 2;

// ------------------------------------------------------------------ at the cursor
const IN_NOTE = /^(Footnote|Endnote|NoteItem)$/;
const IN_TEXT = /^(MainDoc|Section|TableCell|Unknown)?$/;

async function place(context) {
  const sel = context.document.getSelection();
  const home = sel.parentBody;
  home.load("type");
  await context.sync();
  const note = IN_NOTE.test(home.type || "");
  if (!note && !IN_TEXT.test(home.type || "")) {
    throw new Error("Citations go in the text, or in a footnote or endnote. Click there first (not in a header, footer or " +
      "text box).");
  }
  return { sel, note };
}

const bodyOf = (context, sel, note) => (note ? sel.parentBody : context.document.body);

const INSIDE = /^(Contains|Equal)$/;
const TOUCHING = /^(Contains|ContainsStart|ContainsEnd|Equal|Inside|InsideStart|InsideEnd|AdjacentBefore|AdjacentAfter)$/;
const HOLDING = /^Contains(Start|End)?$/;
// The citations of the paragraph, and the reference list, with where each is to a range: [{field, where}].
// `half`: also what an Undo of Cite left (kind "unfinished"). A list spans paragraphs, and so does such a field in which the person has written on: they
// are looked for in the whole text (`isWide`; `home`: where to the cursor's paragraph). `wide`: those from the last time, in the same Word.run.
async function nearby(context, { sel, note, wide = null, half = false }) {
  const paragraph = sel.paragraphs.getFirst().getRange("Whole");
  const { fields } = paragraph;
  fields.load("items/code");
  const inBody = wide || (note && !half) ? null : bodyOf(context, sel, note).fields;
  if (inBody) inBody.load("items/code");
  await context.sync();
  const near = [
    ...fields.items.filter((f) => fieldKind(f.code) === "citation" || (half && fieldKind(f.code) === "unfinished")).map((field) => ({ field })),
    ...(wide || (inBody ? inBody.items.filter((f) => fieldKind(f.code) === "bibliography" || (half && fieldKind(f.code) === "unfinished")) : []))
      .map((field) => ({ field, isWide: true })),
  ].map(({ field, isWide = false }) => {
    field.result.load("text");
    return { field, isWide, where: field.result.compareLocationWith(sel), home: isWide && half ? field.result.compareLocationWith(paragraph) : null };
  });
  if (near.length) await context.sync();
  look = near.map((n) => n.where.value).join(", ");
  return near;
}
let look = "";                                         // what Word said about them the last time, for Details
export const lastLook = () => look;
const found = (n) => (n ? { kind: fieldKind(n.field.code), raw: n.field.code, text: n.field.result.text } : null);
const best = (near, ...how) => how.map((rx) => near.find((n) => rx.test(n.where.value))).find(Boolean);

// At the edge of a citation, inside it or just beside it, Word for Mac (16.121) calls the cursor neither inside nor touching:
// the field's hidden characters stand between them. A one-digit number is all edge. So: the citation whose text doesn't get
// longer when it is stretched to the cursor.
async function touched(context, sel, near) {
  const tries = near.filter((n) => fieldKind(n.field.code) === "citation").map((n) => ({ n, whole: n.field.result.expandTo(sel) }));
  tries.forEach((t) => t.whole.load("text"));
  if (!tries.length) return null;
  await context.sync();
  const hit = tries.find(({ n, whole }) => seenText(whole.text, n.field.code) === seenText(n.field.result.text));
  return hit ? hit.n : null;
}

export async function whereIsCursor() {
  return Word.run(async (context) => ({ note: (await place(context)).note }));
}

// The citation or the reference list the cursor is in: {kind: "citation" or "bibliography", raw, text}, or null.
export async function atCursor() {
  return Word.run(async (context) => {
    const at = await place(context);
    const near = await nearby(context, at);
    return found(best(near, INSIDE, TOUCHING) || await touched(context, at.sel, near));
  });
}
export async function citationAtCursor() {
  const hit = await atCursor();
  return hit && hit.kind === "citation" ? { raw: hit.raw, text: hit.text } : null;
}
// The same for the panel, which asks at every move of the cursor: only the paragraph is read. Nothing there is no error. Word for the web
// isn't asked about the edges of a citation: each time would be an Undo step there (see `overview` in session.js).
export async function citationHere() {
  try {
    return await Word.run(async (context) => {
      const { sel } = await place(context);
      const near = await nearby(context, { sel, note: true });
      const hit = found(best(near, INSIDE, HOLDING) || (support().write ? await touched(context, sel, near) : null));
      return hit ? { raw: hit.raw, text: hit.text } : null;
    });
  } catch { return null; }
}
export function watchCursor(moved) {
  const type = Office.EventType.DocumentSelectionChanged;
  Office.context.document.addHandlerAsync(type, moved);
  return () => Office.context.document.removeHandlerAsync(type, { handler: moved });
}

// A new field after the selection (or behind another range: `where` "After"). If Word doesn't take it as it was written,
// it is removed again.
// Word makes an Addin field without a place for text: what is written to its result lands behind the field (Word for Mac
// 16.121). A Quote field has text, and stays whole when it gets another code, so a citation starts as one.
// `text`: its text, or its runs; `cursor`: put the cursor behind it as soon as it is there; `along`: more to do at the end, when it is
// read back. Returns {field, took: the same field as the document has it, text: what Word shows}.
async function addField(context, sel, code, text, where = "End", { cursor = false, along = () => {} } = {}) {
  const runs = typeof text === "string" ? [{ text }] : text;
  const wanted = runs.map((r) => r.text).join("");
  const field = sel.insertField(where, "Quote", '"[?]"', false);
  if (cursor) field.select("End");
  await context.sync();
  let took = null;
  try {
    field.code = code;
    writeRuns(field.result, runs, {});
    await context.sync();
    // Read from the document again: the field at hand says what it was given, also when the text landed elsewhere.
    const { fields } = field.result.paragraphs.getFirst().getRange("Whole");
    fields.load("items/code");
    await context.sync();
    const same = fields.items.filter((f) => sameCode(f.code, code));
    same.forEach((f) => f.result.load("text"));
    along();
    await context.sync();
    took = same.find((f) => bare(f.result.text) === bare(wanted));
  } catch { /* it didn't take it */ }
  if (!took) {
    try { field.delete(); await context.sync(); } catch { /* an Undo took it away */ }
    throw Object.assign(new Error("This Word didn't store the citation as a field, so it was taken out again. Nothing else changed. " +
      `If it goes right behind an equation: ${OUT_OF_EQUATION}`), { refused: true });
  }
  return { field, took, text: took.result.text };
}

// If Word changed a character (a kind of space, say), the citation notes what is there, as in `check`. It goes with the next round trip.
function noteText(field, data, text) {
  if (isOpen(data.properties) || text === data.properties.plainCitation) return;
  data.properties.plainCitation = text;
  field.code = citationCode(data);
}

// Seen right behind an equation in Word for Mac 16.121. The cursor is in the equation then, and so is a space typed there,
// until the Right arrow takes it out. The space can be deleted again once the citation is there.
const OUT_OF_EQUATION = "press the Right arrow once, type a space, then insert the citation again.";
// The text markers Word finds in the paragraph of a range (it doesn't look into equations), with where each is to the range: [{hit,
// where}], or null if it can't look for them.
async function markersAt(context, range) {
  try {
    const hunt = startsIn(range.paragraphs.getFirst());
    await context.sync();
    if (!hunt.starts.items.length) return [];
    endsOf(hunt);
    await context.sync();
    textsOf(hunt);
    const all = hunt.found.map(({ range: hit }) => ({ hit, where: hit.compareLocationWith(range) }));
    await context.sync();
    return all.filter(({ hit }) => looksRight(hit.text)).map(({ hit, where }) => ({ hit, where: where.value }));
  } catch { return null; }
}

// What stands in front of the cursor in its paragraph, or "" where Word can't tell.
async function textBefore(context, sel) {
  try {
    const end = sel.getRange("End");
    const front = end.paragraphs.getFirst().getRange("Start").expandTo(end);
    [front, sel].forEach((r) => r.load("text"));
    await context.sync();
    const lines = /[\r\n]$/.test(sel.text) ? sel : front;             // the mark of a paragraph is selected too: the text goes in front of it
    return seenText(lines.text.replace(/[\r\n]+$/, ""));
  } catch { return ""; }
}
// The letters of a word (not in a script that has no spaces), numbers, and what closes a sentence or a bracket.
const NO_SPACES = ["Han", "Hiragana", "Katakana", "Thai", "Lao", "Khmer", "Myanmar"].map((s) => `\\p{Script=${s}}`).join("");
const WORD_ENDS = new RegExp(`(?:(?![${NO_SPACES}])\\p{L}\\p{M}*|[\\p{N}.,;:!?)\\]\u2019\u201d%])$`, "u");

// Puts what is cited at the cursor: pieces of {data} (a citation, with its `runs` if its text is final) and {text} (the document's own words, also a text marker), in
// turns. `isWord` of the first one: with a space in front of it, if another word stands there. The text goes in first, then each citation
// behind its text, both from the last one to the first: text added at the end of a piece of text belongs to that piece from then on (Word
// for Mac 16.121), and the citation would land behind both.
// All of it is taken out again if Word doesn't take a citation.
export async function insertPieces(pieces) {
  mustWrite();
  if (await insertAtCursor(pieces)) return;
  await clearUnfinished({ here: true });
  await insertAtCursor(pieces, { isCleared: true });
}
const REFUSED = {
  citation: "The cursor is inside a citation. Click beside it, or use Edit Citation.",
  bibliography: "The cursor is inside the reference list. Click in the text where the citation goes.",
  unfinished: "The cursor is inside an unfinished citation, [?]. Click beside it, then cite again.",
};
// Returns false, with nothing written, if there is a field here that an Undo of Cite left and `isCleared` doesn't say that it was seen to:
// after the Undo the cursor may be in there, and the citation would go in there too.
function insertAtCursor(pieces, { isCleared = false } = {}) {
  return Word.run(async (context) => {
    const at = await place(context);
    const refuse = (hit) => new Error(REFUSED[hit.kind]);
    const near = await nearby(context, { ...at, half: true });
    if (!isCleared && near.some(({ field, home }) => fieldKind(field.code) === "unfinished" && !(home && APART.test(home.value)))) return false;
    const hit = found(best(near, INSIDE));
    if (hit) throw refuse(hit);
    const wide = near.filter((n) => n.isWide).map(({ field }) => field);
    // Update would put the marker's citation in the place of all that stands between its brackets, also of a new citation.
    if ((await markersAt(context, at.sel.getRange("End")) || []).some(({ where }) => INSIDE.test(where))) {
      throw new Error("The cursor is inside a text marker, [[flor: …]]. Click behind its last bracket, then cite again.");
    }
    const space = pieces[0].isWord && WORD_ENDS.test(await textBefore(context, at.sel)) ? " " : "";
    const markers = pieces.flatMap((p) => (p.text && p.text.match(MARKERS)) || []).length;
    await untracked(context, async () => {
      const texts = [];                                // both with the last one first
      const fields = [];
      const places = [];
      for (const p of pieces.slice().reverse()) {
        if (p.text === undefined) { places.push({ ...p, behind: null }); continue; }
        const next = texts[texts.length - 1];
        const words = p === pieces[0] ? space + p.text : p.text;
        const text = next ? next.insertText(words, "Start") : at.sel.insertText(words, "End");
        texts.push(text);
        places.filter((x) => !x.behind).forEach((x) => { x.behind = text; });
      }
      // Right behind a raised citation, new text would be raised like it.
      texts.forEach((t) => { t.font.superscript = false; });
      try {
        if (texts.length) await context.sync();
        const there = markers ? await markersAt(context, texts[0]) : null;
        if (there && there.filter(({ where }) => !APART.test(where)).length < markers) {
          throw new Error("The cursor was in an equation, where Word doesn't find a text marker again, so it was taken out. Nothing else changed. To " +
            `cite right behind the equation: ${OUT_OF_EQUATION}`);
        }
        for (const { data, runs, behind } of places) {
          const { field, text } = await addField(context, behind || at.sel, citationCode(data), runs || data.properties.plainCitation, behind ? "After" : "End");
          fields.push(field);
          if (runs) noteText(field, data, text);
        }
        // At the very edge of a citation only the result tells whether the cursor was in it. The new one doesn't count: with several formats
        // ("(Kim et al., 2020)" with "et al." in italics) the range at hand is only its first piece.
        const isNew = ({ field }) => places.some(({ data }) => sameCode(field.code, citationCode(data)));
        const around = await nearby(context, { sel: texts[texts.length - 1] || fields[0].result, note: at.note, wide, half: true });
        const holder = found(best(around.filter((n) => !isNew(n)), HOLDING));
        if (holder) throw refuse(holder);
      } catch (err) {
        for (const part of [...fields, ...texts.reverse()]) {            // the first text is in the ones behind it
          try { part.delete(); await context.sync(); } catch { /* it never got there */ }
        }
        throw err;
      }
      const last = pieces[pieces.length - 1].text === undefined ? fields[0] : texts[0];
      try { last.select("End"); await context.sync(); } catch { /* the cursor stays where it was */ }
    });
    return true;
  });
}

// ------------------------------------------------------------------ what an Undo of Cite may leave
// A field that says "[?]" and isn't a citation yet (addField). It goes, but nothing that the person has put into it since. Typed words become the
// document's own text. One with a citation or another field in it stays as it is: what Word does with the inner field when the outer one goes
// hasn't been seen. So does one with words in a Word that can't make text of a field.
// `here`: only what the cursor is in or right beside. Returns {gone: how many, kept: [the text of each that stays]}.
export async function clearUnfinished({ here = false } = {}) {
  mustWrite();
  let all = null;
  for (let turn = 1; ; turn += 1) {
    const { count, kept, again } = await clearOnce({ here, isLast: turn === 3 });
    if (all === null) all = count;
    if (!again) return { gone: Math.max(0, all - kept.length), kept };
  }
}
// `again`: look once more, because one stood in another one, or to see whether Word has done it. `isLast`: what has words in it now stays.
function clearOnce({ here, isLast }) {
  return Word.run(async (context) => {
    const fields = here ? await unfinishedHere(context) : (await collect(context)).unfinished.map(({ field }) => field);
    if (!fields.length) return { count: 0, kept: [], again: false };
    const seen = fields.map((field) => {
      const inner = field.result.fields;
      field.result.load("text");
      inner.load("items/code");
      return { field, inner, marks: null, letters: [] };
    });
    await context.sync();
    try {                                              // the "[?]" of each, and its three letters
      const marks = seen.map(({ field }) => { const all = field.result.search("[?]"); all.load("items/text"); return all; });
      await context.sync();
      const letters = marks.map(({ items }) => items.slice(0, 1).flatMap((mark) => [..."[?]"].map((c) => mark.search(c))));
      letters.flat().forEach((all) => all.load("items/text"));
      if (letters.flat().length) await context.sync();
      seen.forEach((x, i) => Object.assign(x, { marks: marks[i].items, letters: letters[i].flatMap((all) => all.items.slice(0, 1)) }));
    } catch { /* Word doesn't search */ }
    const kept = [];
    let freed = 0;
    await untracked(context, async () => {
      for (const { field, inner, marks: found, letters } of seen.reverse()) {       // the inner one of two first
        const text = seenText(field.result.text);
        // Whether Word counts the field itself among those in its text isn't known.
        const isAlone = inner.items.every((f) => fieldKind(f.code) === "unfinished") && !(inner.items.length && found && found.length > 1);
        // Only the "[?]" goes, and the rest becomes text: whatever else is there may be the person's, even a "?" or what Word doesn't show (words
        // that were deleted with Track Changes). With two "[?]" one is theirs, and nothing tells which.
        // Letter by letter: the person may type between them at that very moment.
        const free = async () => {
          letters.forEach((letter) => letter.delete());
          field.unlink();
          await context.sync();
          freed += 1;
        };
        const drop = async () => {
          field.result.load("text");
          field.delete();
          await context.sync();
          const typed = seenText(field.result.text).replace("[?]", "");        // at that moment: the cursor is there
          if (typed) { context.document.getSelection().insertText(typed, "Start").select("End"); await context.sync(); }
        };
        let isDone = false;
        const ways = [text && found && found.length < 2 && !isLast && canUnlink() && free, (!text || text === "[?]") && drop];
        for (const way of ways.filter((w) => w && isAlone)) {
          if (!isDone) try { await way(); isDone = true; } catch { /* the next one, or it stays */ }
        }
        if (!isDone) kept.push(text);
      }
    });
    return { count: seen.length, kept: kept.reverse(), again: !isLast && (freed > 0 || (kept.length > 0 && kept.length < seen.length)) };
  });
}
// Those the cursor is in, or right beside. As in `touched`, Word may say neither at the edge. One may begin a few paragraphs above.
async function unfinishedHere(context) {
  const { sel, note } = await place(context);
  const paragraph = sel.paragraphs.getFirst().getRange("Whole");
  const { fields } = bodyOf(context, sel, note);
  fields.load("items/code");
  await context.sync();
  const all = fields.items.filter((f) => fieldKind(f.code) === "unfinished").map((field) => {
    field.result.load("text");
    return { field, where: field.result.compareLocationWith(sel), near: field.result.compareLocationWith(paragraph) };
  });
  if (all.length) await context.sync();
  const edges = all.filter((x) => !TOUCHING.test(x.where.value) && !APART.test(x.near.value));
  edges.forEach((x) => { x.whole = x.field.result.expandTo(sel); x.whole.load("text"); });
  try { if (edges.length) await context.sync(); } catch { edges.forEach((x) => { x.whole = null; }); }
  return all.filter(({ field, whole, where }) => TOUCHING.test(where.value) || (whole && seenText(whole.text, field.code) === seenText(field.result.text)))
    .map(({ field }) => field);
}

export async function insertList() {
  mustWrite();
  await clearUnfinished({ here: true });               // or the list would go into what an Undo of this very thing left
  await Word.run(async (context) => {
    const { sel, note } = await place(context);
    const paragraph = sel.paragraphs.getFirst();
    paragraph.load("text");
    const fields = context.document.body.fields;
    fields.load("items/code");
    await context.sync();
    if (fields.items.some((f) => fieldKind(f.code) === "bibliography")) {
      throw new Error("This document already has a reference list. Update brings it up to date.");
    }
    if (note || paragraph.text.trim()) {
      throw new Error("Click in an empty line of the text where the reference list should start, then try again.");
    }
    await untracked(context, async () => {
      const { field } = await addField(context, sel, listCode(), EMPTY_LIST_TEXT);
      field.result.paragraphs.getFirst().styleBuiltIn = "Bibliography";
      await context.sync();
      await asItsStyle(context, field.result.paragraphs.getFirst());
    });
  });
}

// The indents and spacing that the line had by itself would win over those of its style, in every entry of the list. In a document whose list
// was deleted, the style is as the person has it, so it isn't set again.
async function asItsStyle(context, paragraph) {
  try {
    const { paragraphFormat } = context.document.getStyles().getByNameOrNullObject("Bibliography");
    [paragraph, paragraphFormat].forEach((x) => x.load(LAYOUT.join(",")));
    await context.sync();
    LAYOUT.filter((name) => Math.abs(paragraph[name] - paragraphFormat[name]) > 0.1).forEach((name) => { paragraph[name] = paragraphFormat[name]; });
    await context.sync();
  } catch { /* the list is there, and Update gives a first one its layout */ }
}

// ------------------------------------------------------------------ citations typed as text (typed.js)
// Puts a citation in the place of markers. `seen`: the markers readDocument gave; `jobs`: [{index, data, runs}], what goes in, with
// its final text, so that there is less to write afterwards (each step is one more Undo); `gone`: the indexes of those that an Undo
// has brought back beside their citation (`twin`). The marker goes when Word has taken its citation, so nothing is lost if it
// doesn't: it stays as text then, as one right behind an equation may. So does one the person changes in that time. Returns {refused,
// changed}: the indexes of those. `meanwhile`: see `untracked`.
// If the cursor is right behind a marker, it is behind the citation as soon as that is there: the person goes on typing. Later it
// would be in the wrong place among the new letters, or somewhere else by then.
export async function replaceMarkers(seen, jobs, gone = [], { onProgress = () => {}, meanwhile = false } = {}) {
  mustWrite();
  return Word.run(async (context) => {
    const { markers, citations } = await collect(context, { typed: true });
    if (markers.length !== seen.length || markers.some((m, i) => m.text !== seen[i].text || Boolean(m.inList) !== Boolean(seen[i].inList))) throw new Error(MOVED);
    if (gone.length) {
      await twins(context, markers, citations);
      if (gone.some((i) => markers[i].twin !== "undone")) throw new Error(MOVED);     // without its citation, a marker is all there is
    }
    const typing = jobs.length ? await justTyped(context, jobs.map(({ index }) => markers[index])) : null;
    return untracked(context, async () => {
      const refused = [];
      const changed = [];
      let done = 0;
      // From the end of the document, except the one the person has just typed: that one first.
      const work = [...jobs, ...gone.map((index) => ({ index }))].sort((a, b) => b.index - a.index);
      if (typing) work.unshift(...work.splice(work.findIndex((w) => markers[w.index] === typing), 1));
      let near = null;                                 // the marker whose paragraph was asked for with the last round trip
      for (const [n, { index, data, runs }] of work.entries()) {
        const { range, text, before } = markers[index];
        let made = null;
        if (data) {
          onProgress(`Turning text markers into citations: ${done += 1} of ${jobs.length}…`);
          if (near !== range) try { paragraphOf(range).load("text"); await context.sync(); } catch { /* then an Undo isn't noticed */ }
          try {
            made = await addField(context, range, citationCode(data), runs || data.properties.plainCitation, "After",
              { cursor: markers[index] === typing, along: () => range.load("text") });
          } catch (err) {
            if (!err.refused) throw err;
            refused.push(index);
            continue;
          }
          if (range.text !== text) {                   // a page typed into it, or it was deleted
            try { made.field.delete(); await context.sync(); } catch { /* an Undo took it away */ }
            if (range.text) changed.push(index);
            continue;
          }
          noteText(made.field, data, made.text);
          remember(range, text);
          madeOf.set(data.citationID, text);
        }
        // The marker goes, and its citation is looked at once more: the person may have pressed Undo in between.
        const citation = made ? made.took : citations[before].field;
        const isThere = async (more = () => {}) => {
          citation.load("code");
          citation.result.load("text");
          more();
          try { await context.sync(); } catch { return null; }
          return sameCode(citation.code, made ? citationCode(data) : citations[before].raw) && (!made || bare(citation.result.text) === bare(made.text));
        };
        if (!made) take(stillBack, text);
        range.delete();
        near = work[n + 1] ? markers[work[n + 1].index].range : null;
        let ok = await isThere(() => { if (near) paragraphOf(near).load("text"); });
        if (ok === null) { near = null; ok = await isThere(); }
        if (!ok) {
          range.insertText(text, "Start");
          await context.sync();
          throw new Error(MOVED);
        }
      }
      return { refused, changed };
    }, meanwhile);
  });
}
// The one of some text markers that the cursor is right behind, if any.
async function justTyped(context, markers) {
  const sel = context.document.getSelection();
  sel.load("text");
  const places = markers.map((m) => m.range.compareLocationWith(sel));
  try { await context.sync(); } catch { return null; } // where the cursor is doesn't matter then
  return sel.text ? null : markers.find((_, i) => /^(AdjacentBefore|ContainsEnd)$/.test(places[i].value)) || null;
}

// The text markers in paragraphs that changed, by the names Word gave them (`watch`): their texts, or null if a paragraph isn't
// there anymore or this Word can't tell. One round trip, also in a long document.
export async function peek(paragraphs) {
  try {
    return await Word.run(async (context) => {
      const all = paragraphs.map((id) => context.document.getParagraphByUniqueLocalId(id));
      all.forEach((p) => p.load("text"));
      await context.sync();
      return all.flatMap((p) => p.text.match(MARKERS) || []);
    });
  } catch { return null; }
}

// ------------------------------------------------------------------ citations made into text (unformatted.js)
// Word can turn a field into its text since version 2508 (Mac: 16.100).
const canUnlink = () => Office.context.requirements.isSetSupported("WordApiDesktop", "1.4");
export function mustUnlink() {
  mustWrite();
  if (canUnlink()) return;
  throw new Error("This Word can't turn citations into text yet. It needs Microsoft 365, version 2508 or later on Windows, 16.100 or later " +
    "on a Mac. Nothing was changed.");
}

// `seen`: readDocument; `jobs`: [{index, text, before}] from planMarkers. As in applyPlan, one is done first and looked at. If Word
// doesn't take it, that citation gets its text back, and the error says so (`nothingChanged`).
export async function writeMarkers(seen, jobs, { onProgress = () => {} } = {}) {
  mustUnlink();
  const latest = jobs.slice().sort((a, b) => b.index - a.index);         // from the end of the document
  const steps = [latest.slice(0, 1), latest.slice(1)].filter((s) => s.length);
  // The first one as it was, if it is still a citation.
  async function takeBack(turns, w, then) {
    try {
      await turns.next();
      const { context } = turns;
      const r = (await collect(context)).citations[w.index];
      if (!r || !sameCode(r.raw, then.raw)) return false;
      const runs = w.before.map((x) => x.text).join("") === then.text ? w.before : [{ text: then.text }];
      if (r.text !== then.text) writeRuns(r.field.result, runs, {});
      await context.sync();
      return true;
    } catch { return false; }
  }
  const failed = (why, isBack) => Object.assign(new Error(`Word didn't turn a citation into text (${why}). ` +
    (isBack ? "Nothing was changed." : "Undo in Word takes the last changes back. Nothing more was written.")), { nothingChanged: isBack });
  await inTurns(async (turns) => {
    let holds = seen.citations.map(plain);
    let now;                                           // with the markers: Update has to find them again, so this Word must be able to
    try { now = await collect(turns.context, { typed: true }); } catch (err) { throw failed(`it can't look for them: ${wordError(err)}`, true); }
    if (!unchanged(now.citations, holds)) throw Object.assign(new Error("The document changed meanwhile. Nothing was " +
      "turned into text. Try again."), { nothingChanged: true });
    let markers = now.markers.length;
    let done = 0;
    for (const step of steps) {
      for (let i = 0; i < step.length; i += BATCH) {
        const some = step.slice(i, i + BATCH);
        if (i) {                                       // the person may have typed in one of them since they were read
          some.forEach((w) => now.citations[w.index].field.result.load("text"));
          await turns.context.sync();
          if (some.some((w) => now.citations[w.index].field.result.text !== holds[w.index].text)) {
            throw new Error("The document changed while Florilegium was turning its citations into text, so it stopped. The others are " +
              "citations still: choose the same again for them.");
          }
        }
        for (const w of some) {
          const { field } = now.citations[w.index];
          writeRuns(field.result, [{ text: w.text }], formatsOf(w.before));
          field.unlink();
        }
        try { await turns.context.sync(); } catch (err) {
          throw failed(wordError(err), step === steps[0] && await takeBack(turns, step[0], holds[step[0].index]));
        }
        done += some.length;
        onProgress(`Turning citations into text: ${done} of ${jobs.length}…`);
      }
      const gone = new Set(step.map((w) => w.index));
      const left = holds.filter((_, i) => !gone.has(i));
      await turns.next();
      now = await collect(turns.context, { typed: true });
      markers += step.length;
      if (!unchanged(now.citations, left) || now.markers.length !== markers) {
        throw failed("the text isn't there as it was written", step === steps[0] && await takeBack(turns, step[0], holds[step[0].index]));
      }
      holds = left;
    }
  });
}

// Gives a reference list new settings. Its text follows with the next Refresh.
export async function replaceListCode({ raw }, code) {
  mustWrite();
  await Word.run(async (context) => {
    const list = (await collect(context)).lists.find((r) => sameCode(r.raw, raw));
    if (!list) throw new Error(MOVED);
    await untracked(context, async () => { list.field.code = code; await context.sync(); });
  });
}

// The one of `citations` that was opened to edit: [{raw, text, …}].
export function toEdit(citations, { raw, text }) {
  const same = citations.filter((r) => sameCode(r.raw, raw));
  if (!same.length) {
    throw Object.assign(new Error("This citation changed or was deleted meanwhile. Click in it and choose Edit Citation again."), { isGone: true });
  }
  if (same.length > 1) {
    throw new Error("This citation was copied, and the copies are still linked. Click Update first, then edit it.");
  }
  // Another number is fine: While You Write may have given it one, and its code stays the same then.
  const isRenumbered = () => { const p = parseCitation(raw).data.properties; return isOpen(p) && isAsNoted(p, text) && isAsNoted(p, same[0].text); };
  if (same[0].text !== text && !isRenumbered()) throw new Error("This citation's text changed meanwhile. Choose Edit Citation again.");
  return same[0];
}
// Its marker, from an Undo, may be back beside it.
export function isEdited(raw, code) {
  const [was, is] = [raw, code].map((x) => (parseCitation(x).data || {}).citationID);
  if (madeOf.has(was)) madeOf.set(is, madeOf.get(was));
}
// Gives one citation a new code (after an edit). Its text follows with the next Refresh.
export async function replaceCode(cite, code) {
  mustWrite();
  await Word.run(async (context) => {
    const { field } = toEdit((await collect(context)).citations, cite);
    await untracked(context, async () => { field.code = code; await context.sync(); });
    isEdited(cite.raw, code);
  });
}

// Saves the document, and returns whether it is saved now. One without a name gets Word's own window for it, where Word can (since WordApi 1.5).
// That way of saving is for such a document only: for others it "won't take effect", as Microsoft says. And the plain way is for the others only:
// Word gives a document without a name one of its own, without asking. Returns null when Word has asked and it isn't saved: Word for Mac answers
// after some seconds while its window is still open, with a GeneralException (seen on 2026-12-31), so nobody knows yet whether the person will
// choose a name or click Cancel.
export async function save() {
  mustWrite();
  const start = Date.now();
  const file = await isNamed();
  const asks = file !== "yes" && Office.context.requirements.isSetSupported("WordApi", "1.5");
  const note = (what) => { lastSave = `${what} after ${Date.now() - start} ms${asks ? ", asked for a name" : ""}; it had a file: ${file}`; };
  let isSaved = false;
  let answer = "not saved";
  try { isSaved = await saveAs(asks ? "Prompt" : ""); } catch (err) {
    answer = `not saved (${wordError(err)})`;
    note(answer);
    if (!asks || file !== "no" || err.code !== "GeneralException") throw err;
  }
  if (!isSaved && asks && await isNamed() === "yes") isSaved = await saveAs("");
  if (isSaved) named.add(Office.context.document);
  note(isSaved ? "saved" : answer);
  return isSaved || (asks && file === "no" ? null : false);
}
// The same for Details in Settings.
let lastSave = "";
export const howSaved = () => lastSave;
// Whether Word asks for a name in a window of its own when this document is saved.
export const asksForName = async () => await isNamed() === "no" && Office.context.requirements.isSetSupported("WordApi", "1.5");
// Whether the document has a file now: "yes", "no", or "?" if Word can't tell. `url` is from the time when the add-in's page started, and stays
// empty when the document gets one (read in Office.js in December 2026); the file's properties are asked for anew.
const named = new WeakSet();
async function isNamed() {
  const { document } = Office.context;
  if (named.has(document) || NAMED.test(document.url || "")) return "yes";
  let late;
  const url = await new Promise((resolve) => {
    late = setTimeout(() => resolve(null), 2000);
    try { document.getFilePropertiesAsync((r) => resolve(r && r.status !== "failed" ? (r.value && r.value.url) || "" : null)); } catch { resolve(null); }
  });
  clearTimeout(late);
  if (url === null) return "?";
  if (!NAMED.test(url)) return "no";
  named.add(document);
  return "yes";
}
const NAMED = /[\\/]/;
function saveAs(how) {
  return Word.run(async (context) => {
    const { document } = context;
    if (how) document.save(how); else document.save();
    for (let looks = 1; ; looks += 1) {                // Word may say it a moment later. The first look comes along with the saving: a letter
      document.load("saved");                          // that the person types between the two makes the document an unsaved one again
      await context.sync();
      if (document.saved || looks === 4) return document.saved;
      await new Promise((resolve) => { setTimeout(resolve, 250); });
    }
  });
}

// Selects a citation in the text, to show it. `index`: which one it was, for copies that are still the same.
export async function showCitation(cite) {
  await Word.run(async (context) => {
    foundAgain(await collect(context), cite).field.result.select();
    await context.sync();
  });
}
// How it stands in the text now: {raw, text}.
export function citationNow(cite) {
  return Word.run(async (context) => { const { raw, text } = foundAgain(await collect(context), cite); return { raw, text }; });
}
// It may have another number, or have been edited, since the panel read it: then it is the one with its ID, or else the one in its place with
// one of its papers.
function foundAgain({ citations }, { raw, text, index = -1 }) {
  const same = (r) => r && sameCode(r.raw, raw) && sameText(r.text, text);
  const papers = (code) => ((parseCitation(code).data || {}).citationItems || []).flatMap((it) => it.uris || []);
  const idOf = (code) => (parseCitation(code).data || {}).citationID;
  const its = citations.filter((r) => idOf(raw) && idOf(r.raw) === idOf(raw));       // two if it was copied
  const there = citations[index];
  const hit = same(there) ? there : citations.find(same) || (its.length === 1 && its[0]) || (there && papers(there.raw).some((uri) => papers(raw).includes(uri)) ? there : null);
  if (!hit) throw new Error("That citation isn't there anymore. Click Update.");
  return hit;
}

// Gives the keyboard back to the text. While the citations panel is open, Word gives it to the panel when one of the add-in's windows
// closes, and what is typed then goes nowhere (Word for Mac 16.121). `has()`: whether the panel has it. Returns what it did, for Details.
export async function backToText(has = () => false) {
  const did = [`before ${has()}`];
  await Word.run(async (context) => {
    const { sel, field } = await selected(context);
    // The citation or the text marker that is selected, as after a click in the panel: the next letter would replace it.
    if (field || isMarker(sel.text)) (field || sel).select("End");
    else if (has()) sel.select();                      // or the person is typing, and the cursor would go back to where it was
    await context.sync();
    did.push(`after select ${has()}`);
    // Not without need: it would bring Word in front of the program the person is in.
    if (!has() || !Office.context.requirements.isSetSupported("WordApiDesktop", "1.4")) return;
    context.document.activeWindow.activate();
    context.document.activeWindow.setFocus();
    await context.sync();
    did.push(`after activate ${has()}`);
  });
  return did.join(", ");
}
const isMarker = (text) => text && text.replace(MARKERS, "") === "";
// Edit Citation opens: the cursor goes behind the citation it is in, because its text is written anew, and what the person types after that
// would go in there. Not when the window closes: Word takes a few round trips to find the citation, and the person may be typing by then.
export async function leaveCitation() {
  await Word.run(async (context) => {
    const { sel, field } = await selected(context, { isDone: true });
    if (!field && !isMarker(sel.text)) return;
    (field || sel).select("End");
    await context.sync();
  });
}
// The selection, and the citation it is, or lies in. `isDone`: also if it is only a cursor.
async function selected(context, { isDone = false } = {}) {
  const sel = context.document.getSelection();
  sel.load("text");
  await context.sync();
  try {
    if (sel.text || isDone) {
      const near = await nearby(context, { sel, note: true });
      return { sel, field: (best(near, INSIDE, HOLDING) || await touched(context, sel, near) || {}).field };
    }
  } catch { /* in a text box, say */ }
  return { sel };
}
export async function showMarker({ text, index = -1 }) {
  await Word.run(async (context) => {
    const { markers } = await collect(context, { typed: true });
    const hit = markers[index] && markers[index].text === text ? markers[index] : markers.find((m) => m.text === text);
    if (!hit) throw new Error("That text isn't there anymore.");
    hit.range.select();
    await context.sync();
  });
}

// ------------------------------------------------------------------ while the person writes (instant.js)
// Calls `touched` whenever something in the text changes, with Word's names for the paragraphs, until the function it returns is
// called. How it knows is in `watching`, for Details: Word reports changed paragraphs since WordApi 1.6; an older one only that
// the cursor moved.
let watching = "";
export const howWatched = () => watching;
export async function watch(touched) {
  let seen = 0;
  const say = (how) => { watching = `${how}, ${seen} so far`; };
  if (Office.context.requirements.isSetSupported("WordApi", "1.6")) {
    const heard = async (e) => { seen += 1; say("changed paragraphs"); touched((e && e.uniqueLocalIds) || []); };
    const left = async () => heard();                  // a paragraph that is gone can't be read
    const events = await Word.run(async (context) => {
      const { document } = context;
      const all = [document.onParagraphChanged.add(heard), document.onParagraphAdded.add(heard), document.onParagraphDeleted.add(left)];
      await context.sync();
      return all;
    });
    say("changed paragraphs");
    return async () => {
      watching = "";
      await Word.run(events[0].context, async (context) => { events.forEach((e) => e.remove()); await context.sync(); });
    };
  }
  const type = Office.EventType.DocumentSelectionChanged;
  const heard = () => { seen += 1; say("moves of the cursor"); touched([]); };
  Office.context.document.addHandlerAsync(type, heard);
  say("moves of the cursor");
  return async () => { watching = ""; Office.context.document.removeHandlerAsync(type, { handler: heard }); };
}

// Office can start an add-in with a document, but then Word says "This add-in is no longer available" wherever the document is opened
// with another version of the add-in or without it (Word for Mac 16.121): on a coauthor's computer, and after every release. So
// no document asks for that, and one that did before 0.7.0 was out stops doing it. One that never did isn't touched.
export async function startOnlyByClick() {
  const { addin, StartupBehavior = {} } = Office;
  if (!addin || !addin.getStartupBehavior || !addin.setStartupBehavior) return;
  if (String(await addin.getStartupBehavior()).toLowerCase() === "load") await addin.setStartupBehavior(StartupBehavior.none || "None");
}

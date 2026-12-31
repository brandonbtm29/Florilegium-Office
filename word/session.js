// What the pane's buttons do, step by step: read the document, get what is missing from Florilegium, plan, write, and
// say what happened. The document, Florilegium and the style files come in from outside, so it can be tested.

import {
  citationCode, florilegiumId, itemForDocument, newPrefs, parseCitation, parsePrefs, prefsProperties, randomId, styleAddress, styleName, unescapeXml,
} from "./zotero.js?v=0.8.0";
import { makeDocumentFormatter } from "./cite.js?v=0.8.0";
import { applyEdit, citationOf, createOurs, editModel, idsToFetch, inWords, isHalfDone, planRefresh, readReferences, sentenceOf, unreadable } from "./plan.js?v=0.8.0";
import { HOLDS, markerFor, readMarker } from "./typed.js?v=0.8.0";
import { addToList, backInList, fromMarker, onlyInList, planMarkers, takeFromList } from "./unformatted.js?v=0.8.0";
import { leaveOutYear } from "./shown.js?v=0.8.0";
import { citesOf, signatureOf } from "./instant.js?v=0.8.0";
import { markedIds, overviewOf } from "./overview.js?v=0.8.0";
import { isStill } from "./byhand.js?v=0.8.0";
import { NUMBER, bare, createWritten, nameOf } from "./entries.js?v=0.8.0";
import { writeAlone } from "./alone.js?v=0.8.0";
import { htmlRuns, plainText } from "./richtext.js?v=0.8.0";
import { notedRuns } from "./noted.js?v=0.8.0";

const US = "en-US";
const AT_EACH_CLICK = "at each click";
const FRESH = 1000;                                    // ms for which what a look has read still counts
const raised = (runs) => runs.every((r) => r.sup);
const [SLOW, LONG] = [5000, 20];                       // ms that an update nobody asked for may take, and in how long a document that counts: citations
const some = (n, one, many = one + "s") => `${n} ${n === 1 ? one : many}`;
// How a reference list was written (`ways` in document.js), and what Word did when less was tried.
const wayOf = ({ way, one, few, inPlace }) => {
  const others = [one, few, inPlace].filter(Boolean).join(" and ");
  return ` (${{ one: "in one piece", few: "only what changes", inPlace: "every entry in its place", whole: "entry by entry, from nothing" }[way]}${others && `, after ${others}`})`;
};

// The formatter, which gives its last result again for the same document: text markers are worked out once before they go in and once
// with all the rest, and with 500 citations each time takes about a second.
function oneTime(formatter) {
  let last = {};
  return { ...formatter, format: (...what) => {
    const key = JSON.stringify(what);
    if (last.key !== key) last = { key, made: formatter.format(...what) };
    return last.made;
  } };
}

// Beside the style, Florilegium's part of the document (`extras`) holds:
//   instant    Instant Formatting: "on" also while the person writes, "off" only when they click Update; without it, at each click
//   before     what `instant` was before the citations were made into text, to go back to (AT_EACH_CLICK for nothing). While it is there,
//              Cite puts in such text too
//   staysSlow  the person doesn't want to be asked whether to number as you go, however long an update takes
//   addresses  what the papers of such citations are called in Zotero (unformatted.js)
//   listed     the papers Florilegium put only in the reference list
// `doc`: document.js; `library`: shared/library.js; `usEnglish()`: the en-US locale's XML; `onProgress(text)`;
// `onInstant(value)`: the document's Instant Formatting was changed.
export function createSession({ doc, library, usEnglish, onProgress = () => {}, onInstant = () => {} }) {
  let base = null;                                     // Florilegium's address while it is connected
  const addresses = {};                                // what `extras.addresses` ever had: an Undo can bring a marker back later
  const formatters = new Map();
  const ours = createOurs();                           // the texts written so far
  const written = createWritten();                     // the reference lists
  const wrote = new Map();                             // and their entries, whatever became of them (typedInto in byhand.js)
  let inLists = new Set();                             // the papers that have one now
  let hasNumbers = null;                               // whether these entries have numbers in front, null if nobody knows
  const theirs = new Map();                            // the lines there that are no entry -> whether the person knows of them
  let looked = null;                                   // what the last look has read
  const proven = new Set();                            // what Word has taken as written in this session: "runs", a citation's text, and "code"
  const partsOf = (plan) => ["runs", "code"].filter((part) => plan.citations.some((w) => w[part]));
  let took = "";                                       // how long the parts of the last update took, for Details
  const history = [];                                  // the last ones that wrote something, in short: does Word get slower?
  let slow = { times: 0, ms: 0 };                      // how many updates nobody asked for took long, and how long the last one of them
  const known = new Set();                             // the text markers in a list that the person knows of
  const untold = [];                                   // the markers taken out that nobody was told of yet: something failed after that
  let cleared = 0;                                     // the same for unfinished citations, [?], that were taken out

  // ---------------------------------------------------------------- reading
  // `what`: {typed: with its text markers, headings: with its headings}.
  async function open(what = {}) {
    const d = await doc.readDocument(what);
    d.prefs = parsePrefs(d.properties);
    return d;
  }

  // The document without its citations: enough to put a text marker in, and quick in a long document.
  async function openSettings() {
    const d = { ...(await doc.readSettings()), citations: [], lists: [], other: {} };
    d.prefs = parsePrefs(d.properties);
    return d;
  }

  // Changes Florilegium's part of the document; what is undefined or empty goes.
  async function keep(d, changes) {
    const extras = { ...d.extras, ...changes };
    for (const [key, v] of Object.entries(extras)) {
      if (v === undefined || v === "" || (v && typeof v === "object" && !Object.keys(v).length)) delete extras[key];
    }
    if (JSON.stringify(extras) === JSON.stringify(d.extras)) return;
    await doc.writeSettings({ extras });
    const changed = (extras.instant || "") !== (d.extras.instant || "");
    d.extras = extras;
    if (changed) onInstant(extras.instant || "");
  }
  const isOff = (d) => d.extras.instant === "off";
  const isText = (d) => isOff(d) && Boolean(d.extras.before);
  // "Number as you go": a click writes one citation (alone.js), and all others and the list wait for Update.
  const waits = (d) => isOff(d) && !d.extras.before;

  // The document's style: {id, title} (its ID in Florilegium), or null when it has none yet.
  async function styleNow() {
    const { properties, extras } = await doc.readSettings();
    const prefs = parsePrefs(properties);
    const address = (prefs && prefs.style && prefs.style.id) || "";
    if (!address) return null;
    const kept = extras.style && extras.style.address === address ? extras.style : null;
    const name = styleName(address) || address;
    return kept ? { id: kept.name, title: kept.title } : { id: name, title: name };
  }

  // Where Florilegium must not write: Word for the web (document.js says why), and documents Zotero keeps in a way that
  // isn't known here.
  function refuse(d) {
    doc.mustWrite();
    if (d.prefs && d.prefs.problem) {
      throw new Error(d.prefs.problem === "newer"
        ? "This document's settings come from a newer Zotero than Florilegium knows. Nothing was changed."
        : "This document's Zotero settings are from an old Zotero, or damaged. In Word's Zotero tab click Refresh once, then " +
          "come back. Nothing was changed.");
    }
    if (d.prefs && d.prefs.prefs.fieldType === "Bookmark") {
      throw new Error("This document keeps its Zotero citations as bookmarks, which Florilegium can't change. In Word's " +
        "Zotero tab, open Document Preferences and store the citations as fields instead. Nothing was changed.");
    }
  }

  // ---------------------------------------------------------------- styles
  async function fetchStyle(name, address = null) {
    const s = await library.style(base, name);
    const own = unescapeXml((/<id>([^<]*)<\/id>/.exec(s.xml) || [])[1] || "").trim();
    return { address: address || (s.parent || !own ? styleAddress(s.id) : own), name: s.id, title: s.title, xml: s.xml,
      default_locale: s.default_locale || "" };
  }

  async function fetchLocale(style, wanted) {
    const lang = style.default_locale || wanted || US;
    if (lang === US) return null;
    const { xml } = await library.locale(base, lang);
    return { lang, xml };
  }

  // The language chosen for the document, whose style is `style`. Nature and others have one of their own (British English). That
  // isn't a choice for the next style: Zotero doesn't write it down, but Florilegium's converter and 0.6.3 did. So the settings
  // don't count when they name the style's own; what was chosen before is in Florilegium's part then.
  function languageOf(d, style) {
    const inSettings = d.prefs && d.prefs.style.locale;
    if (inSettings && inSettings !== style.default_locale) return inSettings;
    const { style: kept, locale, language } = d.extras;
    return language || (kept && !kept.default_locale && locale && locale.lang) || US;
  }

  // The document's style: the one it carries, if it is still the one its settings name, else from Florilegium.
  async function styleOf(d) {
    const address = d.prefs ? d.prefs.style.id : "";
    const kept = d.extras.style;
    if (kept && kept.xml && (!address || kept.address === address)) {
      const language = languageOf(d, kept);
      const locale = d.extras.locale || null;
      // Zotero may have set another one since. American English is here; for any other, Florilegium has to run.
      const other = !kept.default_locale && language !== (locale ? locale.lang : US) && (base || language === US);
      return { style: kept, locale: other ? await fetchLocale(kept, language) : locale, language };
    }
    const name = styleName(address);
    if (address && !name) {
      throw new Error("This document's style isn't in Zotero's collection, and the document doesn't carry it. Choose one " +
        "with Style on the Florilegium tab.");
    }
    if (!address && d.citations.length) {
      throw new Error("This document has citations but doesn't say in which style. Choose one with Style on the Florilegium tab.");
    }
    if (!base) {
      throw new Error(address
        ? `This document's style (${name}) isn't stored in it yet. Start Florilegium, then try again: from then on the ` +
          "document keeps its style."
        : "This document has no citation style yet. Start Florilegium, then try again.");
    }
    let style;
    try {
      style = await fetchStyle(name || (await library.styles(base)).default, address || null);
    } catch (err) {
      if (!address) throw err;
      throw new Error(`This document's style (${name}) isn't installed in Florilegium. Click Styles in Florilegium to add it, or ` +
        "choose another one with Style on the Florilegium tab.");
    }
    const language = languageOf(d, style);
    return { style, locale: await fetchLocale(style, language), language };
  }

  async function formatterFor({ style, locale }) {
    const key = [style.address, style.xml.length, locale ? locale.lang : ""].join("|");
    if (!formatters.has(key)) {
      const locales = { [US]: await usEnglish() };
      if (locale) locales[locale.lang] = locale.xml;
      const lang = locale && !style.default_locale ? locale.lang : null;
      formatters.set(key, oneTime(makeDocumentFormatter({ id: style.address, xml: style.xml }, { locales, lang })));
    }
    return formatters.get(key);
  }

  // Zotero's settings and Florilegium's part, if they aren't in the document yet as they should be; returns the settings.
  // `restyle`: the person chose a style; `listStyle`: the reference list gets its layout next; `reread`: see planRefresh.
  async function saveSettings(d, { style, locale, language }, formatter, { restyle = false, listStyle = false, reread = false, listed = [] } = {}) {
    const old = d.prefs || newPrefs();
    // Zotero has to read the whole document again then (zotero.js says why).
    const laidOut = old.style.bibliographyStyleHasBeenSet;
    const forget = reread || old.style.id !== style.address || old.style.locale !== language || (listStyle && !laidOut);
    const prefs = { ...old, sessionID: forget ? randomId() : old.sessionID, prefs: { ...old.prefs, fieldType: "Field" }, style: {
      id: style.address,
      locale: language,
      hasBibliography: formatter.hasList,
      bibliographyStyleHasBeenSet: laidOut && !restyle && !listStyle,
    } };
    // Where Zotero puts its next citation: 0 in the text, 1 in a footnote, 2 in an endnote.
    if (Boolean(Number(prefs.prefs.noteType)) !== formatter.notes) prefs.prefs.noteType = formatter.notes ? 1 : 0;
    const properties = prefsProperties(prefs);
    const { style: _style, locale: _locale, language: _language, ...rest } = d.extras;
    const extras = { style, locale, ...(style.default_locale ? { language } : {}), ...rest, ...(listed.length ? { listed } : {}) };
    const text = (list) => list.map((p) => `${p.key}=${p.value}`).sort().join("\n");
    const changes = {};
    if (text(properties) !== text(d.properties)) changes.properties = properties;
    if (JSON.stringify(extras) !== JSON.stringify(d.extras)) changes.extras = extras;
    if (Object.keys(changes).length) await doc.writeSettings(changes);
    return prefs;
  }

  // ---------------------------------------------------------------- references
  async function fetchItems(ids) {
    const items = {};
    const retracted = [];
    const missing = [];
    for (let i = 0; i < ids.length; i += 100) {
      const r = await library.items(base, ids.slice(i, i + 100));
      r.items.forEach((it) => { items[it.id] = itemForDocument(it); });
      retracted.push(...(r.retracted || []));
      missing.push(...(r.missing || []));
    }
    return { items, missing, retractedIds: retracted, retracted: retracted.map((id) => (items[id] || {}).title || id) };
  }

  // ---------------------------------------------------------------- Refresh
  // For an error of an update that had written the list by then: what it says of the words (`typed`, see typedOver) and text markers that aren't there any longer. The next update can't
  // know what stood there.
  async function alsoGone(err, typed, markers) {
    let texts = [];
    try { texts = (await doc.readDocument({})).lists.map((l) => l.text); } catch { /* then all of them */ }
    const gone = typed.filter((x) => !texts.some((text) => isStill(x, text)));
    gone.forEach((x) => { if (x.isOwn) theirs.set(nameOf(x.line), true); });
    return Object.assign(err, { also: [...takenOut(gone), stoodInList(markers.filter((m) => !texts.some((text) => text.includes(m))))].filter(Boolean).join(" ") });
  }
  // `restyle`: the person chose another style; `before`: the formatter of the old one, if it is known. If not, nobody can tell what was typed into the list.
  // `meanwhile`: the person goes on writing (document.js). `cites` in what it returns: what the document cites then (instant.js).
  async function run(d, chosen, { answers, leaveBroken, restyle = false, before = null, meanwhile = false, keepLists = false, thorough = false, inList = [] }) {
    took = "nothing written";
    const formatter = await formatterFor(chosen);
    let known = { items: {}, retracted: [] };
    if (base) {
      try { known = await fetchItems(idsToFetch(d.citations, d.lists, d.extras.listed)); } catch { /* go by what the document carries */ }
    }
    const listed = (d.extras.listed || []).map((k) => ({ uris: k.uris, itemData: known.items[florilegiumId(k.uris)] || k.itemData }));
    onProgress("Working out the citations…");
    const plan = planRefresh({ citations: d.citations, lists: d.lists, formatter, library: known.items, answers, listed, ours,
      byHand: thorough || restyle ? "tell" : "keep", before, isOther: restyle && !before, wrote, last: inLists, theirs, hasNumbers });
    // A text marker in the list is named by itself (told).
    const isMore = ({ words }) => { const rest = inList.reduce((text, m) => text.replace(m, ""), words); return rest === words || /[\p{L}\p{N}]/u.test(rest); };
    const [typedOver, stays] = [plan.typedOver, plan.stays].map((all) => all.filter((x) => isMore({ words: x.line, ...x })));
    const waits = keepLists && plan.lists.length > 0;
    if (waits) plan.lists = [];
    const report = {
      total: d.citations.length, references: plan.references, inNotes: d.citations.filter((c) => c.story !== "text").length,
      onlyListed: plan.onlyListed, lists: d.lists.length, other: d.other, style: chosen.style, shared: Boolean(styleName(chosen.style.address)),
      questions: plan.questions, kept: plan.kept, broken: plan.broken, listProblems: plan.listProblems,
      unprinted: plan.unprinted, unlisted: plan.unlisted, twins: plan.twins, texts: waits ? d.lists.map((l) => l.text) : plan.texts, typedOver: waits ? [] : typedOver, stays: waits || meanwhile ? [] : stays.filter((x) => x.isUnsure).map((x) => x.line),
      retracted: known.retracted, written: 0, listsWritten: 0, odd: [], stopped: false,
    };
    const codes = new Map(plan.citations.map((w) => [w.index, w.code]));
    report.cites = waits ? null : citesOf(d.citations.map((c, i) => codes.get(i) || c.raw));       // null: it isn't done, so look again
    if (plan.broken.length && !leaveBroken) return { ...report, cites: citesOf(d.citations.map((c) => c.raw)), stopped: true };
    // Behind a name in a sentence: raised numbers have no space in front, others need one, and that is the person's text.
    const behindNames = !restyle ? [] : plan.citations.filter((w) => w.runs && raised(w.runs) !== raised(w.before) &&
      w.data.citationItems.every((it) => it["suppress-author"]));
    // The list's indents and spacing: with its first text, and with every choice of a style. In between they are the person's to
    // change. The settings say that they are set only once they are, so what stopped halfway is done with the list's next text.
    const filled = Boolean(plan.layout && plan.layout.entries.length) && d.lists.length > plan.listProblems.length;
    const listStyle = filled && (restyle ||
      (!(d.prefs && d.prefs.style.bibliographyStyleHasBeenSet) && plan.lists.some((l) => l.runs)));
    const prefs = await saveSettings(d, chosen, formatter, { restyle, listStyle, reread: plan.reread, listed: [...listed, ...plan.uncopied] });
    ours.learn(plan.citations);
    const noteLists = written.plan(d.lists.map((l) => l.text), plan.lists.filter((l) => l.runs), { whole: listStyle, thorough, restyle });
    // Before it is written: where the person types then, this stops, and the next Update has to know what is theirs.
    if (!waits) {
      plan.entries.forEach((e) => {
        const was = wrote.get(nameOf(e.text));
        const isBoth = Boolean(was) && (was.isBoth || NUMBER.test(was.text) !== NUMBER.test(e.text));      // two styles that differ in the numbers only
        if (e.paper || !was) wrote.set(nameOf(e.text), { ...e, isBoth });
        if (e.paper) inLists.add(e.paper);
      });
      [...plan.stays, ...plan.typedOver.filter((x) => x.isOwn)].forEach(({ line, isUnsure }) => theirs.set(nameOf(line), theirs.get(nameOf(line)) || !isUnsure));
    }
    const { laidOut, inFront, ...done } = await doc.applyPlan(d, plan, { onProgress, listStyle, meanwhile, isAsked: thorough || restyle, trial: partsOf(plan).some((part) => !proven.has(part)),
      lookInFront: behindNames.map((w) => w.index) }).catch(async (err) => {
      if (err.ways) noteLists({ odd: [err], ways: err.ways });        // maybe nobody typed there, and Word can't do it this way
      if (err.isListBegun && hasNumbers !== plan.hasNumbers) hasNumbers = null;
      throw err.isListBegun ? await alsoGone(err, report.typedOver, inList) : err;
    });
    noteLists(done);
    if (!waits) inLists = new Set(plan.entries.flatMap((e) => (e.paper ? [e.paper] : [])));
    if (!waits) ({ hasNumbers } = plan);
    [...report.stays, ...report.typedOver.map((x) => x.line)].forEach((line) => { if (theirs.has(nameOf(line))) theirs.set(nameOf(line), true); });
    if (done.odd.length) proven.clear(); else partsOf(plan).forEach((part) => proven.add(part));
    const { citations, lists, layout, trips } = done.took;
    const each = citations >= SLOW && trips.length > 1 ? ` (${trips.join(" + ")})` : "";      // does Word get slower on the way?
    took = `writing ${some(done.written, "citation")} ${citations} ms${each}, the list ${lists} ms${done.ways.map(wayOf).join("")}${layout ? `, its layout ${layout} ms` : ""}`;
    report.spaces = behindNames.filter((w) => {
      const before = inFront.get(w.index);
      return before === null || (raised(w.runs) ? /\S\s+$/ : /[^\s([{\u2013\u2014-]$/).test(before);
    }).length;
    if (laidOut) {
      prefs.style.bibliographyStyleHasBeenSet = true;
      try { await doc.writeSettings({ properties: prefsProperties(prefs) }); } catch (err) { throw await alsoGone(err, report.typedOver, inList); }
    }
    return { ...report, ...done };
  }

  // `answers`: Map of a question's name -> "keep" or "replace"; `leaveBroken`: go on although some citations can't be read;
  // `typed`: text markers become citations too.
  // `meanwhile`: right after `look`, while the person writes, so what that has read still counts, unless Florilegium was slow to answer.
  // Whatever is written looks again whether anything has changed. `thorough`: the person asked for it, so a list this session hasn't
  // written yet is written as a whole: only then do the italics of an entry follow that has the same letters as before.
  async function refresh({ answers = new Map(), leaveBroken = false, typed = true, meanwhile = false, thorough = false, after = false, since = 0 } = {}) {
    const start = Date.now();
    let d = (meanwhile && looked && start - looked.at < FRESH && looked.d) || await open({ typed });
    looked = null;
    refuse(d);
    // What an Undo of Cite left goes, before the text markers: one may stand in it. Not while the person goes on writing: maybe in there.
    let kept = [];
    if (typed && !meanwhile && d.unfinished) {
      const done = await doc.clearUnfinished();
      kept = done.kept;
      cleared += done.gone;
      if (done.gone) d = await open({ typed });
    }
    const unfinished = () => { const gone = meanwhile ? 0 : cleared; cleared -= gone; return { gone, kept }; };
    const isRead = Date.now();
    const markers = await readTyped(d, meanwhile);
    const work = markers.ready.length + markers.undone.length > 0;
    // Nothing to do without citations, unless the list has papers of its own.
    const isEmpty = () => !d.citations.length && !(d.lists.length && (d.extras.listed || []).length);
    // Once no text marker is left, the document needs nothing more for the way back.
    const settle = async (done) => {
      const { before, addresses: noted } = d.extras;
      if (!typed || markers.problem || markers.left.length || !(done || before || noted)) return;
      await keep(d, { addresses: undefined, before: undefined, ...(before ? { instant: before === AT_EACH_CLICK ? "" : before } : {}) });
    };
    const nothing = (done) => ({ total: 0, lists: d.lists.length, other: d.other, cites: "", unfinished: unfinished(), markers: told(done, markers, meanwhile, d.lists.map((l) => l.text)) });
    if (isEmpty() && !work) {
      await settle(0);
      return nothing(0);
    }
    const chosen = await styleOf(d);
    // With a citation that can't be read nothing is written, so no marker gets a number either.
    if (work && !leaveBroken && await isStuck(d)) {
      const wait = markers.ready.map(({ index }) => ({ text: d.markers[index].text, why: "it waits for the citation that can't be read" }));
      return { ...(await run(d, chosen, { answers, leaveBroken })), unfinished: unfinished(), markers: told(0, { ...markers, left: [...markers.left, ...wait] }, meanwhile, d.lists.map((l) => l.text)) };
    }
    const done = work ? await convertTyped(d, markers, chosen, meanwhile) : 0;
    const isTurned = Date.now();
    await settle(done);
    if (work) d = await open();
    if (isEmpty()) return nothing(done);
    const keepLists = meanwhile && markers.inList.length > 0;            // or a marker typed there would be gone without a word
    const report = await run(d, chosen, { answers, leaveBroken, meanwhile, keepLists, thorough, inList: markers.inList });
    const all = Date.now() - start;
    took = `reading ${isRead - start} ms, text markers ${isTurned - isRead} ms, ${took}, all of it ${all} ms`;
    if (done || report.written || report.listsWritten) {
      history.push(`${new Date(start).toTimeString().slice(0, 5)} ${done} + ${report.written || 0} in ${(all / 1000).toFixed(1)} s`);
      if (history.length > 10) history.shift();
    }
    // A slow one counts if nobody asked for it with Update. The first one after Word has started always takes longer, so it needs two.
    // The person waits from the click on: putting the citation in and reading the document again count too.
    const isLong = report.total >= LONG && !report.stopped;
    const waited = Date.now() - (since || start);
    if (isLong && (meanwhile || after) && waited >= SLOW) slow = { times: slow.times + 1, ms: waited };
    const asks = isLong && !meanwhile && slow.times > 1 && d.extras.instant !== "off" && !d.extras.staysSlow && !report.questions.length;
    return { ...report, unfinished: unfinished(), markers: told(done, markers, meanwhile, report.texts), ...(asks ? { isSlow: { ms: slow.ms, isOn: d.extras.instant === "on" } } : {}) };
  }
  // The papers of citations that don't carry them, as those of an old Zotero, if Florilegium knows them: by ID.
  async function notCarried(d) {
    if (!base || !unreadable(readReferences(d.citations).cites).length) return {};
    try { return (await fetchItems(idsToFetch(d.citations))).items; } catch { return {}; }     // as in `run`
  }
  const isStuck = async (d) => unreadable(readReferences(d.citations).cites, await notCarried(d)).length > 0;
  // After a change to one citation or the list. Text markers wait for Update while Instant Formatting is off.
  // `since`: when the person clicked.
  const refreshAfter = async (d, since) => ({ ...(await refresh({ typed: !isOff(d), after: true, since })), edited: true });
  // The same after a change to what the list shows, which may have to wait for Update itself.
  const listAfter = async (d, since) => (waits(d) ? { listWaits: true } : refreshAfter(d, since));

  // ---------------------------------------------------------------- citations typed as text
  // {ready: [{index, marker}], left: [{text, why}], undone: [{index, text}], items}: those whose papers Florilegium has, the others,
  // and those an Undo that stopped halfway has brought back beside their citation. `problem`: Word didn't search for them; the
  // citations are refreshed all the same.
  // No marker goes without a word: it becomes a citation, stays as text, or is named as `undone`.
  // `texts`: what the lists say now. A marker that is still in one is named once (`stays`), any other as gone (`inList`).
  function told(done, { left, inList, problem = "" }, meanwhile, texts) {
    const still = inList.filter((text) => texts.some((all) => all.includes(text)));
    const stays = meanwhile ? [] : still.filter((text) => !known.has(text));
    stays.forEach((text) => known.add(text));
    return { done, left, undone: untold.splice(0), inList: inList.filter((text) => !still.includes(text)), ...(stays.length ? { stays } : {}), ...(problem ? { problem } : {}) };
  }
  // `meanwhile`: what an Undo has brought back stays as it is. `known`: Florilegium's data of these papers, if it has been asked already.
  async function readTyped({ markers: seen = [], strays = [], markerProblem: problem }, meanwhile = false, known = null) {
    const left = strays.filter((s) => !s.inList);
    const inList = [...seen, ...strays].filter((m) => m.inList).map((m) => m.text);
    const isBack = seen.map((m) => meanwhile && (m.back || m.isHalfway || m.twin === "undone"));
    const undone = seen.flatMap((m, index) => (m.twin === "undone" && !isBack[index] ? [{ index, text: m.text }] : []));
    const markers = seen.map((m, i) => (isBack[i] || m.isHalfway || m.holds || m.inList || m.isTracked ? null : readMarker(m.text)));
    markers.forEach((m, i) => {
      if (seen[i].inList) return;
      if (isBack[i]) left.push({ text: seen[i].text, why: "Undo has brought it back" });
      else if (seen[i].isHalfway) left.push({ text: seen[i].text, why: "it stands in an unfinished citation, [?]" });
      // Its citation would take the place of the other one too.
      else if (seen[i].holds) left.push({ text: seen[i].text, why: HOLDS });
      else if (seen[i].isTracked) left.push({ text: seen[i].text, why: "it has tracked changes. Accept or reject them first, then update again" });
      else if (!m) left.push({ text: seen[i].text, why: "a paper in it has no ID" });
    });
    let items = {};
    if (known) items = known; else if (markers.some(Boolean) && base) ({ items } = await fetchItems([...new Set(markers.flatMap((m) => (m ? m.papers.map((x) => x.id) : [])))]));
    const ready = [];
    markers.forEach((marker, index) => {
      if (!marker || seen[index].twin === "undone") return;
      if (seen[index].twin) { left.push({ text: seen[index].text, why: "the same citation stands right behind it. Delete one of the two" }); return; }
      const unknown = marker.papers.filter((x) => !items[x.id]);
      if (!base) left.push({ text: seen[index].text, why: "Florilegium isn't running", offline: true });
      else if (unknown.length) left.push({ text: seen[index].text, why: `not in your library: ${unknown.map((x) => x.id).join(", ")}` });
      else ready.push({ index, marker });
    });
    return { ready, left, undone, inList, items, problem };
  }

  // The document with text markers as citations: {jobs: [{index, data}], one for each of `ready`, whole: all citations then, one of these with
  // its place in `jobs` as `k`, inText: the markers that stay because the style puts citations in footnotes}.
  function withTyped(d, { ready, items }, formatter) {
    const seen = d.markers || [];
    Object.assign(addresses, d.extras.addresses);
    const [inText, can] = [true, false].map((is) => ready.filter(({ index }) => (formatter.notes && seen[index].story === "text") === is));
    const jobs = can.map(({ index, marker }) => ({ index, data: fromMarker(marker, items, d.citations, addresses) }));
    const whole = d.citations.slice();
    jobs.forEach(({ index, data }, k) => {
      const { story, noteIndex, before } = seen[index];
      whole.splice(before + k, 0, { raw: citationCode(data), text: data.properties.plainCitation, story, noteIndex, k });
    });
    return { jobs, whole, inText };
  }

  async function convertTyped(d, markers, chosen, meanwhile) {
    const formatter = await formatterFor(chosen);
    const { left, undone, items } = markers;
    const seen = d.markers;
    const { jobs, whole, inText } = withTyped(d, markers, formatter);
    left.push(...inText.map(({ index }) => ({ text: seen[index].text, why: "this style puts citations in footnotes" })));
    // How they will look with all the others. The rest of the document follows with the refresh.
    if (jobs.length) planRefresh({ citations: whole, lists: d.lists, formatter, library: items, listed: d.extras.listed }).citations.forEach((w) => {
      const { k } = whole[w.index];
      if (k !== undefined && w.runs) Object.assign(jobs[k], { data: w.data, runs: w.runs });
    });
    const { refused, changed } = await doc.replaceMarkers(seen, jobs, undone.map((m) => m.index), { onProgress, meanwhile });
    left.push(...refused.map((index) => ({ text: seen[index].text, why: "Word can't put a citation there. Right behind an equation it needs " +
      "a space in between" })), ...changed.map((index) => ({ text: seen[index].text, why: "it changed meanwhile. Click Update again", again: true })));
    untold.push(...undone.map((m) => m.text));
    return jobs.length - refused.length - changed.length;
  }

  // ---------------------------------------------------------------- citations made into text, for heavy editing, and Update makes them back
  // `one`: only the citation at the cursor.
  async function unformat({ one = false } = {}) {
    doc.mustUnlink();
    const at = one ? await doc.citationAtCursor() : null;
    if (one && !at) throw new Error("Click in a citation in the text first.");
    const d = await open({ typed: true });
    refuse(d);
    let only = null;
    if (one) {
      const same = d.citations.flatMap((c, i) => (c.raw === at.raw ? [i] : []));
      if (same.length !== 1) {
        throw new Error("This citation was copied, and the copies are still linked. Click Update first, then try again.");
      }
      [only] = same;
    }
    if (!d.citations.length) return { unformatted: { done: 0, left: [] } };
    // As text it would be there twice, and be two citations afterwards.
    const twin = d.markers.find((m) => m.twin && (only === null || m.before === only));
    if (twin) {
      throw new Error(`A text marker stands right in front of a citation that says the same, perhaps after an Undo: ${twin.text.slice(0, 80)}. ` +
        "Click Update first, or delete one of the two. Nothing was changed.");
    }
    if (!base) throw new Error("Start Florilegium first. It has to know the papers, or the text can't become citations again.");
    const { items } = await fetchItems(idsToFetch(d.citations));
    const { jobs, left, addresses } = planMarkers(d.citations, new Set(Object.keys(items)), only);
    // First what the way back needs. Instant Formatting would make them citations again right away, so it waits for Update. "Number as you go"
    // does that anyway, and one citation as text is no reason to cite in text from now on.
    const turnsOff = !isText(d) && !(one && waits(d)) && jobs.length > 0;
    if (jobs.length) {
      onProgress(`Turning ${some(jobs.length, "citation")} into text…`);
      const { addresses: had, instant, before } = d.extras;
      await keep(d, { addresses: { ...had, ...addresses }, ...(turnsOff ? { instant: "off", before: instant || AT_EACH_CLICK } : {}) });
      try { await doc.writeMarkers(d, jobs, { onProgress }); } catch (err) {
        if (err.nothingChanged) await keep(d, { addresses: had, instant, before });
        throw err;
      }
    }
    return { unformatted: { done: jobs.length, left, one, turnsOff, citesText: isText(d), emptyList: d.lists.length > 0 && jobs.length === d.citations.length } };
  }

  // ---------------------------------------------------------------- the other buttons
  const AT_CURSOR = { "no-author": { "suppress-author": true }, "no-year": { "author-only": false } };

  // `how`: "" as the style has it, "sentence" for Kim et al. (2020), "no-author", "no-year", or "list" for a paper that is only
  // in the reference list.
  async function insert(ids, how = "") {
    const since = Date.now();
    let d = await openSettings();
    refuse(d);
    let asText = isText(d) && how !== "list";
    if (!asText) d = await open();
    refuse(d);
    // An Undo of "into text" has brought the citations back, but not the setting.
    if (asText) {
      const all = await open({ typed: true });
      if (all.citations.length && !all.markers.length && !all.markerProblem) {
        await keep(all, { before: undefined, instant: all.extras.before === AT_EACH_CLICK ? "" : all.extras.before });
        d = all;
        asText = false;
      }
    }
    const { items, missing, retracted } = await fetchItems(ids);
    if (missing.length) throw new Error("Florilegium couldn't find some of these references.");
    if (how === "list") return listOnly(d, ids.map((id) => items[id]), since);
    if (asText && how !== "sentence") {
      const text = markerFor(ids.map((id) => ({ id, itemData: items[id], ...AT_CURSOR[how] })));
      await doc.insertPieces([{ text }]);
      return { quiet: true };
    }
    const chosen = await styleOf(d);
    const formatter = await formatterFor(chosen);
    if (formatter.notes && !(await doc.whereIsCursor()).note) {
      throw new Error("This style puts citations in footnotes. In Word choose References > Insert Footnote, click in the new " +
        "footnote, then Cite.");
    }
    let pieces;
    if (how === "sentence") {
      pieces = sentenceOf(ids.map((id) => citationOf([items[id]], d.citations)), { citations: d.citations, lists: d.lists, formatter,
        library: items, listed: d.extras.listed, and: formatter.and });
      if (pieces[0].text !== undefined) pieces[0].isWord = true;
      if (asText) {
        const text = pieces.map((p) => (p.text !== undefined ? p.text
          : markerFor(p.data.citationItems.map(({ id, itemData }) => ({ id, itemData, "suppress-author": true }))))).join("");
        await doc.insertPieces([{ text, isWord: pieces[0].isWord }]);
        return { quiet: true };
      }
    } else {
      const data = citationOf(ids.map((id) => items[id]), d.citations);
      if (how === "no-author") data.citationItems.forEach((it) => { it["suppress-author"] = true; });
      if (how === "no-year") leaveOutYear(data);
      pieces = [{ data }];
    }
    if (waits(d)) {
      const citations = d.citations.slice();
      const known = { ...await notCarried(d), ...items };
      for (const p of pieces.filter((x) => x.data)) {
        p.runs = writeAlone(p.data, { citations, lists: d.lists, formatter, library: known, listed: d.extras.listed });
        citations.push({ raw: citationCode(p.data), text: p.runs ? plainText(p.runs) : "[?]", noteIndex: 0 });      // the next one counts on from it
      }
    }
    await doc.insertPieces(pieces);
    await saveSettings(d, chosen, formatter);
    return waits(d) ? { quiet: true, retracted, unprinted: pieces.filter((p) => p.runs === null).map(() => "[?]") } : refreshAfter(d, since);
  }

  async function listOnly(d, papers, since) {
    if (!d.lists.length) {
      throw new Error("This document has no reference list yet. Click in an empty line where it should start and choose More > Insert Reference List, " +
        "then try again.");
    }
    const only = onlyInList(d.lists[0].raw, addToList([], papers, d.citations), d.citations);
    const isCited = (p) => !only.some((x) => x.id === p.id);
    const { code, back } = backInList(d.lists[0].raw, papers.filter(isCited), d.citations);
    const cited = papers.filter((p) => isCited(p) && !back.includes(p));
    await keep(d, { listed: addToList(d.extras.listed, papers.filter((p) => !isCited(p)), d.citations) });
    if (code) await doc.replaceListCode(d.lists[0], code);
    const isBehind = waits(d) && (code || (await waitingIn(d) || { list: true }).list);               // the list lacks something yet
    return { ...(waits(d) && !isBehind ? { quiet: true } : cited.length === papers.length && waits(d) ? { quiet: true } : await listAfter(d, since)),
      alreadyCited: cited.map((p) => p.title || p.id), later: Boolean(isBehind) };
  }

  async function changeStyle(name) {
    const d = await open();
    refuse(d);
    const style = await fetchStyle(name);
    let old = null;
    try { if (d.extras.style || (d.prefs && d.prefs.style.id)) old = await styleOf(d); } catch { /* its old style isn't known */ }
    const language = old ? old.language : languageOf(d, {});
    const chosen = { style, locale: await fetchLocale(style, language), language };
    const { notes } = await formatterFor(chosen);
    let before = null;
    try { if (old) before = await formatterFor(old); } catch { /* its old style can't be read */ }
    if (d.citations.length) {
      if ((before || { notes }).notes !== notes || (notes && d.citations.some((c) => c.story === "text"))) {
        throw new Error(`"${style.title}" puts citations ${notes ? "in footnotes" : "in the text"}, and this document has ` +
          `them ${notes ? "in the text" : "in footnotes"}. Florilegium can't move them yet; Zotero can (Document Preferences). ` +
          "Nothing was changed.");
      }
    }
    return run(d, chosen, { answers: new Map(), leaveBroken: false, restyle: true, before });
  }

  async function addList() {
    const d = await open();
    refuse(d);
    const chosen = await styleOf(d);
    const formatter = await formatterFor(chosen);
    if (!formatter.hasList) throw new Error(`"${chosen.style.title}" has no reference list.`);
    await doc.insertList();
    await saveSettings(d, chosen, formatter);
    return refresh({ typed: !isOff(d) });
  }

  async function openCitation() {
    const at = await doc.citationAtCursor();
    if (!at) throw new Error("Click in a citation in the text first, then Edit Citation.");
    return editModel(at.raw, at.text);
  }

  // The citation that was `raw`, or null: by its ID, and with the same papers.
  function sameCitation(citations, raw) {
    const known = ({ data }) => data && JSON.stringify([data.citationID, data.citationItems.map((it) => it.uris)]);
    const same = citations.filter((c) => known(parseCitation(c.raw)) === known(parseCitation(raw)));
    return same.length === 1 ? { raw: same[0].raw, text: same[0].text } : null;
  }

  async function saveCitation(model) {
    const since = Date.now();
    const d = await openSettings();
    refuse(d);
    if (waits(d)) return saveAlone(model);
    try { await doc.replaceCode(model, applyEdit(model)); } catch (err) {
      const now = err.isGone ? sameCitation((await open()).citations, model.raw) : null;
      if (!now) throw err;                             // else it got another number while the window was open
      await doc.replaceCode(now, applyEdit({ ...model, ...now }));
    }
    return refreshAfter(d, since);
  }

  // The same while the others wait for Update: this citation gets its text too, and nothing else is written.
  async function saveAlone(model) {
    const d = await open();
    let cite;
    try { cite = doc.toEdit(d.citations, model); } catch (err) {
      const now = err.isGone ? sameCitation(d.citations, model.raw) : null;
      if (!now) throw err;
      cite = doc.toEdit(d.citations, now);
    }
    const index = d.citations.indexOf(cite);
    const { data } = parseCitation(applyEdit({ ...model, raw: cite.raw, text: cite.text }));
    const chosen = await styleOf(d);
    const formatter = await formatterFor(chosen);
    const library = await notCarried(d);
    const runs = writeAlone(data, { citations: d.citations, at: index, lists: d.lists, formatter, library, listed: d.extras.listed });
    const was = parseCitation(cite.raw).data;
    const code = citationCode(data);
    const before = isHalfDone(cite) ? [] : notedRuns(was.properties, cite.text);
    const plan = { lists: [], citations: [{ index, code, data, was: was.citationID, isAsked: Boolean(model.byHand),
      ...(runs ? { runs, text: plainText(runs), before } : { text: cite.text }) }] };
    ours.learn(plan.citations);
    const { odd } = await doc.applyPlan(d, plan, { onProgress, trial: partsOf(plan).some((part) => !proven.has(part)) });
    doc.isEdited(cite.raw, code);
    const isLacking = !runs && unreadable(readReferences([{ raw: code }]).cites, library).length > 0;
    return { quiet: true, odd, lacking: isLacking ? [cite] : [], unprinted: runs || isLacking ? [] : [cite] };
  }

  // What Edit Citation opens: {view: "edit", model}, or {view: "listed", papers} with the cursor in the reference list.
  async function openAtCursor() {
    const at = await doc.atCursor();
    if (!at || at.kind !== "bibliography") return { view: "edit", model: await openCitation() };
    const d = await open();
    const papers = onlyInList(at.raw, d.extras.listed, d.citations);
    const ids = papers.filter((p) => !p.itemData && p.id).map((p) => p.id);
    let items = {};
    if (ids.length && base) try { ({ items } = await fetchItems(ids)); } catch { /* shown without its title */ }
    return { view: "listed", papers: papers.map(({ uris, id, itemData }) => ({ uris, ...inWords(itemData || items[id]) })) };
  }

  // Takes papers out of the reference list that are only there. `gone`: their addresses, as openAtCursor gave them.
  async function takeFromTheList(gone) {
    const since = Date.now();
    const d = await open();
    refuse(d);
    if (!d.lists.length) throw new Error("The reference list isn't there anymore.");
    const { code, listed } = takeFromList(d.lists[0].raw, d.extras.listed, gone);
    await keep(d, { listed });
    if (code) await doc.replaceListCode(d.lists[0], code);
    return listAfter(d, since);
  }

  // ---------------------------------------------------------------- Instant Formatting (instant.js)
  const instantNow = async () => (await doc.readSettings()).extras.instant || "";
  const isTextNow = async () => isText(await doc.readSettings());
  // "text": as while citations are text, and Update goes back to what it was before. Returns whether "Number as you go" ends with it: then
  // nothing says anymore that numbers and the list wait, so an update has to follow.
  async function setInstant(value) {
    const d = await openSettings();
    refuse(d);
    const isBehind = waits(d) && value !== "off" && value !== "text";
    await keep(d, value === "text" ? { instant: "off", before: d.extras.before || d.extras.instant || AT_EACH_CLICK } : { instant: value, before: undefined });
    return isBehind;
  }
  // Citing may stay slow in this document: nobody asks about it again.
  const staySlow = async () => { const d = await openSettings(); refuse(d); await keep(d, { staysSlow: true }); };
  const look = async () => {
    const d = await open({ typed: true });
    if (d.markerProblem) throw new Error(d.markerProblem);
    looked = { d, at: Date.now() };
    return signatureOf(d);
  };

  // ---------------------------------------------------------------- the citations panel (overview.js)
  // `again`: ask Florilegium about its papers also if they are the same as the last time. Word for the web makes an Undo step of every look at
  // a text marker (each `expandTo`, office-js 5715), so there they aren't listed.
  let asked = { ids: "", known: null };
  async function overview({ again = false } = {}) {
    const start = Date.now();
    const d = await open({ typed: doc.support().write, headings: true });
    const ids = [...new Set([...idsToFetch(d.citations, d.lists, d.extras.listed), ...markedIds(d.markers)])];
    if (!base) asked = { ids: "", known: null };
    else if (again || !asked.known || asked.ids !== ids.join()) {
      try {
        const { items, retractedIds } = await fetchItems(ids);
        asked = { ids: ids.join(), known: { items, retracted: retractedIds } };
      } catch { asked = { ids: "", known: null }; }
    }
    return { ...overviewOf(d, asked.known, ours), waiting: waits(d) ? await waitingIn(d) : null, took: Date.now() - start };
  }
  // What an Update would write now: {citations: how many, with the text markers that become some, list}, or null if that can't be told.
  async function waitingIn(d) {
    try {
      const formatter = await formatterFor(await styleOf(d));
      const { items = {} } = asked.known || {};
      const { whole } = withTyped(d, await readTyped(d, false, items), formatter);
      const { citations, lists } = planRefresh({ citations: whole, lists: d.lists, formatter, library: items, listed: d.extras.listed, ours });
      return { citations: citations.filter((w) => w.runs).length, list: lists.some((l) => l.runs) };
    } catch { return null; }
  }

  return { overview, connect: (address) => { base = address; }, times: () => took, earlier: () => history.join(", "), open, styleNow, refresh, insert, unformat, changeStyle, addList,
    openCitation, openAtCursor, saveCitation, takeFromTheList, instantNow, isTextNow, setInstant, staySlow, look };
}

// The conversion is in the app: it makes a copy, and reads what EndNote keeps beside its codes, which Word doesn't show here.
export const endnoteLine = (n) => `${some(n, "EndNote citation")} left alone. To change ${n === 1 ? "it" : "them"} into ` +
  "Florilegium's, close this document and choose Library > Convert a Word document… in Florilegium. It makes a copy.";

// What an update took out of the reference list, in sentences: [{line, words, isOwn, isInRow}] (typedOver in plan.js). First what is most likely theirs.
function takenOut(all) {
  const [own, typed] = [all.filter((x) => x.isOwn && !x.isInRow).concat(all.filter((x) => x.isOwn && x.isInRow)), all.filter((x) => !x.isOwn)];
  const more = (n) => (n > 3 ? ` and ${n - 3} more` : "");
  return [
    typed.length && `Somebody had typed into ${some(typed.length, "entry", "entries")} of the reference list. Florilegium has written ${typed.length === 1 ? "it" : "them"} anew, without ` +
      `${typed.slice(0, 3).map(({ line, words }) => `"${words.slice(0, 80)}" in "${line.replace(/\s+/g, " ").slice(0, 40)}\u2026"`).join(", ")}${more(typed.length)}. ` +
      "Undo in Word brings that back. To change an entry for good, change the reference in Florilegium.",
    own.length && `${some(own.length, "line")} in the reference list fitted none of its entries, so Florilegium has taken ${own.length === 1 ? "it" : "them"} out: ` +
      `${own.slice(0, 3).map(({ words }) => `"${words.slice(0, 80)}"`).join(", ")}${more(own.length)}. Undo in Word brings that back. A paper that isn't cited goes into the list with Cite and ` +
      "\"Only in the reference list\".",
  ].filter(Boolean);
}

const quote = (list) => list.slice(0, 3).map((x) => `"${String(x.text || x).slice(0, 80)}"`).join(", ") + (list.length > 3 ? ` and ${list.length - 3} more` : "");
const stoodInList = (markers) => markers.length && `${some(markers.length, "text marker")} stood in the reference list, which Florilegium writes anew: ${quote(markers)}. ` +
  `Put ${markers.length === 1 ? "it" : "them"} in the text instead.`;

// ------------------------------------------------------------------ what happened, in words: [{text, kind}]
export function describe(r) {
  const out = [];
  const isOfSaving = { isOfSaving: true };
  const saved = () => {
    if (r.saved === undefined) return;
    if (r.saveError) say(`Word didn't save the document (${r.saveError}). Save it yourself.`, "problem", isOfSaving);
    else if (r.stopped) say("The document wasn't saved.", "problem", isOfSaving);
    else if (r.saved) say("The document is saved.", "ok", isOfSaving);
    else if (r.isNew) say("The document isn't saved yet: it has no name. Click Update and Save again, and Word asks for one.", "problem", isOfSaving);
    else say("Word says that the document isn't saved yet, or that something in it has changed since. Click Update and Save again, or use Word's own Save.", "problem", isOfSaving);
  };
  const say = (text, kind = "", more = {}) => out.push({ text, kind, ...more });
  const already = () => {
    if (!r.alreadyCited || !r.alreadyCited.length) return;
    say(`Cited in the text already, so ${r.alreadyCited.length === 1 ? "it is" : "they are"} in the reference list${r.later ? " after the next Update" : ""}: ` +
      `${quote(r.alreadyCited)}.`, "problem");
  };
  const wrong = () => {
    if (!r.odd || !r.odd.length) return;
    say(`Word shows something else than Florilegium wrote in ${some(r.odd.length, "place")}: ${quote(r.odd)}. Undo in Word ` +
      "takes it back.", "problem");
  };
  const unprinted = () => {
    if (r.unlisted && r.unlisted.length) {
      say(`The style has nothing to print in the reference list for ${quote(r.unlisted)}. Add title and authors in Florilegium, then click Update.`, "problem");
    }
    if (!r.unprinted || !r.unprinted.length) return;
    say(`The style prints nothing for ${quote(r.unprinted)}, so its text stays.`, "problem");
  };
  const lacking = () => {
    if (!r.lacking || !r.lacking.length) return;
    say(`${quote(r.lacking)} keeps its text for now: it doesn't carry its reference, and Florilegium is closed or doesn't have the paper.`, "problem");
  };
  const retractions = () => { if (r.retracted && r.retracted.length) say(`Retracted: ${quote(r.retracted)}.`, "problem"); };
  if (r.quiet || r.listWaits) {
    if (r.listWaits) say("The reference list follows with the next Update.", "ok");
    [already, wrong, lacking, unprinted, retractions].forEach((f) => f());
    return out;
  }
  if (r.unformatted) {
    const { done, left, one, citesText, emptyList } = r.unformatted;
    if (done) {
      say(`${one ? "The citation is" : `${some(done, "citation")} ${done === 1 ? "is" : "are"}`} plain text now: [[flor: …]]. You can ` +
        "move, copy and edit the text around it. Update makes citations of it again.", "ok");
      if (citesText) say("Until then, Cite puts in such text too.");
    } else if (!left.length) say("No citations in this document yet.");
    if (emptyList) say("Don't click Refresh on the Zotero tab meanwhile: Zotero 11 removes the reference list of a document without citations.");
    for (const c of left.slice(0, 5)) say(`"${c.text.slice(0, 80)}" stays a citation: ${c.why}.`, "problem");
    if (left.length > 5) say(`${left.length - 5} more stay citations.`, "problem");
    return out;
  }
  const other = r.other || {};
  const { done = 0, left = [], undone = [], inList = [], stays = [], problem = "" } = r.markers || {};
  if (problem) say(`Word couldn't look for text markers ([[flor: …]]) this time, so they stay as text. Try again. (${problem})`, "problem");
  if (done) say(`Turned ${some(done, "text marker")} into ${done === 1 ? "a citation" : "citations"}.`, "ok");
  if (undone.length) {
    say(`Undo had brought back ${some(undone.length, "text marker")} beside ${undone.length === 1 ? "its citation" : "their citations"}. ` +
      `The ${undone.length === 1 ? "citation stays, the marker is" : "citations stay, the markers are"} gone: ${quote(undone)}.`, "problem");
  }
  if (inList.length) say(stoodInList(inList), "problem");
  if (stays.length) {
    const [is, it] = stays.length === 1 ? ["stands", "it"] : ["stand", "them"];
    say(`${some(stays.length, "text marker")} ${is} in the reference list, where Florilegium makes no citations: ${quote(stays)}. Put ${it} in the text instead.`, "problem");
  }
  const { gone = 0, kept: halfDone = [] } = r.unfinished || {};
  if (gone) say(`Took out ${some(gone, "unfinished citation")}, [?]. If a paper is missing there, cite it again. If it is the reference list, insert it again.`, "problem");
  if (halfDone.length) {
    say(`Left as ${halfDone.length === 1 ? "it is: an unfinished citation, [?]," : "they are: unfinished citations, [?],"} with something of yours in it: ${quote(halfDone)}. ` +
      "Cut out what you want to keep, paste it beside it, and click Update again.", "problem");
  }
  for (const m of left.slice(0, 5)) say(`Left as text, ${m.why}: ${m.text.slice(0, 80)}`, "problem");
  if (left.length > 5) say(`Left as text: ${left.length - 5} more markers.`, "problem");
  if (!r.total && r.onlyListed) {
    say(`No citations in the text, and ${some(r.onlyListed, "paper")} only in the reference list.`, "ok");
  } else if (!r.total) {
    say(r.lists ? "No citations yet. The reference list fills in with your first one." : "No citations in this document yet.");
  } else if (r.stopped) {
    say(`Nothing ${gone ? "else " : ""}was changed: ${some(r.broken.length, "citation")} can't be read, so the numbers could come out wrong. ` +
      `${r.broken.slice(0, 3).map((b) => `"${b.text}": ${b.why}.`).join(" ")} Zotero may be able to repair it, or cite it ` +
      "again.", "problem");
    saved();
    return out;
  } else {
    const changed = r.written || r.listsWritten || r.edited || done || undone.length ? "" : " Everything was already up to date.";
    say(`${some(r.total, "citation")} of ${some(r.references, "reference")}` +
      `${r.inNotes ? `, ${r.inNotes} in footnotes or endnotes` : ""}${r.onlyListed ? `, and ${r.onlyListed} only in the reference list` : ""}` +
      `.${changed}`, "ok");
  }
  already();
  wrong();
  takenOut(r.typedOver || []).forEach((text) => say(text, "problem"));
  if (r.stays && r.stays.length) {
    const [is, it] = r.stays.length === 1 ? ["fits", "it"] : ["fit", "them"];
    say(`${some(r.stays.length, "line")} in the reference list ${is} none of its entries: ${quote(r.stays)}. Florilegium has left ${it} there, in case you typed ${it}. ` +
      `Update takes ${it} out.`, "problem");
  }
  if (r.unstyled) {
    say("The reference list is written, but Word didn't take the style of its paragraphs. If it looks wrong, select it and " +
      `choose a style in Word. (${r.unstyled})`);
  }
  if (r.spaces) {
    say(`Check the space in front of ${some(r.spaces, "citation")} behind a name, as in "Kim et al. (2020)": a raised number has none there, ` +
      "and the text in front of a citation is yours, so it stayed as it was.", "problem");
  }
  if (r.broken && r.broken.length) say(`Left alone, can't be read: ${quote(r.broken)}.`, "problem");
  if (r.questions && r.questions.length) {
    say(`${some(r.questions.length, "citation was", "citations were")} changed by hand and left alone. Choose below what ` +
      `to do with ${r.questions.length === 1 ? "it" : "them"}.`, "problem");
  }
  if (r.kept && r.kept.length) {
    say(`${some(r.kept.length, "citation keeps", "citations keep")} your own text: ${quote(r.kept)}.`);
  }
  unprinted();
  for (const l of r.listProblems || []) say(`The reference list was left as it is: ${l.why}.`, "problem");
  if (r.twins && r.twins.length) {
    say(`Listed twice, cited from two libraries: ${quote(r.twins)}. To join them, replace one of the citations.`, "problem");
  }
  retractions();
  if (r.style && !r.shared) {
    say("This style isn't in Zotero's collection: a coauthor needs its .csl file in Zotero to refresh this document.");
  }
  if (other.endnote) say(endnoteLine(other.endnote));
  if (other.temp) say(`${some(other.temp, "unfinished Zotero citation")} left alone.`);
  saved();
  return out;
}

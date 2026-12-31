// What the pane's buttons do, step by step: read the document, get what is missing from Florilegium, plan, write, and
// say what happened. The document, Florilegium and the style files come in from outside, so it can be tested.

import {
  itemForDocument, newPrefs, parsePrefs, prefsProperties, randomId, styleAddress, styleName, unescapeXml,
} from "./zotero.js?v=0.6.5";
import { makeDocumentFormatter } from "./cite.js?v=0.6.5";
import { applyEdit, citationOf, editModel, idsToFetch, planRefresh } from "./plan.js?v=0.6.5";
import { parseMarker } from "./typed.js?v=0.6.5";

const US = "en-US";
const some = (n, one, many = one + "s") => `${n} ${n === 1 ? one : many}`;

// `doc`: document.js; `library`: shared/library.js; `usEnglish()`: the en-US locale's XML; `onProgress(text)`.
export function createSession({ doc, library, usEnglish, onProgress = () => {} }) {
  let base = null;                                     // Florilegium's address while it is connected
  const formatters = new Map();

  // ---------------------------------------------------------------- reading
  async function open() {
    const d = await doc.readDocument();
    d.prefs = parsePrefs(d.properties);
    return d;
  }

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
      throw new Error("This document's style isn't in Zotero's collection, and the document doesn't carry it. Choose a style " +
        "under This document.");
    }
    if (!address && d.citations.length) {
      throw new Error("This document has citations but doesn't say in which style. Choose one under This document.");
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
      throw new Error(`This document's style (${name}) isn't installed in Florilegium. Add it there under More styles…, or ` +
        "choose another style here.");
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
      formatters.set(key, makeDocumentFormatter({ id: style.address, xml: style.xml }, { locales, lang }));
    }
    return formatters.get(key);
  }

  // Zotero's settings and Florilegium's part, if they aren't in the document yet as they should be; returns the settings.
  // `restyle`: the person chose a style; `listStyle`: the reference list gets its layout next; `reread`: see planRefresh.
  async function saveSettings(d, { style, locale, language }, formatter, { restyle = false, listStyle = false, reread = false } = {}) {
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
    const extras = style.default_locale ? { style, locale, language } : { style, locale };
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
    return { items, missing, retracted: retracted.map((id) => (items[id] || {}).title || id) };
  }

  // ---------------------------------------------------------------- Refresh
  async function run(d, chosen, { answers, leaveBroken, restyle = false }) {
    const formatter = await formatterFor(chosen);
    let known = { items: {}, retracted: [] };
    if (base) {
      try { known = await fetchItems(idsToFetch(d.citations, d.lists)); } catch { /* go by what the document carries */ }
    }
    onProgress("Working out the citations…");
    const plan = planRefresh({ citations: d.citations, lists: d.lists, formatter, library: known.items, answers });
    const report = {
      total: d.citations.length, references: plan.references, inNotes: d.citations.filter((c) => c.story !== "text").length,
      lists: d.lists.length, other: d.other, style: chosen.style, shared: Boolean(styleName(chosen.style.address)),
      questions: plan.questions, kept: plan.kept, broken: plan.broken, listProblems: plan.listProblems,
      unprinted: plan.unprinted, twins: plan.twins, retracted: known.retracted, written: 0, listsWritten: 0, odd: [], stopped: false,
    };
    if (plan.broken.length && !leaveBroken) return { ...report, stopped: true };
    // The list's indents and spacing: with its first text, and with every choice of a style. In between they are the person's to
    // change. The settings say that they are set only once they are, so what stopped halfway is done with the list's next text.
    const filled = Boolean(plan.layout && plan.layout.entries.length) && d.lists.length > plan.listProblems.length;
    const listStyle = filled && (restyle ||
      (!(d.prefs && d.prefs.style.bibliographyStyleHasBeenSet) && plan.lists.some((l) => l.runs)));
    const prefs = await saveSettings(d, chosen, formatter, { restyle, listStyle, reread: plan.reread });
    const { laidOut, ...done } = await doc.applyPlan(d, plan, { onProgress, listStyle });
    if (laidOut) {
      prefs.style.bibliographyStyleHasBeenSet = true;
      await doc.writeSettings({ properties: prefsProperties(prefs) });
    }
    return { ...report, ...done };
  }

  // `answers`: Map of a question's name -> "keep" or "replace"; `leaveBroken`: go on although some citations can't be read.
  async function refresh({ answers = new Map(), leaveBroken = false } = {}) {
    let d = await open();
    refuse(d);
    const markers = await readTyped();
    if (!d.citations.length && !markers.ready.length) {
      return { total: 0, lists: d.lists.length, other: d.other, markers: told(0, markers) };
    }
    const chosen = await styleOf(d);
    const done = markers.ready.length ? await convertTyped(d, markers, chosen) : 0;
    if (done) d = await open();
    if (!d.citations.length) return { total: 0, lists: d.lists.length, other: d.other, markers: told(done, markers) };
    return { ...(await run(d, chosen, { answers, leaveBroken })), markers: told(done, markers) };
  }

  // ---------------------------------------------------------------- citations typed as text
  // {seen, ready: [{index, papers}], left: [{text, why}], items}: those whose papers Florilegium has, and the others.
  // `problem`: Word didn't search for them; the citations are refreshed all the same.
  const told = (done, { left, problem = "" }) => ({ done, left, ...(problem ? { problem } : {}) });
  async function readTyped() {
    let seen;
    try { seen = await doc.readMarkers(); } catch (err) { return { seen: [], ready: [], left: [], items: {}, problem: doc.wordError(err) }; }
    const left = [];
    const papers = seen.map((m) => (m.why ? null : parseMarker(m.text)));
    papers.forEach((p, i) => { if (!p) left.push({ text: seen[i].text, why: seen[i].why || "a paper in it has no ID" }); });
    let items = {};
    if (papers.some(Boolean) && base) ({ items } = await fetchItems([...new Set(papers.flatMap((p) => (p || []).map((x) => x.id)))]));
    const ready = [];
    papers.forEach((p, index) => {
      if (!p) return;
      const unknown = p.filter((x) => !items[x.id]);
      if (!base) left.push({ text: seen[index].text, why: "Florilegium isn't running" });
      else if (unknown.length) left.push({ text: seen[index].text, why: `not in your library: ${unknown.map((x) => x.id).join(", ")}` });
      else ready.push({ index, papers: p });
    });
    return { seen, ready, left, items };
  }

  async function convertTyped(d, { seen, ready, left, items }, chosen) {
    const { notes } = await formatterFor(chosen);
    const jobs = [];
    for (const { index, papers } of ready) {
      if (notes && seen[index].story === "text") {
        left.push({ text: seen[index].text, why: "this style puts citations in footnotes" });
        continue;
      }
      const data = citationOf(papers.map((p) => items[p.id]), d.citations);
      data.citationItems.forEach((it, k) => { const { id, ...how } = papers[k]; Object.assign(it, how); });
      jobs.push({ index, data });
    }
    if (jobs.length) {
      onProgress(`Turning ${some(jobs.length, "text marker")} into ${jobs.length === 1 ? "a citation" : "citations"}…`);
      await doc.replaceMarkers(seen, jobs);
    }
    return jobs.length;
  }

  // ---------------------------------------------------------------- the other buttons
  async function insert(ids) {
    const d = await open();
    refuse(d);
    const { items, missing } = await fetchItems(ids);
    if (missing.length) throw new Error("Florilegium couldn't find some of these references.");
    const chosen = await styleOf(d);
    const formatter = await formatterFor(chosen);
    if (formatter.notes && !(await doc.whereIsCursor()).note) {
      throw new Error("This style puts citations in footnotes. In Word choose References > Insert Footnote, click in the new " +
        "footnote, then Insert Citation.");
    }
    await doc.insertCitation(citationOf(ids.map((id) => items[id]), d.citations));
    await saveSettings(d, chosen, formatter);
    return { ...(await refresh()), edited: true };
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
    if (d.citations.length) {
      let before = notes;
      try { if (old) before = (await formatterFor(old)).notes; } catch { /* its old style can't be read */ }
      if (before !== notes || (notes && d.citations.some((c) => c.story === "text"))) {
        throw new Error(`"${style.title}" puts citations ${notes ? "in footnotes" : "in the text"}, and this document has ` +
          `them ${notes ? "in the text" : "in footnotes"}. Florilegium can't move them yet; Zotero can (Document Preferences). ` +
          "Nothing was changed.");
      }
    }
    return run(d, chosen, { answers: new Map(), leaveBroken: false, restyle: true });
  }

  async function addList() {
    const d = await open();
    refuse(d);
    const chosen = await styleOf(d);
    const formatter = await formatterFor(chosen);
    if (!formatter.hasList) throw new Error(`"${chosen.style.title}" has no reference list.`);
    await doc.insertList();
    await saveSettings(d, chosen, formatter);
    return refresh();
  }

  async function openCitation() {
    const at = await doc.citationAtCursor();
    if (!at) throw new Error("Click in a citation in the text first, then Edit Citation.");
    return editModel(at.raw, at.text);
  }

  async function saveCitation(model) {
    refuse(await open());
    await doc.replaceCode(model, applyEdit(model));
    return { ...(await refresh()), edited: true };
  }

  return { connect: (address) => { base = address; }, open, styleNow, refresh, insert, changeStyle, addList,
    openCitation, saveCitation };
}

// The conversion is in the app: it makes a copy, and reads what EndNote keeps beside its codes, which Word doesn't show here.
export const endnoteLine = (n) => `${some(n, "EndNote citation")} left alone. To change ${n === 1 ? "it" : "them"} into ` +
  "Florilegium's, close this document and choose Library > Convert a Word document… in Florilegium. It makes a copy.";

// ------------------------------------------------------------------ what happened, in words: [{text, kind}]
export function describe(r) {
  const out = [];
  const say = (text, kind = "") => out.push({ text, kind });
  const quote = (list) => list.slice(0, 3).map((x) => `"${String(x.text || x).slice(0, 80)}"`).join(", ") +
    (list.length > 3 ? ` and ${list.length - 3} more` : "");
  const other = r.other || {};
  const { done = 0, left = [], problem = "" } = r.markers || {};
  if (problem) say(`Word couldn't look for text markers ([[flor: …]]) this time. (${problem})`);
  if (done) say(`Turned ${some(done, "text marker")} into ${done === 1 ? "a citation" : "citations"}.`, "ok");
  for (const m of left.slice(0, 5)) say(`Left as text, ${m.why}: ${m.text.slice(0, 80)}`, "problem");
  if (left.length > 5) say(`Left as text: ${left.length - 5} more markers.`, "problem");
  if (!r.total) {
    say(r.lists ? "No citations yet. The reference list fills in with your first one." : "No citations in this document yet.");
  } else if (r.stopped) {
    say(`Nothing was changed: ${some(r.broken.length, "citation")} can't be read, so the numbers could come out wrong. ` +
      `${r.broken.slice(0, 3).map((b) => `"${b.text}": ${b.why}.`).join(" ")} Zotero may be able to repair it, or cite it ` +
      "again.", "problem");
    return out;
  } else {
    const changed = r.written || r.listsWritten || r.edited ? "" : " Everything was already up to date.";
    say(`${some(r.total, "citation")} of ${some(r.references, "reference")}` +
      `${r.inNotes ? `, ${r.inNotes} in footnotes or endnotes` : ""}.${changed}`, "ok");
  }
  if (r.odd && r.odd.length) {
    say(`Word shows something else than Florilegium wrote in ${some(r.odd.length, "place")}: ${quote(r.odd)}. Undo in Word ` +
      "takes it back.", "problem");
  }
  if (r.unstyled) {
    say("The reference list is written, but Word didn't take the style of its paragraphs. If it looks wrong, select it and " +
      `choose a style in Word. (${r.unstyled})`);
  }
  if (r.broken && r.broken.length) say(`Left alone, can't be read: ${quote(r.broken)}.`, "problem");
  if (r.questions && r.questions.length) {
    say(`${some(r.questions.length, "citation was", "citations were")} changed by hand and left alone. Choose below what ` +
      `to do with ${r.questions.length === 1 ? "it" : "them"}.`, "problem");
  }
  if (r.kept && r.kept.length) {
    say(`${some(r.kept.length, "citation keeps", "citations keep")} your own text: ${quote(r.kept)}.`);
  }
  if (r.unprinted && r.unprinted.length) {
    say(`The style prints nothing for ${quote(r.unprinted)}, so its text stays.`, "problem");
  }
  for (const l of r.listProblems || []) say(`The reference list was left as it is: ${l.why}.`, "problem");
  if (r.twins && r.twins.length) {
    say(`Listed twice, cited from two libraries: ${quote(r.twins)}. To join them, replace one of the citations.`, "problem");
  }
  if (r.retracted && r.retracted.length) say(`Retracted: ${quote(r.retracted)}.`, "problem");
  if (r.style && !r.shared) {
    say("This style isn't in Zotero's collection: a coauthor needs its .csl file in Zotero to refresh this document.");
  }
  if (other.endnote) say(endnoteLine(other.endnote));
  if (other.temp) say(`${some(other.temp, "unfinished Zotero citation")} left alone.`);
  return out;
}

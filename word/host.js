// The add-in's own page in Word since 0.6.0. The tab's buttons start here, the work is done here (session.js), and what the person has
// to see comes in a small window (shared/window.js). The page itself is out of sight, unless the person opens the citations panel
// (panel.js), which is drawn in it.
import { forget, howLate, later } from "../shared/clock.js?v=0.8.0";
import { findFlorilegium } from "../shared/connection.js?v=0.8.0";
import { createWindows } from "../shared/dialog.js?v=0.8.0";
import { createHost, goToFlorilegium, openPage } from "../shared/host.js?v=0.8.0";
import { library } from "../shared/library.js?v=0.8.0";
import { connectRibbon } from "../shared/ribbon.js?v=0.8.0";
import { ADDIN_VERSION } from "../shared/version.js?v=0.8.0";
import * as doc from "./document.js?v=0.8.0";
import { createInstant } from "./instant.js?v=0.8.0";
import { createPanel } from "./panel.js?v=0.8.0";
import { LOCATORS, editModel } from "./plan.js?v=0.8.0";
import { createSession, describe } from "./session.js?v=0.8.0";
import { florilegiumId, parseCitation } from "./zotero.js?v=0.8.0";

/* global Office */

const README = "https://github.com/brandonbtm29/Florilegium-Office#readme";
const answers = new Map();                             // what the person decided about citations changed by hand
let connection = { base: null, status: null, tried: [] };
let localeText = null;
let lastError = "";

async function usEnglish() {
  if (!localeText) {
    const r = await fetch(new URL("../vendor/locales-en-US.xml?v=0.8.0", import.meta.url));
    if (!r.ok) throw new Error(`Couldn't load the add-in's language file (HTTP ${r.status}).`);
    localeText = await r.text();
  }
  return localeText;
}
const session = createSession({ doc, library, usEnglish, onProgress: (text) => host.tell(text), onInstant: (value) => { follow(value); } });

// Florilegium may have started or stopped since the last click, so every button looks again (some milliseconds).
async function connect() {
  const r = await findFlorilegium();
  connection = { base: r.found && r.status.api ? r.base : null, status: r.status, tried: r.tried };
  session.connect(connection.base);
  return connection;
}
const advice = () => {
  const { platform } = Office.context.diagnostics || {};
  return "Start Florilegium on this computer. " + (platform === "Mac" ? "Word for Mac connects securely: in Florilegium, open Settings " +
    "and click PowerPoint for Mac › Trust… once; that counts for Word too. " : "") + "Citations already in the document still update without it.";
};

// Word's own errors are single words; where one came from is worth more to whoever looks for the cause. `also`: what else has to be said, such as words that were taken out
// of the list by then.
const messageOf = (err) => (err && err.also ? `${ofError(err).replace(/[^.!?]$/, "$&.")} ${err.also}` : ofError(err));
function ofError(err) {
  if (!err || !err.debugInfo) return (err && err.message) || String(err);
  lastError = `${doc.wordError(err)}: ${err.message}`;
  return `Word stopped with an error (${doc.wordError(err)}). Click Update to see whether everything is in ` +
    "place; Undo in Word takes the last changes back.";
}
function told(r) {
  const { unformatted } = r;
  const always = unformatted ? !unformatted.one || unformatted.turnsOff
    : r.spaces > 0 || Boolean(r.listWaits) || (!r.quiet && !r.total && !r.onlyListed);
  const offer = r.isSlow && !isOffered ? offerFor(r.isSlow) : null;
  const lines = describe(r);
  if (offer) return { lines: lines.filter((l) => l.kind === "problem"), questions: [], stopped: false, always: true, offer, onOffered: () => { isOffered = true; } };
  return { lines, questions: r.questions || [], stopped: Boolean(r.stopped), always };
}
// In a long document each Cite, or each update while the person writes, can take many seconds. After the second slow one the window that says it is still
// working, or the next one of a click, asks whether to number as you go from now on: once while the document is open, and nothing changes by itself.
let isOffered = false;
function offerFor({ ms, isOn }) {
  return { title: "Citing takes long in this document",
    text: `Florilegium last worked for ${Math.round(ms / 1000)} seconds on all the citations and the reference list. With "Number as you go", Cite only puts in the new ` +
      `citation. Click Update when you want the numbers, or the letters of a year, in order and the new papers in the list${isOn ? "; text markers you type wait for it too" : ""}. ` +
      "You can change this in More > Settings.",
    choices: [{ value: "never", text: "Don't ask again" }, { value: "", text: "Not now" }, { value: "off", text: "Number as you go", isMain: true }] };
}
const takeOffer = (value) => (value === "off" ? alone(() => changeInstant(value), () => null)
  : async () => { if (value === "never") await session.staySlow(); return null; });

// ------------------------------------------------------------------ Instant Formatting (instant.js)
const CHOICES = [
  { value: "on", text: "While you write", about: "Text markers you type and citations you move or delete are updated a moment after you stop typing. " +
    "Nothing is asked then; a citation you changed by hand waits for Update. After you open the document it begins with your first click " +
    "on the Florilegium tab." },
  { value: "", text: "At each click", about: "Every citation you insert or edit updates the whole document. After typing, moving or deleting, click " +
    "Update." },
  { value: "off", text: "Number as you go", about: "The quickest in a long document. Cite puts in the new citation with the next free number, or the " +
    "number its paper has already, and changes nothing else. Update puts the numbers in order and writes the reference list." },
];
const AS_TEXT = { value: "text", text: "As text until you click Update", about: "Your citations are text now, [[flor: …]], so Cite puts in such text too. Update " +
  "makes citations of it, and goes back to the setting you had." };
const instant = createInstant({ look: () => session.look(), peek: doc.peek, later, forget,
  update: async () => { await connect(); await startOnlyByClick(); return session.refresh({ meanwhile: true }); } });
let unwatch = null;
let watchProblem = "";
// Watches the document while Instant Formatting is on or the citations panel is open. The add-in starts with the first click on the tab
// (startOnlyByClick says why).
async function follow(value) {
  instant.set(value === "on").catch(() => {});
  await watch();
}
async function watch() {
  const on = instant.isOn() || Boolean(panel && panel.isOpen);
  try {
    if (on && !unwatch) unwatch = doc.watch((paragraphs) => { instant.touched(paragraphs); if (panel) panel.changed(); });
    else if (!on && unwatch) { const was = unwatch; unwatch = null; await (await was)(); }     // taken away once
    if (on) await unwatch;
    watchProblem = "";
  } catch (err) { unwatch = null; watchProblem = doc.wordError(err); }
}
// A document of an older version still starts it, and Word tells whoever hasn't the add-in that it is missing. So whatever changes the
// document takes that out.
async function startOnlyByClick() {
  try { await doc.startOnlyByClick(); } catch (err) { watchProblem = `Office starts the add-in with the document: ${doc.wordError(err)}`; }
}
async function changeInstant(value) {
  const isBehind = await session.setInstant(value);
  let done = null;
  try {
    if (isBehind) { await connect(); done = { ...await refresh(), isSlow: null }; }          // they have just chosen
  } finally { await follow(value); }                   // onInstant follows a change too; this one is waited for
  if (value === "on" && !unwatch) {
    throw new Error(`Word doesn't say when the text changes (${watchProblem}). What you type or move waits for Update.`);
  }
  return done;
}
// What a button does to the document: never at the same time as an update of Instant Formatting, which reads from the session's own
// result what the document cites then. `say`: what of it goes on to the window. `saves`: a job of Update and Save, and so is what the person
// chooses in its window.
let thenSave = false;
const alone = (job, say = told, saves = false) => async () => {
  thenSave = saves;
  try { return say(await instant.during(async () => { const done = await job(); await startOnlyByClick(); return done; })); } finally { if (panel) panel.reread(); }
};
const setInstant = (value) => alone(() => changeInstant(value), (r) => (r ? { ...asked(r), always: false } : null));

const FORMS = [
  { value: "", text: "The style's way: (Kim et al., 2020) or a number" },
  { value: "sentence", text: "In a sentence: Kim et al. (2020)" },
  { value: "no-author", text: "Without the author: (2020)" },
  { value: "no-year", text: "Without the year: (Kim et al.)" },
  { value: "list", text: "Only in the reference list" },
];
const citeData = () => ({ app: "Word", title: "Cite", base: connection.base, hint: advice(), forms: FORMS,
  where: "The citation goes where the cursor is in the text. Arrow keys choose a paper, Enter inserts it." });

async function preferences() {
  await connect();
  const { host: app = "?", platform = "?", version = "?" } = Office.context.diagnostics || {};
  const can = doc.support();
  const { status, base, tried } = connection;
  let value = "";
  let isText = false;
  try { [value, isText] = [await session.instantNow(), await session.isTextNow()]; } catch { /* an old Word: there is nothing to choose */ }
  const watched = doc.howWatched();
  return {
    title: "Florilegium Settings",
    instant: { value: isText ? AS_TEXT.value : value, can: can.write, choices: isText ? [...CHOICES, AS_TEXT] : CHOICES },
    connected: Boolean(base),
    status: base ? `Connected to Florilegium ${status.version || ""}.` : "Florilegium isn't running on this computer, or it can't be reached.",
    advice: base ? "" : advice(),
    details: [`Add-in: ${ADDIN_VERSION}`, `Office: ${app} | ${platform} | ${version}`, `Page: ${location.origin}`,
      `Citations: read ${can.read ? "yes" : "no"}, write ${can.write ? "yes" : "no"}${can.why ? ` (${can.why})` : ""}`,
      ...tried.map((t) => `${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`), ...(lastError ? [`Word's last error: ${lastError}`] : []),
      ...(panel && panel.times() ? [`Citations panel: ${panel.times()}`] : []),
      ...(keyboard ? [`The panel had the keyboard when it opened or the last window closed: ${keyboard}`] : []),
      ...(watched && instant.isOn() ? [`Updating while you write watches ${watched}`, `Updating while you write: ${[instant.times(), howLate() && `its clock rang ${howLate()}`]
        .filter(Boolean).join("; ")}`] : []), ...(watchProblem ? [`Watching the text: ${watchProblem}`] : []),
      ...(session.times() ? [`The last update: ${session.times()}`] : []),
      ...(session.earlier() ? [`Updates so far, text markers + citations: ${session.earlier()}`] : []),
      ...(doc.howSaved() ? [`Update and Save, last time: ${doc.howSaved()}`] : []),
      ...(doc.lastLook() ? [`At the cursor, last time: ${doc.lastLook()}`] : [])],
  };
}

// What the person decided counts once: with an Undo afterwards they may want their own words back. Only an update that was stopped leaves it for
// the next one.
async function refresh(options = {}) {
  const done = await session.refresh({ answers, ...options });
  if (!done.stopped) answers.clear();
  return done;
}
const asked = (r) => (r ? { ...told(r), asked: true } : null);
const problemsOf = ({ lines, questions }) => [...lines.filter((l) => l.kind === "problem").map((l) => l.text), ...questions.map((q) => q.name)];
let saidFirst = "";                                    // what was said before Word asks for a name
const WORKING = "Working out the citations…";
const update = (options = {}) => alone(async () => { await connect(); return refresh({ thorough: true, ...options }); }, asked);
const updateAndSave = (options = {}) => alone(async () => {
  let done;
  try {
    await connect();
    done = { ...await refresh({ thorough: true, ...options }), isSlow: null };        // its window is about the saving
    if (done.stopped) return { ...done, saved: false };
    await startOnlyByClick();                          // it may write something too, so saving comes last
    // Word asks for the name of a new document in a window of its own, and may answer before that is closed. Ours must not stand in front of it,
    // so what there is to say comes first, once. What the person chooses there, or the next click, goes on.
    // The window with "Update the others" has named the citations that can't be read.
    const problems = JSON.stringify(problemsOf(told(options.leaveBroken ? { ...done, broken: [] } : done)));
    const isSaid = problems === "[]" || options.isChosen || problems === saidFirst;
    saidFirst = "";
    if (!isSaid && await doc.asksForName()) { saidFirst = problems; return { ...done, saved: false, isNew: true }; }
  } catch (err) { throw new Error(`${messageOf(err)} The document wasn't saved.`); }
  await host.handOver();                               // Word may ask for a name
  try {
    const saved = await doc.save();
    return saved === null ? null : { ...done, saved };
  } catch (err) {
    lastError = doc.wordError(err);
    return { ...done, saved: false, saveError: lastError };
  }
}, asked, true);
const updateAgain = (options) => (thenSave ? updateAndSave(options) : update(options));
const changeStyle = (id) => alone(async () => {
  await connect();
  if (!connection.base) throw new Error("Start Florilegium to choose another style: it has the styles.");
  return session.changeStyle(id);
});
const insert = (ids, how) => alone(async () => { await connect(); return session.insert(ids, how); });
const unformat = (one) => alone(async () => { await connect(); return session.unformat({ one }); }, asked);
const show = (id) => goToFlorilegium({ connection, library, id });

const windows = createWindows({
  address: new URL("../shared/window.html?v=0.8.0", import.meta.url).href,
  calls: {
    connect: async () => { await connect(); return citeData(); },
    insert: (ids, how) => host.runFromWindow(insert(ids, how)),
    saveCitation: (model) => host.runFromWindow(alone(async () => { await connect(); return session.saveCitation(model); })),
    takeFromList: (gone) => host.runFromWindow(alone(async () => { await connect(); return session.takeFromTheList(gone); })),
    setInstant: (value) => host.runFromWindow(async () => ({ ...await setInstant(value)(), keep: true })),       // the window stays open
    takeOffer: (value) => host.runFromWindow(takeOffer(value)),
    changeStyle: (id) => host.runFromWindow(changeStyle(id)),
    answer: (name, choice) => { answers.set(name, choice); return host.runFromWindow(updateAgain({ isChosen: true })); },
    updateRest: () => host.runFromWindow(updateAgain({ leaveBroken: true })),
    showCitation: (name, now) => doc.showCitation({ raw: name.slice(0, name.length - now.length - 1), text: now }),
    showReference: (id) => host.runFromWindow(() => show(id)),
    preferences,
  },
  onClosed: async (heard) => { if (panel && panel.isOpen && !panel.isTouchedSince(Math.max(heard, host.clicked))) await toText(); },
});
const leave = () => doc.leaveCitation().catch(() => {});
let keyboard = "";                                     // what gave it back to the text the last time, for Details
// Word gives the keyboard to the panel when that opens, and when a window closes while it is open. It stays there only if the person did
// something there last, after the click on a button and what they did in the window.
async function toText() {
  try { keyboard = await doc.backToText(() => document.hasFocus()); } catch (err) { keyboard = doc.wordError(err); }
}
const host = createHost({ windows, messageOf });

// "Open Paper": the paper of the citation at the cursor, in Florilegium. Anywhere else, the library.
async function openPaper() {
  await connect();
  let at = null;
  try { at = await doc.citationAtCursor(); } catch { /* in a header, or a text box */ }
  if (!at) return show("");
  const { data, problem } = parseCitation(at.raw);
  if (problem) throw new Error(`This citation can't be read: ${problem}.`);
  const papers = data.citationItems.map((it) => ({ id: florilegiumId(it.uris || []), title: (it.itemData || {}).title || "(no title)" }))
    .filter((p) => p.id);
  if (!papers.length) throw new Error("The papers of this citation aren't from your Florilegium library.");
  if (papers.length === 1) return show(papers[0].id);
  const known = connection.base ? (await library.items(connection.base, papers.map((p) => p.id))).items : [];
  const line = (id) => { const d = known.find((x) => x.id === id); return d ? [((d.author || [])[0] || {}).family, d["container-title"]].filter(Boolean).join(" · ") : ""; };
  await windows.show("pick", { papers: papers.map((p) => ({ ...p, line: line(p.id) })) });
  return { keep: true };
}

// ------------------------------------------------------------------ the citations panel (panel.js)
let panel = null;
let uncursor = null;
let cursorTimer = null;
// The panel marks the citation the cursor is in.
function cursorMoved() {
  forget(cursorTimer);
  cursorTimer = later(async () => { if (panel.isOpen && !host.busy) panel.at(await doc.citationHere()); }, 300);
}
// Office shows or hides the page: the button did it, or the person closed the panel.
async function panelIs(isOpen) {
  if (!isOpen && !panel) return;
  panel = panel || createPanel({
    root: document.getElementById("view"), can: doc.support, later, forget,
    load: async ({ again }) => {
      if (again) await connect();
      const seen = await instant.wait(() => session.overview({ again }));
      if (!unwatch) await watch();                     // Word was busy when the panel opened
      return seen;
    },
    actions: {
      show: async (row) => {
        try { await (row.kind === "marker" ? doc.showMarker({ text: row.marker, index: row.index }) : doc.showCitation(row)); } catch (err) { throw new Error(messageOf(err)); }
      },
      edit: (row, isFresh) => host.open("edit", async () => {
        doc.mustWrite();
        await connect();
        const { raw, text } = isFresh ? row : await instant.wait(() => doc.citationNow(row));
        await leave();
        return { view: "edit", model: editModel(raw, text), locators: LOCATORS };
      }),
      openPaper: (id) => host.run(async () => { await connect(); await show(id); return { keep: true }; }, "", { behind: true }),        // an open window stays
      cite: (id) => host.run(insert([id]), "Inserting the citation…"),
      update: () => host.run(update(), WORKING),
      updateAndSave: () => host.run(updateAndSave(), WORKING, { always: true }),
    },
  });
  if (isOpen === panel.isOpen) return;
  if (isOpen) {
    uncursor = doc.watchCursor(cursorMoved);
    const read = panel.open();
    await watch();
    await read;
  } else {
    panel.close();
    uncursor();
    await watch();
  }
}
let hiddenAtStart = Promise.resolve();
// With our windows closed, and none until it is done (`behind`), however long Word takes: it can't close them afterwards (shared/dialog.js).
async function togglePanel() {
  const { addin } = Office;
  if (!addin || !addin.showAsTaskpane) throw new Error("This Word can't show the citations panel. It needs Microsoft 365 or Word 2021 or later.");
  await host.clear();
  await hiddenAtStart;
  const isOpen = !(panel && panel.isOpen);
  await (isOpen ? addin.showAsTaskpane() : addin.hide());
  panelIs(isOpen).catch((err) => console.error(err));  // it says itself what goes wrong; the button is done
  const { clicks, clicked } = host;
  if (isOpen) later(() => { if (panel && panel.isOpen && document.hasFocus() && host.clicks === clicks && !panel.isTouchedSince(clicked)) toText(); }, 500);
}

const style = (id) => () => host.run(changeStyle(id), "Changing the citation style…");
connectRibbon({
  insertCitation: () => host.open("cite", async () => { doc.mustWrite(); await connect(); return citeData(); }),
  insertSelected: () => host.run(async () => {
    await connect();
    if (!connection.base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
    const picked = await library.selection(connection.base);
    if (!picked.length) throw new Error("Nothing is selected in Florilegium. Select one or more papers in its list, then click here again.");
    return insert(picked.map((r) => r.id))();
  }, "Inserting the citation…"),
  editCitation: () => host.open(({ view }) => view, async () => {
    doc.mustWrite();
    await connect();
    const at = await session.openAtCursor();
    if (at.view === "edit") await leave();
    return { ...at, locators: LOCATORS };
  }),
  openPaper: () => host.run(openPaper),
  styleAcs: style("american-chemical-society"),
  styleApa: style("apa"),
  styleNature: style("nature"),
  styleMore: () => host.open("style", async () => {
    await connect();
    const own = await session.styleNow();
    const { base } = connection;
    const styles = (base ? (await library.styles(base)).styles : []).slice().sort((a, b) => a.title.localeCompare(b.title));
    if (own && !styles.some((s) => s.id === own.id)) styles.unshift({ id: own.id, title: `${own.title} (in this document)` });
    return { base, styles, current: own ? own.id : "", what: "document" };
  }),
  updateCitations: () => host.run(update(), WORKING),
  updateAndSave: () => host.run(updateAndSave(), WORKING, { always: true }),
  insertBibliography: () => host.run(alone(async () => { await connect(); return session.addList(); }), "Writing the reference list…"),
  unformatAll: () => host.run(unformat(false), "Turning citations into text…"),
  unformatOne: () => host.run(unformat(true), "Turning the citation into text…"),
  preferences: () => host.open("preferences", preferences),
  citationsPanel: () => host.run(togglePanel, "", { behind: true }),
  help: () => openPage(README),
  // Buttons of the tab before 0.8.0, for a computer that still has the old manifest.
  ...{
    goToFlorilegium: () => host.run(async () => { await connect(); return show(""); }),
    editReference: () => host.run(openPaper),
    instantOn: () => host.run(setInstant("on")),
    instantClick: () => host.run(setInstant("")),
    instantOff: () => host.run(setInstant("off")),
  },
}, Promise.resolve(), { pane: false });

// Started from Office's list of add-ins, this page opens as a panel. It closes itself: the tab has everything, also the button that
// opens the citations panel.
Office.onReady(async () => {
  const { addin } = Office;
  if (addin && addin.hide) hiddenAtStart = addin.hide().catch(() => {});
  if (addin && addin.onVisibilityModeChanged) {
    hiddenAtStart = hiddenAtStart.then(() => addin.onVisibilityModeChanged(({ visibilityMode }) => panelIs(visibilityMode === "Taskpane"))).catch(() => {});
  }
  try { if (doc.support().write && await session.instantNow() === "on") await follow("on"); } catch (err) { watchProblem = doc.wordError(err); }
});

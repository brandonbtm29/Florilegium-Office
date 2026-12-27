// The add-in's own page in Word since 0.6.0. It stays out of sight: the tab's buttons start here, the work is done here
// (session.js), and what the person has to see comes in a small window (shared/window.js).
import { findFlorilegium } from "../shared/connection.js?v=0.6.2";
import { createWindows } from "../shared/dialog.js?v=0.6.2";
import { createHost, goToFlorilegium } from "../shared/host.js?v=0.6.2";
import { library } from "../shared/library.js?v=0.6.2";
import { connectRibbon } from "../shared/ribbon.js?v=0.6.2";
import { ADDIN_VERSION } from "../shared/version.js?v=0.6.2";
import * as doc from "./document.js?v=0.6.2";
import { LOCATORS } from "./plan.js?v=0.6.2";
import { createSession, describe } from "./session.js?v=0.6.2";
import { florilegiumId, parseCitation } from "./zotero.js?v=0.6.2";

/* global Office */

const README = "https://github.com/brandonbtm29/Florilegium-Office#readme";
const answers = new Map();                             // what the person decided about citations changed by hand
let connection = { base: null, status: null, tried: [] };
let localeText = null;
let lastError = "";

async function usEnglish() {
  if (!localeText) {
    const r = await fetch(new URL("../vendor/locales-en-US.xml?v=0.6.2", import.meta.url));
    if (!r.ok) throw new Error(`Couldn't load the add-in's language file (HTTP ${r.status}).`);
    localeText = await r.text();
  }
  return localeText;
}
const session = createSession({ doc, library, usEnglish, onProgress: (text) => host.tell(text) });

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

// Word's own errors are single words; where one came from is worth more to whoever looks for the cause.
function messageOf(err) {
  if (!err || !err.debugInfo) return (err && err.message) || String(err);
  lastError = `${doc.wordError(err)}: ${err.message}`;
  return `Word stopped with an error (${doc.wordError(err)}). Click Update Citations and Bibliography to see whether everything is in ` +
    "place; Undo in Word takes the last changes back.";
}
const told = (r) => ({ lines: describe(r), questions: r.questions || [], stopped: Boolean(r.stopped), always: !r.total });

const citeData = () => ({ app: "Word", base: connection.base, hint: advice(),
  where: "The citation goes where the cursor is in the text. Arrow keys choose a paper, Enter inserts it." });

async function preferences() {
  await connect();
  const { host: app = "?", platform = "?", version = "?" } = Office.context.diagnostics || {};
  const can = doc.support();
  const { status, base, tried } = connection;
  return {
    connected: Boolean(base),
    status: base ? `Connected to Florilegium ${status.version || ""}.` : "Florilegium isn't running on this computer, or it can't be reached.",
    advice: base ? "" : advice(),
    details: [`Add-in: ${ADDIN_VERSION}`, `Office: ${app} | ${platform} | ${version}`, `Page: ${location.origin}`,
      `Citations: read ${can.read ? "yes" : "no"}, write ${can.write ? "yes" : "no"}${can.why ? ` (${can.why})` : ""}`,
      ...tried.map((t) => `${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`), ...(lastError ? [`Word's last error: ${lastError}`] : []),
      ...(doc.lastLook() ? [`At the cursor, last time: ${doc.lastLook()}`] : [])],
  };
}

const update = (options = {}) => async () => { await connect(); return { ...told(await session.refresh({ answers, ...options })), asked: true }; };
const changeStyle = (id) => async () => {
  await connect();
  if (!connection.base) throw new Error("Start Florilegium to choose another style: it has the styles.");
  return told(await session.changeStyle(id));
};
const show = (id) => goToFlorilegium({ connection, library, id });

const windows = createWindows({
  address: new URL("../shared/window.html", import.meta.url).href,
  calls: {
    connect: async () => { await connect(); return citeData(); },
    insert: (ids) => host.runFromWindow(async () => { await connect(); return told(await session.insert(ids)); }),
    saveCitation: (model) => host.runFromWindow(async () => { await connect(); return told(await session.saveCitation(model)); }),
    changeStyle: (id) => host.runFromWindow(changeStyle(id)),
    answer: (name, choice) => { answers.set(name, choice); return host.runFromWindow(update()); },
    updateRest: () => host.runFromWindow(update({ leaveBroken: true })),
    showCitation: (name, now) => doc.showCitation({ raw: name.slice(0, name.length - now.length - 1), text: now }),
    showReference: (id) => host.runFromWindow(() => show(id)),
    preferences,
  },
});
const host = createHost({ windows, messageOf });

// "Edit Library Reference": the paper of the citation at the cursor, in Florilegium.
async function editReference() {
  await connect();
  const at = await doc.citationAtCursor();
  if (!at) throw new Error("Click in a citation in the text first, then Edit Library Reference.");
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

const style = (id) => () => host.run(changeStyle(id), "Changing the citation style…");
connectRibbon({
  insertCitation: () => host.open("cite", async () => { doc.mustWrite(); await connect(); return citeData(); }),
  insertSelected: () => host.run(async () => {
    await connect();
    if (!connection.base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
    const picked = await library.selection(connection.base);
    if (!picked.length) throw new Error("Nothing is selected in Florilegium. Select one or more papers in its list, then click here again.");
    return told(await session.insert(picked.map((r) => r.id)));
  }, "Inserting the citation…"),
  goToFlorilegium: () => host.run(async () => { await connect(); return show(""); }),
  editCitation: () => host.open("edit", async () => ({ model: await session.openCitation(), locators: LOCATORS })),
  editReference: () => host.run(editReference),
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
  updateCitations: () => host.run(update(), "Working out the citations…"),
  insertBibliography: () => host.run(async () => { await connect(); return told(await session.addList()); }, "Writing the reference list…"),
  preferences: () => host.open("preferences", preferences),
  help: () => { Office.context.ui.openBrowserWindow(README); },
}, Promise.resolve(), { pane: false });

// Started from Office's list of add-ins, this page opens as a panel. The tab has everything, so the panel closes itself.
Office.onReady(() => { if (Office.addin && Office.addin.hide) Office.addin.hide().catch(() => {}); });

// The add-in's own page in PowerPoint since 0.6.0. It stays out of sight: the tab's buttons start here, the work is done
// here (session.js), and what the person has to see comes in a small window (shared/window.js).
import { findFlorilegium } from "../shared/connection.js?v=0.8.0";
import { createWindows } from "../shared/dialog.js?v=0.8.0";
import { createHost, goToFlorilegium, openPage } from "../shared/host.js?v=0.8.0";
import { library } from "../shared/library.js?v=0.8.0";
import { connectRibbon } from "../shared/ribbon.js?v=0.8.0";
import { ADDIN_VERSION } from "../shared/version.js?v=0.8.0";
import * as deck from "./deck.js?v=0.8.0";
import { createDeckSession, slideStyleOf } from "./session.js?v=0.8.0";
import { SLIDE_STYLES, slideStyle } from "./slide-styles.js?v=0.8.0";

/* global Office */

const README = "https://github.com/brandonbtm29/Florilegium-Office#readme";
let connection = { base: null, status: null, tried: [] };

async function fetchText(path) {
  const r = await fetch(new URL(path, import.meta.url));
  if (!r.ok) throw new Error(`Couldn't load ${path} (HTTP ${r.status}).`);
  return r.text();
}
const LINKS = "florilegium.links";
const linksOn = () => { try { return localStorage.getItem(LINKS) !== "0"; } catch { return true; } };
const session = createDeckSession({ deck, library, fetchText, links: linksOn });

// Florilegium may have started or stopped since the last click, so every button looks again (some milliseconds).
async function connect() {
  const r = await findFlorilegium();
  connection = { base: r.found && r.status.api ? r.base : null, status: r.status, tried: r.tried };
  session.connect(connection.base);
  return connection;
}
async function withLibrary() {
  await connect();
  if (!connection.base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
  return connection.base;
}
const advice = () => {
  const { platform } = Office.context.diagnostics || {};
  return "Start Florilegium on this computer. " + (platform === "Mac" ? "PowerPoint for Mac connects securely: in Florilegium, open " +
    "Settings and click PowerPoint for Mac › Trust… once. " : "") + "Citations already in this presentation still update without it.";
};
function works() {
  if (!deck.supported()) throw new Error("This copy of PowerPoint is too old for citations (it needs the PowerPoint API 1.5).");
}
const said = ({ status, repairs, already }) => ({ always: already || status.text === "No citations yet.",
  lines: [...(already ? [{ text: "This is cited on this slide already: see the lines at its foot.", kind: "ok" }] : []),
    { text: status.text, kind: status.problem ? "problem" : "ok" }, ...repairs.map((l) => ({ text: l.text, kind: l.problem ? "problem" : "" }))] });
const messageOf = (err) => [(err && err.message) || String(err), ...((err && err.lines) || []).map((l) => l.text)].join(" ");

async function citeData() {
  const atFoot = await deck.readDeckData().then(session.citesAtFoot).catch(() => false);
  return { app: "PowerPoint", base: connection.base, hint: advice(),
    where: `${atFoot ? "The reference goes to the foot of the open slide." : "The citation goes where the cursor is in a slide's text."} ` +
      "Arrow keys choose a paper, Enter inserts it." };
}

async function preferences() {
  await connect();
  const { host: app = "?", platform = "?", version = "?" } = Office.context.diagnostics || {};
  const { status, base, tried } = connection;
  const data = await deck.readDeckData().catch(() => null);
  return {
    connected: Boolean(base),
    status: base ? `Connected to Florilegium ${status.version || ""}.` : "Florilegium isn't running on this computer, or it can't be reached.",
    advice: base ? "" : advice(),
    links: linksOn(),
    details: [`Add-in: ${ADDIN_VERSION}`, `Office: ${app} | ${platform} | ${version}`, `Page: ${location.origin}`,
      ...tried.map((t) => `${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`),
      ...(data ? [`This file: ${Object.keys(data.items).length} stored reference(s); style ${data.style ? data.style.id : "none yet"}; ` +
        `markers ${slideStyleOf(data) ? "none" : data.markers || "numbers (not set)"}`] : [])],
  };
}

async function update() {
  works();
  await connect();
  const done = await session.refresh();
  const { lines, ...rest } = said(done);
  return { ...rest, asked: true, lines: [...lines, ...done.news.map((text) => ({ text, kind: "problem" }))] };
}
// A slide style is the add-in's own, so it needs no Florilegium. `sure`: the person knows that the citations in the text go.
const changeStyle = (id, sure = false) => async () => {
  works();
  await (slideStyle(id) ? connect() : withLibrary());
  const n = sure ? 0 : await session.losesMarkers(id);
  return n ? { always: true, lines: [], offer: takesOut(id, n) } : said(await session.changeStyle(id));
};
const takesOut = (id, n) => ({ title: "Take the citations out of the text?",
  text: `With "${slideStyle(id).title}" nothing stands in the text of the slides. The citations of ${n === 1 ? "1 paper" : `${n} papers`} go out of it, and each paper gets a line ` +
    "at the foot of its slides instead. The add-in can't put them back into the text later.",
  choices: [{ value: "", text: "Cancel" }, { value: id, text: "Take them out", isMain: true }] });
const changeMarkers = (value) => async () => {
  works();
  await connect();
  const { can, value: now } = await session.markers(await deck.readDeckData());
  if (now === "none") {
    throw new Error("With this presentation's style nothing stands in the text: the citations are the lines at the foot of the slides. For numbers, or author " +
      "and year, choose another citation style first.");
  }
  if (value === "author-year" && !can) {
    throw new Error("This presentation's style numbers its citations. For author and year, choose a style such as APA first.");
  }
  const done = await session.changeMarkers(value);
  return done && said(done);
};
const insert = async (ids) => said(await session.insert(ids));

const windows = createWindows({
  address: new URL("../shared/window.html?v=0.8.0", import.meta.url).href,
  calls: {
    connect: async () => { await connect(); return citeData(); },
    insert: (ids) => host.runFromWindow(async () => { works(); await withLibrary(); return insert(ids); }),
    changeStyle: (id) => host.runFromWindow(changeStyle(id)),
    takeOffer: (id) => host.runFromWindow(id ? changeStyle(id, true) : async () => null),
    changeMarkers: (value) => host.runFromWindow(changeMarkers(value)),
    setLinks: (on) => { try { localStorage.setItem(LINKS, on ? "1" : "0"); } catch { /* asked again next time */ } },
    preferences,
  },
});
const host = createHost({ windows, messageOf });

const style = (id) => () => host.run(changeStyle(id), "Changing the citation style…");
connectRibbon({
  insertCitation: () => host.open("cite", async () => { works(); await connect(); return citeData(); }),
  insertSelected: () => host.run(async () => {
    works();
    const picked = await library.selection(await withLibrary());
    if (!picked.length) throw new Error("Nothing is selected in Florilegium. Select one or more papers in its list, then click here again.");
    return insert(picked.map((r) => r.id));
  }, "Inserting the citation…"),
  goToFlorilegium: () => host.run(async () => { await connect(); return goToFlorilegium({ connection, library }); }),
  updateCitations: () => host.run(update, "Updating the citations…"),
  styleTitles: style(SLIDE_STYLES[0].id),
  styleAcs: style("american-chemical-society"),
  styleApa: style("apa"),
  styleNature: style("nature"),
  styleMore: () => host.open("style", async () => {
    works();
    const { base } = await connect();
    const data = await deck.readDeckData();
    const styles = (base ? (await library.styles(base)).styles : []).slice().sort((a, b) => a.title.localeCompare(b.title));
    if (data.style && !slideStyleOf(data) && !styles.some((s) => s.id === data.style.id)) {
      styles.unshift({ id: data.style.id, title: `${data.style.title} (stored in this file)` });
    }
    styles.unshift(...SLIDE_STYLES.map(({ id, title }) => ({ id, title: `${title} (for slides)`, own: true })));
    return { base, styles, current: data.style ? data.style.id : "", markers: await session.markers(data), what: "presentation" };
  }),
  citeNumbers: () => host.run(changeMarkers("numbers"), "Changing the citations…"),
  citeAuthorYear: () => host.run(changeMarkers("author-year"), "Changing the citations…"),
  addReferences: () => host.run(async () => { works(); await connect(); return said(await session.addReferences()); }, "Writing the References slide…"),
  preferences: () => host.open("preferences", preferences),
  help: () => openPage(README),
}, Promise.resolve(), { pane: false });

// Started from Office's list of add-ins, this page opens as a panel. The tab has everything, so the panel closes itself.
Office.onReady(() => { if (Office.addin && Office.addin.hide) Office.addin.hide().catch(() => {}); });

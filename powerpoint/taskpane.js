import { findFlorilegium } from "../shared/connection.js?v=0.5.1";
import { connectRibbon, goTo } from "../shared/ribbon.js?v=0.5.1";
import { ADDIN_VERSION } from "../shared/version.js?v=0.5.1";
import { library, describe } from "../shared/library.js?v=0.5.1";
import { makeFormatter, withSuffixes } from "../shared/cite.js?v=0.5.1";
import { styleInfo, markersOf } from "../shared/citations.js?v=0.5.1";
import { itemForDocument } from "../shared/private.js?v=0.5.1";
import { repairLines, statusLine } from "./messages.js?v=0.5.1";
import * as deck from "./deck.js?v=0.5.1";

/* global Office */

const $ = (id) => document.getElementById(id);
let office = { host: "?", platform: "?", version: "?" };
let lastResult = null;
let lastData = null;                   // what the presentation carries, as last read
let base = null;                       // Florilegium's address, once found
const chosen = new Map();              // id -> search result, ticked for the next citation
let shown = [];                        // results on screen
let busy = false;
let searches = 0;                      // so a slow answer to an earlier search doesn't replace a later one
let connected = false;                 // Florilegium answers and can be searched
let canChooseMarkers = false;          // the presentation's style can cite by author and year

// The tab's buttons wait until the pane has looked for Florilegium. Registered at once: Office may already be asking.
let isReady;
const ready = new Promise((resolve) => { isReady = resolve; });
connectRibbon({
  insertCitation: () => goTo($("search")),
  refreshCitations: () => guarded(() => refresh()),
  addReferences: () => guarded(addReferences),
  chooseStyle: () => goTo($("style")),
}, ready);

Office.onReady(() => {
  const d = (Office.context && Office.context.diagnostics) || {};
  office = { host: d.host || "?", platform: d.platform || "?", version: d.version || "?" };
  $("retry").addEventListener("click", connect);
  $("search").addEventListener("input", debounce(runSearch, 250));
  $("use-selection").addEventListener("click", () => guarded(useSelection));
  $("insert").addEventListener("click", () => guarded(insert));
  $("refresh").addEventListener("click", () => guarded(() => refresh()));
  $("add-refs").addEventListener("click", () => guarded(addReferences));
  $("style").addEventListener("change", () => guarded(changeStyle));
  $("markers").addEventListener("change", () => guarded(changeMarkers));
  $("links").checked = loadPref("links", true);
  $("links").addEventListener("change", () => savePref("links", $("links").checked));
  if (!deck.supported()) {
    setDeckStatus("This copy of PowerPoint is too old for citations (it needs the PowerPoint API 1.5).", "problem");
  }
  updateControls();
  new ResizeObserver(fitResults).observe(document.body);
  window.addEventListener("resize", fitResults);
  connect().finally(isReady);
  guarded(showDeck, { quiet: true });
});

// ------------------------------------------------------------------ finding Florilegium
async function connect() {
  setStatus("Looking for Florilegium on this computer…");
  showHint("");
  $("retry").hidden = true;
  showDetails();
  lastResult = await findFlorilegium({
    onSlow: () => showHint(
      "Still waiting. If PowerPoint or your browser asks whether this add-in may reach apps on this computer, " +
      "choose Allow."),
  });
  if (lastResult.found) {
    base = lastResult.base;
    const s = lastResult.status;
    const refs = typeof s.references === "number" ? ` (${s.references.toLocaleString()} references)` : "";
    setStatus(`Connected to Florilegium ${s.version || ""}${refs}.`, "ok");
    showHint(s.api ? "" : "This Florilegium is too old to search from PowerPoint: click Update in Florilegium.");
    $("connection").hidden = Boolean(s.api);
    enableLibrary(Boolean(s.api));
    if (s.api) await guarded(loadStyles, { quiet: true });
  } else {
    base = null;
    setStatus("Florilegium isn't running on this computer, or PowerPoint can't reach it.", "problem");
    showHint(adviceFor(office.platform) +
      " Citations already in this presentation still refresh without it.");
    $("connection").hidden = false;
    $("retry").hidden = false;
    enableLibrary(false);
  }
  showDetails();
}

function enableLibrary(on) {
  connected = on;
  $("search").disabled = !on;
  $("use-selection").disabled = !on;
  $("conn-dot").className = "dot " + (on ? "ok" : "problem");
  $("conn-dot").title = on ? "Connected to Florilegium" : "Not connected to Florilegium";
  updateControls();
}

function adviceFor(platform) {
  const start = "Start Florilegium on this computer, then click Try again.";
  if (platform === "Mac") {
    return start + " PowerPoint for Mac connects securely: in Florilegium, open Settings and click " +
      "PowerPoint for Mac › Trust… once.";
  }
  return start;
}

// ------------------------------------------------------------------ searching and choosing
async function runSearch() {
  const text = $("search").value.trim();
  const mine = ++searches;
  if (!base) return;
  if (!text) { render([]); return; }
  try {
    const results = await library.search(base, text, 25);
    if (mine === searches) render(results);
  } catch (err) {
    if (mine === searches) note(err.message, "problem");
  }
}

async function useSelection() {
  const results = await library.selection(base);
  searches += 1;                                       // these are no search results
  $("search").value = "";
  results.forEach((r) => chosen.set(r.id, r));
  render(results);
  if (!results.length) note("Nothing is selected in Florilegium. Select references in its list, then click here again.");
}

function render(results) {
  shown = results;
  const ul = $("results");
  ul.textContent = "";
  for (const r of results) {
    const li = document.createElement("li");
    const box = document.createElement("input");
    box.type = "checkbox";
    box.checked = chosen.has(r.id);
    box.setAttribute("aria-label", describe(r).title);
    const text = document.createElement("div");
    const d = describe(r);
    const t = document.createElement("div"); t.className = "title"; t.textContent = t.title = d.title;
    const m = document.createElement("div"); m.className = "meta"; m.textContent = m.title = d.line;
    text.append(t, m);
    li.append(box, text);
    li.classList.toggle("chosen", box.checked);
    const toggle = (on) => {
      if (on) chosen.set(r.id, r); else chosen.delete(r.id);
      box.checked = on; li.classList.toggle("chosen", on); renderChosen();
    };
    box.addEventListener("change", () => toggle(box.checked));
    text.addEventListener("click", () => toggle(!chosen.has(r.id)));
    ul.append(li);
  }
  note(results.length || !$("search").value.trim() ? "" : "Nothing found.");
  $("how").hidden = results.length > 0;                // room for the results
  renderChosen();
}

// The results take the height that the rest of the pane leaves, so nothing below them is pushed out of sight.
function fitResults() {
  const ul = $("results");
  const rest = document.body.offsetHeight - ul.offsetHeight;
  ul.style.maxHeight = `${Math.max(150, Math.floor(window.innerHeight - rest))}px`;
}

// Everything ticked, whatever the search shows now, with a button to take it out again.
function renderChosen() {
  const ul = $("chosen-list");
  ul.textContent = "";
  for (const r of chosen.values()) {
    const d = describe(r);
    const by = `${r.creator || "Unknown"}${r.year ? ` (${r.year})` : ""}`;
    const li = document.createElement("li");
    const what = document.createElement("span"); what.className = "what"; what.title = `${d.title}\n${d.line}`;
    const who = document.createElement("span"); who.className = "who"; who.textContent = by;
    what.append(who, ` ${d.title}`);
    const remove = document.createElement("button");
    remove.type = "button"; remove.textContent = "×";
    remove.setAttribute("aria-label", `Remove ${by} ${d.title}`);
    remove.addEventListener("click", () => {
      const next = li.nextElementSibling || li.previousElementSibling;
      const at = next ? [...ul.children].indexOf(li) : -1;
      chosen.delete(r.id);
      render(shown);
      const buttons = $("chosen-list").querySelectorAll("button");          // keep the keyboard where it was
      if (at >= 0) buttons[Math.min(at, buttons.length - 1)].focus(); else $("search").focus();
    });
    li.append(what, remove);
    ul.append(li);
  }
  $("chosen").hidden = !chosen.size;
  updateControls();
}

function updateControls() {
  const n = chosen.size;
  const works = deck.supported();
  $("insert").disabled = !connected || !n || busy || !works;
  $("insert").textContent = n > 1 ? `Insert citation (${n} references)` : "Insert citation";
  $("refresh").disabled = $("add-refs").disabled = busy || !works;
  $("style").disabled = !connected || busy || !works;
  $("markers").disabled = !canChooseMarkers || busy || !works;
}

// ------------------------------------------------------------------ citing
async function insert() {
  const ids = [...chosen.keys()];
  const data = await deck.readDeckData();
  const need = ids.filter((id) => !data.items[id]);
  if (need.length) {
    const r = await library.items(base, need);
    r.items.forEach((it) => { data.items[it.id] = itemForDocument(it); });
    if (r.missing && r.missing.length) throw new Error("Florilegium couldn't find some of these references.");
  }
  if (!data.style) {
    const list = await library.styles(base);
    Object.assign(data, await styleData(list.default));
    data.markers = markersOf(data.style.xml);
  }
  await deck.writeDeckData(data);
  const place = await deck.insertCitation(ids, { items: data.items, links: $("links").checked });
  chosen.clear();
  render(shown);
  await refresh(data);
  await deck.cursorAfter(place);
}

async function styleData(id) {
  const s = await library.style(base, id);
  const info = styleInfo(s.xml);
  const style = { id: s.id, title: s.title || info.title, format: s.format || info.format, xml: s.xml,
    default_locale: s.default_locale || info.default_locale };
  let locale = null;
  const lang = style.default_locale;
  if (lang && lang !== "en-US") {
    try { locale = await library.locale(base, lang); } catch { locale = null; }
  }
  return { style, locale };
}

async function changeStyle() {
  const id = $("style").value;
  if (!id || !base) return;
  const data = await deck.readDeckData();
  const could = data.style && markersOf(data.style.xml) === "author-year";
  Object.assign(data, await styleData(id));
  // The style decides, except that numbers chosen with one author-year style stay with the next.
  const own = markersOf(data.style.xml);
  if (own === "numbers" || !could) data.markers = own;
  await deck.writeDeckData(data);
  await refresh(data);
}

async function changeMarkers() {
  const data = await deck.readDeckData();
  if (!data.style) return;
  data.markers = $("markers").value;
  await deck.writeDeckData({ markers: data.markers });
  await refresh(data);
}

// "numbers" or "author-year". A presentation from before 0.3.0 doesn't say: it has numbers.
const markersIn = (data) => (data.markers === "author-year" && data.style && markersOf(data.style.xml) === "author-year"
  ? "author-year" : "numbers");

async function refresh(data) {
  data = data || await deck.readDeckData();
  const { items } = data;
  const short = await formatter("slide-short", await shortStyle(), null);
  const list = data.style ? await formatter(data.style.id, data.style.xml, data.locale) : short;
  const byName = markersIn(data) === "author-year";
  const r = await deck.refresh({
    items,
    footerEntries: (ids) => short.rich(ids, byName ? withSuffixes(ids, items, list.suffixes(ids, items)) : items),
    listEntries: (ids) => list.rich(ids, items),
    numeric: data.style ? (data.style.format === "numeric" || styleInfo(data.style.xml).numeric) : false,
    links: $("links").checked,
    authorYear: byName ? { cite: (clusters, ids) => list.cite(clusters, ids, items), order: (ids) => list.order(ids, items) } : null,
    // References the file doesn't carry yet, such as those of a slide from another presentation.
    fill: base ? async (ids) => (await library.items(base, ids)).items : null,
  });
  const status = statusLine(r);
  setDeckStatus(status.text, status.problem ? "problem" : "ok");
  showRepairs(repairLines(r, items));
  await showDeck(data);
}

function showRepairs(lines) {
  const ul = $("repairs");
  ul.textContent = "";
  for (const l of lines) {
    const li = document.createElement("li");
    li.textContent = l.text; li.className = l.problem ? "problem" : "";
    ul.append(li);
  }
  ul.hidden = !lines.length;
}

async function addReferences() {
  await deck.addReferencesSlide();
  await refresh();
}

// ------------------------------------------------------------------ styles and formatters
let enUS = null;
let shortXml = null;
const formatters = new Map();

async function fetchText(path) {
  const r = await fetch(new URL(path, import.meta.url));
  if (!r.ok) throw new Error(`Couldn't load ${path} (HTTP ${r.status}).`);
  return r.text();
}
async function shortStyle() {
  shortXml = shortXml || await fetchText("../styles/slide-short.csl?v=0.5.1");
  return shortXml;
}
async function localesFor(locale) {
  enUS = enUS || await fetchText("../vendor/locales-en-US.xml?v=0.5.1");
  return { "en-US": enUS, ...(locale && locale.lang && locale.xml ? { [locale.lang]: locale.xml } : {}) };
}
async function formatter(key, xml, locale) {
  const k = `${key}|${locale ? locale.lang : ""}|${xml.length}`;
  if (!formatters.has(k)) formatters.set(k, makeFormatter(xml, { locales: await localesFor(locale) }));
  return formatters.get(k);
}

async function loadStyles() {
  const list = await library.styles(base);
  const data = await deck.readDeckData();
  const sel = $("style");
  sel.textContent = "";
  const current = data.style ? data.style.id : list.default;
  const styles = list.styles.slice().sort((a, b) => a.title.localeCompare(b.title));
  if (data.style && !styles.some((s) => s.id === data.style.id)) {
    styles.unshift({ id: data.style.id, title: data.style.title + " (stored in this file)" });
  }
  for (const s of styles) {
    const o = document.createElement("option");
    o.value = s.id; o.textContent = s.title; o.selected = s.id === current;
    sel.append(o);
  }
  await showDeck(data);                                 // the reading when the pane opened may have failed or be waiting
}

async function showDeck(data) {
  data = data || await deck.firstDeckData();
  const n = Object.keys(data.items).length;
  if (!$("deck-status").textContent) {
    setDeckStatus(n ? `This file carries ${n} reference${n === 1 ? "" : "s"}` +
      (data.style ? ` and the style ${data.style.title}.` : ".") : "No citations in this presentation yet.");
  }
  if (data.style && !connected) {                       // no list of styles to choose from: show the file's own
    const o = document.createElement("option");
    o.value = data.style.id; o.textContent = data.style.title;
    $("style").replaceChildren(o);
  }
  await showMarkers(data);
  showDetails(data);
}

const SAMPLE = { type: "article-journal", title: "Sample", issued: { "date-parts": [[2020]] },
  author: [{ family: "Kim", given: "J." }, { family: "Lee", given: "M." }, { family: "Park", given: "S." }] };

async function showMarkers(data) {
  canChooseMarkers = Boolean(data.style) && markersOf(data.style.xml) === "author-year";
  $("markers").value = markersIn(data);
  let example = "(Kim et al., 2020)";
  if (canChooseMarkers) {                              // the style's own way of citing
    try {
      const f = makeFormatter(data.style.xml, { locales: await localesFor(data.locale) });
      example = f.cite([["S"]], ["S"], { S: SAMPLE })[0] || example;
    } catch { /* the usual example will do */ }
  }
  $("markers").options[1].textContent = `Author and year: ${example}`;
  const why = data.style && !canChooseMarkers;
  $("markers-note").textContent = why ? "This style numbers its citations. For author and year, choose a style such as APA." : "";
  $("markers-note").hidden = !why;
  updateControls();
}

// ------------------------------------------------------------------ little helpers
async function guarded(fn, { quiet = false } = {}) {
  if (busy && !quiet) return;
  if (!quiet) { busy = true; updateControls(); document.body.style.cursor = "progress"; }
  try {
    await fn();
  } catch (err) {
    const msg = (err && err.message) || String(err);
    if (!quiet) {
      setDeckStatus(msg, "problem");
      if (err && err.repairs && err.repairs.length) {   // Refresh stopped halfway: say what it had already changed
        const { items } = await deck.readDeckData().catch(() => ({ items: {} }));
        showRepairs(repairLines({ repairs: err.repairs }, items));
      }
    }
    console.error(err);
  } finally {
    if (!quiet) { busy = false; updateControls(); document.body.style.cursor = ""; }
  }
}

function debounce(fn, ms) {
  let t = null;
  return () => { clearTimeout(t); t = setTimeout(fn, ms); };
}
function loadPref(key, fallback) {
  try { const v = localStorage.getItem("florilegium." + key); return v === null ? fallback : v === "1"; } catch {
    return fallback;
  }
}
function savePref(key, on) { try { localStorage.setItem("florilegium." + key, on ? "1" : "0"); } catch { /* ok */ } }

function setStatus(text, kind = "") { const el = $("status-text"); el.textContent = text; el.className = kind; }
function showHint(text) { const el = $("hint"); el.textContent = text; el.hidden = !text; }
function note(text, kind = "") { const el = $("results-note"); el.textContent = text; el.hidden = !text; el.className = "hint " + kind; }
function setDeckStatus(text, kind = "") { const el = $("deck-status"); el.textContent = text; el.className = "hint " + kind; }

function showDetails(data = lastData) {
  lastData = data;
  const lines = [
    `Add-in: ${ADDIN_VERSION}`,
    `Office: ${office.host} | ${office.platform} | ${office.version}`,
    `Page: ${location.origin}`,
  ];
  if (lastResult) for (const t of lastResult.tried) lines.push(`${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`);
  if (data) {
    lines.push(`This file: ${Object.keys(data.items).length} stored reference(s); style ` +
      `${data.style ? data.style.id : "none yet"}${data.locale ? " (" + data.locale.lang + ")" : ""}; markers ` +
      `${data.markers || "numbers (not set)"}`);
  }
  $("details-text").textContent = lines.join("\n");
}

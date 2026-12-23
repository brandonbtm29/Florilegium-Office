import { findFlorilegium } from "../shared/connection.js?v=0.2.1";
import { ADDIN_VERSION } from "../shared/version.js?v=0.2.1";
import { library, describe } from "../shared/library.js?v=0.2.1";
import { makeFormatter } from "../shared/cite.js?v=0.2.1";
import { styleInfo } from "../shared/citations.js?v=0.2.1";
import * as deck from "./deck.js?v=0.2.1";

/* global Office */

const $ = (id) => document.getElementById(id);
let office = { host: "?", platform: "?", version: "?" };
let lastResult = null;
let base = null;                       // Florilegium's address, once found
const chosen = new Map();              // id -> search result, ticked for the next citation
let shown = [];                        // results on screen
let busy = false;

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
  $("links").checked = loadPref("links", true);
  $("links").addEventListener("change", () => savePref("links", $("links").checked));
  if (!deck.supported()) {
    setDeckStatus("This copy of PowerPoint is too old for citations (it needs the PowerPoint API 1.5).", "problem");
    ["refresh", "add-refs"].forEach((id) => { $(id).disabled = true; });
  }
  connect();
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
  $("search").disabled = !on;
  $("use-selection").disabled = !on;
  $("style").disabled = !on;
  $("conn-dot").className = "dot " + (on ? "ok" : "problem");
  $("conn-dot").title = on ? "Connected to Florilegium" : "Not connected to Florilegium";
  updateInsert();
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
  if (!base) return;
  if (!text) { render([]); return; }
  try {
    render(await library.search(base, text, 25));
  } catch (err) {
    note(err.message, "problem");
  }
}

async function useSelection() {
  const results = await library.selection(base);
  if (!results.length) { note("Nothing is selected in Florilegium's window."); render([]); return; }
  results.forEach((r) => chosen.set(r.id, r));
  render(results);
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
    box.setAttribute("aria-label", r.title || r.id);
    const text = document.createElement("div");
    const d = describe(r);
    const t = document.createElement("div"); t.className = "title"; t.textContent = d.title;
    const m = document.createElement("div"); m.className = "meta"; m.textContent = d.line;
    text.append(t, m);
    li.append(box, text);
    li.classList.toggle("chosen", box.checked);
    const toggle = (on) => {
      if (on) chosen.set(r.id, r); else chosen.delete(r.id);
      box.checked = on; li.classList.toggle("chosen", on); updateInsert();
    };
    box.addEventListener("change", () => toggle(box.checked));
    text.addEventListener("click", () => toggle(!chosen.has(r.id)));
    ul.append(li);
  }
  note(results.length || !$("search").value.trim() ? "" : "Nothing found.");
  updateInsert();
}

function updateInsert() {
  const n = chosen.size;
  $("insert").disabled = !base || !n || busy;
  $("insert").textContent = n > 1 ? `Insert citation (${n} references)` : "Insert citation";
}

// ------------------------------------------------------------------ citing
async function insert() {
  const ids = [...chosen.keys()];
  const data = await deck.readDeckData();
  const need = ids.filter((id) => !data.items[id]);
  if (need.length) {
    const r = await library.items(base, need);
    r.items.forEach((it) => { data.items[it.id] = it; });
    if (r.missing && r.missing.length) throw new Error("Florilegium couldn't find some of these references.");
  }
  if (!data.style) {
    const list = await library.styles(base);
    Object.assign(data, await styleData(list.default));
  }
  await deck.writeDeckData(data);
  await deck.insertCitation(ids);
  chosen.clear();
  render(shown);
  await refresh(data);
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
  Object.assign(data, await styleData(id));
  await deck.writeDeckData(data);
  await refresh(data);
}

async function refresh(data) {
  data = data || await deck.readDeckData();
  if (base) {                         // fill in any cited reference the deck doesn't carry yet
    const missing = (await deck.citedIds()).filter((id) => !data.items[id]);
    if (missing.length) {
      try {
        const r = await library.items(base, missing);
        r.items.forEach((it) => { data.items[it.id] = it; });
        await deck.writeDeckData({ items: data.items });
      } catch { /* refresh with what the deck has */ }
    }
  }
  const short = await formatter("slide-short", await shortStyle(), null);
  const listStyle = data.style ? await formatter(data.style.id, data.style.xml, data.locale) : short;
  const numeric = data.style ? (data.style.format === "numeric" || styleInfo(data.style.xml).numeric) : false;
  const r = await deck.refresh({
    items: data.items,
    footerEntries: (ids) => short.entries(ids, data.items),
    listEntries: (ids) => listStyle.entries(ids, data.items),
    numeric,
    links: $("links").checked,
  });
  const parts = [r.references ? `${r.references} reference${r.references === 1 ? "" : "s"} on ${r.slides} ` +
    `slide${r.slides === 1 ? "" : "s"}.` : "No citations yet."];
  let kind = "ok";
  for (const m of r.mismatches) {
    kind = "problem";
    parts.push(`Slide ${m.slide}: ${m.markers} citation marker(s) but ${m.stored} stored. A marker was deleted or ` +
      "typed by hand; numbers there may be off.");
  }
  if (r.changedMeanwhile.length) {
    kind = "problem";
    parts.push(`Slide ${r.changedMeanwhile.join(", ")} changed while Refresh was running and was left alone. Click ` +
      "Refresh again.");
  }
  if (r.missing.length) {
    kind = "problem";
    parts.push(`${r.missing.length} cited reference(s) aren't stored in this file. Open Florilegium and Refresh.`);
  }
  setDeckStatus(parts.join(" "), kind);
  await showDeck(data);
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
  shortXml = shortXml || await fetchText("../styles/slide-short.csl?v=0.2.1");
  return shortXml;
}
async function formatter(key, xml, locale) {
  enUS = enUS || await fetchText("../vendor/locales-en-US.xml?v=0.2.1");
  const k = `${key}|${locale ? locale.lang : ""}|${xml.length}`;
  if (!formatters.has(k)) {
    const locales = { "en-US": enUS };
    if (locale && locale.lang && locale.xml) locales[locale.lang] = locale.xml;
    formatters.set(k, makeFormatter(xml, { locales }));
  }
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
}

async function showDeck(data) {
  data = data || await deck.readDeckData();
  const n = Object.keys(data.items).length;
  if (!$("deck-status").textContent) {
    setDeckStatus(n ? `This file carries ${n} reference${n === 1 ? "" : "s"}` +
      (data.style ? ` and the style ${data.style.title}.` : ".") : "No citations in this presentation yet.");
  }
  showDetails(data);
}

// ------------------------------------------------------------------ little helpers
async function guarded(fn, { quiet = false } = {}) {
  if (busy && !quiet) return;
  if (!quiet) { busy = true; updateInsert(); document.body.style.cursor = "progress"; }
  try {
    await fn();
  } catch (err) {
    const msg = (err && err.message) || String(err);
    if (!quiet) setDeckStatus(msg, "problem");
    console.error(err);
  } finally {
    if (!quiet) { busy = false; updateInsert(); document.body.style.cursor = ""; }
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

function showDetails(data) {
  const lines = [
    `Add-in: ${ADDIN_VERSION}`,
    `Office: ${office.host} | ${office.platform} | ${office.version}`,
    `Page: ${location.origin}`,
  ];
  if (lastResult) for (const t of lastResult.tried) lines.push(`${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`);
  if (data) {
    lines.push(`This file: ${Object.keys(data.items).length} stored reference(s); style ` +
      `${data.style ? data.style.id : "none yet"}${data.locale ? " (" + data.locale.lang + ")" : ""}`);
  }
  $("details-text").textContent = lines.join("\n");
}

// The pane in Word. What its buttons do is in session.js; this file shows it.
import { findFlorilegium } from "../shared/connection.js?v=0.8.0";
import { connectRibbon, goTo } from "../shared/ribbon.js?v=0.8.0";
import { ADDIN_VERSION } from "../shared/version.js?v=0.8.0";
import { library, describe as describeResult } from "../shared/library.js?v=0.8.0";
import * as doc from "./document.js?v=0.8.0";
import { LOCATORS } from "./plan.js?v=0.8.0";
import { createSession, describe, endnoteLine } from "./session.js?v=0.8.0";

/* global Office */

const $ = (id) => document.getElementById(id);
let office = { host: "?", platform: "?", version: "?" };
let can = { read: false, write: false, why: "" };
let base = null;                       // Florilegium's address, once found
let lastResult = null;
let lastError = "";                    // where Word's last error came from, for Details
const chosen = new Map();              // id -> search result, ticked for the next citation
let shown = [];                        // results on screen
let busy = false;
let editing = null;                    // the citation in the editor
const answers = new Map();             // what the person decided about citations changed by hand

let localeText = null;
async function usEnglish() {
  if (!localeText) {
    const r = await fetch(new URL("../vendor/locales-en-US.xml?v=0.8.0", import.meta.url));
    if (!r.ok) throw new Error(`Couldn't load the add-in's language file (HTTP ${r.status}).`);
    localeText = await r.text();
  }
  return localeText;
}
const session = createSession({ doc, library, usEnglish, onProgress: (text) => showReport([{ text }]) });

// The tab's buttons wait until the pane has looked for Florilegium. Registered at once: Office may already be asking.
let isReady;
const ready = new Promise((resolve) => { isReady = resolve; });
connectRibbon({
  insertCitation: () => { showEditor(null); goTo($("search")); },
  editCitation: () => work(openEditor),
  refreshCitations: () => work(() => session.refresh({ answers, thorough: true })),
  addReferences: () => work(() => session.addList()),
  chooseStyle: () => goTo($("style")),
}, ready);

Office.onReady(() => {
  const d = (Office.context && Office.context.diagnostics) || {};
  office = { host: d.host || "?", platform: d.platform || "?", version: d.version || "?" };
  can = doc.support();
  $("limits").hidden = can.write;
  $("limits-text").textContent = can.why;
  $("retry").addEventListener("click", connect);
  $("search").addEventListener("input", debounce(runSearch, 250));
  $("use-selection").addEventListener("click", useSelection);
  $("insert").addEventListener("click", () => work(insert));
  $("refresh").addEventListener("click", () => work(() => session.refresh({ answers, thorough: true })));
  $("refresh-rest").addEventListener("click", () => work(() => session.refresh({ answers, thorough: true, leaveBroken: true })));
  $("add-list").addEventListener("click", () => work(() => session.addList()));
  $("style").addEventListener("change", () => { if ($("style").value) work(() => session.changeStyle($("style").value)); });
  $("edit-open").addEventListener("click", () => work(openEditor));
  $("edit-save").addEventListener("click", () => work(saveEditor));
  $("edit-cancel").addEventListener("click", () => showEditor(null));
  $("edit-unsorted").addEventListener("change", () => { editing.unsorted = $("edit-unsorted").checked; });
  update();
  connect().finally(isReady);
  showDocument();
});

// ------------------------------------------------------------------ finding Florilegium
async function connect() {
  setStatus("Looking for Florilegium on this computer…");
  showHint("");
  $("retry").hidden = true;
  lastResult = await findFlorilegium({
    onSlow: () => showHint("Still waiting. If Word or your browser asks whether this add-in may reach apps on this computer, " +
      "choose Allow."),
  });
  const s = lastResult.status || {};
  base = lastResult.found && s.api ? lastResult.base : null;
  session.connect(base);
  if (base) {
    $("connection").hidden = true;
    $("conn-dot").title = `Connected to Florilegium ${s.version || ""}`;
  } else {
    $("connection").hidden = false;
    $("retry").hidden = false;
    $("conn-dot").title = "Not connected to Florilegium";
    setStatus(lastResult.found ? "This Florilegium is too old for Word: click Update in Florilegium."
      : "Florilegium isn't running on this computer, or Word can't reach it.", "problem");
    const mac = "Word for Mac connects securely: in Florilegium, open Settings and click PowerPoint for Mac › Trust… once; " +
      "that counts for Word too. ";
    showHint(`Start Florilegium on this computer, then click Try again. ${office.platform === "Mac" ? mac : ""}Citations ` +
      "already in this document still refresh without it.");
  }
  $("conn-dot").className = "dot " + (base ? "ok" : "problem");
  update();
  showDetails();
  await loadStyles();
}

function update() {
  const off = busy || !can.write;
  $("search").disabled = !base;
  $("use-selection").disabled = !base;
  $("insert").disabled = off || !base || !chosen.size;
  $("insert").textContent = chosen.size > 1 ? `Insert citation (${chosen.size} papers)` : "Insert citation";
  $("style").disabled = off || !base;
  for (const id of ["refresh", "refresh-rest", "edit-open", "add-list", "edit-save"]) $(id).disabled = off;
}

// ------------------------------------------------------------------ searching and choosing
async function runSearch() {
  const text = $("search").value.trim();
  if (!base) return;
  if (!text) { render([]); return; }
  try {
    const results = await library.search(base, text, 50);
    if ($("search").value.trim() === text) render(results);
  } catch (err) {
    note(err.message, "problem");
  }
}

async function useSelection() {
  try {
    const results = await library.selection(base);
    results.forEach((r) => chosen.set(r.id, r));
    render(results);
    if (!results.length) note("Nothing is selected in Florilegium's window.");
  } catch (err) {
    note(err.message, "problem");
  }
}

function render(results) {
  shown = results;
  $("results").replaceChildren(...results.map((r) => {
    const box = make("input", { type: "checkbox", checked: chosen.has(r.id) });
    box.setAttribute("aria-label", r.title || r.id);
    const d = describeResult(r);
    const li = make("li", {}, box, make("div", {}, make("div", { className: "title", textContent: d.title }),
      make("div", { className: "meta", textContent: d.line }),
      ...(r.retracted ? [make("div", { className: "meta problem", textContent: "Retracted" })] : [])));
    li.classList.toggle("chosen", box.checked);
    li.addEventListener("click", (e) => {
      if (e.target !== box) box.checked = !box.checked;
      if (box.checked) chosen.set(r.id, r); else chosen.delete(r.id);
      li.classList.toggle("chosen", box.checked);
      renderChosen();
    });
    return li;
  }));
  note(results.length || !$("search").value.trim() ? "" : "Nothing found.");
  renderChosen();
}

function renderChosen() {
  $("chosen").hidden = !chosen.size;
  $("chosen").replaceChildren(...[...chosen.values()].map((r) => {
    const x = make("button", { type: "button", textContent: "×", title: "Leave out" });
    x.setAttribute("aria-label", `Leave out ${r.title}`);
    x.addEventListener("click", () => { chosen.delete(r.id); render(shown); });
    return make("li", { title: r.title || "" }, [r.creator || r.title || r.id, r.year].filter(Boolean).join(" "), x);
  }));
  update();
}

async function insert() {
  const report = await session.insert([...chosen.keys()]);
  chosen.clear();
  render(shown);
  return report;
}

// ------------------------------------------------------------------ editing a citation
async function openEditor() {
  showEditor(await session.openCitation());
  return null;
}

async function saveEditor() {
  const report = await session.saveCitation(editing);
  showEditor(null);
  return report;
}

function showEditor(model) {
  editing = model;
  $("edit").hidden = !model;
  $("cite").hidden = Boolean(model);
  if (!model) return;
  $("edit-note").hidden = !model.byHand;
  $("edit-unsorted").checked = model.unsorted;
  const { items } = model;
  const redraw = () => showEditor(editing);
  $("edit-items").replaceChildren(...items.map((item, i) => {
    const text = (label, key) => {
      const input = make("input", { type: "text", value: item[key] });
      input.addEventListener("input", () => { item[key] = input.value; });
      return make("label", {}, label, input);
    };
    const kinds = LOCATORS.includes(item.label) ? LOCATORS : [...LOCATORS, item.label];
    const kind = make("select", {}, ...kinds.map((l) => (
      make("option", { value: l, textContent: l, selected: l === item.label }))));
    kind.addEventListener("change", () => { item.label = kind.value; });
    const author = make("input", { type: "checkbox", checked: item.suppressAuthor });
    author.addEventListener("change", () => { item.suppressAuthor = author.checked; });
    const button = (label, title, off, change) => {
      const b = make("button", { type: "button", className: "small", textContent: label, title, disabled: off });
      b.addEventListener("click", () => { change(); redraw(); });
      return b;
    };
    const move = (by) => () => {
      items.splice(i + by, 0, items.splice(i, 1)[0]);
      editing.unsorted = true;                         // an order chosen by hand should show
    };
    return make("li", {}, make("div", { className: "title", textContent: item.title }),
      make("div", { className: "hint", textContent: item.line }),
      make("div", { className: "row" }, make("label", {}, "Place", kind), text("Number (3, 12–14)", "locator")),
      make("div", { className: "row" }, text("Text before", "prefix"), text("Text after", "suffix")),
      make("label", { className: "check" }, author, "Leave out the author"),
      make("div", { className: "buttons" }, button("Up", "Move up", i === 0, move(-1)),
        button("Down", "Move down", i === items.length - 1, move(1)),
        button("Remove", "Take this paper out of the citation", items.length === 1, () => items.splice(i, 1))));
  }));
}

// ------------------------------------------------------------------ the document
// Runs one button's work. `fn` gives a report (session.js), or null when there is nothing to tell.
async function work(fn) {
  if (busy) return;
  busy = true;
  update();
  document.body.style.cursor = "progress";
  $("refresh-rest").hidden = true;
  showReport([]);
  try {
    const report = await fn();
    if (report) {
      showReport(describe(report));
      showQuestions(report.questions || []);
      $("refresh-rest").hidden = !report.stopped;
    }
  } catch (err) {
    console.error(err);
    const text = (err && err.message) || String(err);
    const word = Boolean(err && err.debugInfo);        // one of Word's own, often a single word
    lastError = word ? `${doc.wordError(err)}: ${text}` : "";
    showReport([{ text: word ? `Word stopped with an error (${doc.wordError(err)}). Click Refresh to see whether everything is ` +
      "in place; Undo in Word takes the last changes back." : text, kind: "problem" }, ...(err && err.also ? [{ text: err.also, kind: "problem" }] : [])]);
  } finally {
    busy = false;
    document.body.style.cursor = "";
    update();
    await loadStyles();
    showDetails();
  }
}

function showReport(lines) {
  $("report").replaceChildren(...lines.map((l) => make("li", { className: l.kind || "", textContent: l.text })));
}

function showQuestions(questions) {
  $("questions").hidden = !questions.length;
  $("question-list").replaceChildren(...questions.map((q) => {
    const button = (label, run) => {
      const b = make("button", { type: "button", className: "small", textContent: label });
      b.addEventListener("click", run);
      return b;
    };
    const answer = (a) => () => { answers.set(q.name, a); work(() => session.refresh({ answers, thorough: true })); };
    const [raw, text] = [q.name.slice(0, q.name.length - q.now.length - 1), q.now];
    const show = () => doc.showCitation({ raw, text }).catch((e) => showReport([{ text: e.message, kind: "problem" }]));
    return make("li", {}, make("div", { textContent: `Yours: "${q.now}"` }),
      make("div", { className: "hint", textContent: `The style's: "${q.would}"` }),
      make("div", { className: "buttons" }, button("Show", show), button("Keep mine", answer("keep")),
        button("Use the style's", answer("replace"))));
  }));
}

// The style menu: Florilegium's styles, with the document's own on top if it isn't one of them.
async function loadStyles() {
  if (!can.read) return;
  try {
    const own = await session.styleNow();
    const list = base ? await library.styles(base) : { styles: [], default: "" };
    const styles = list.styles.slice().sort((a, b) => a.title.localeCompare(b.title));
    if (own && !styles.some((s) => s.id === own.id)) styles.unshift({ id: own.id, title: `${own.title} (in this document)` });
    if (!styles.length) return;
    const first = styles.find((s) => s.id === list.default);
    const options = styles.map((s) => (
      make("option", { value: s.id, textContent: s.title, selected: Boolean(own) && s.id === own.id })));
    if (!own) {
      const text = first ? `Not set yet: ${first.title}` : "Not set yet";
      options.unshift(make("option", { value: "", textContent: text, selected: true }));
    }
    $("style").replaceChildren(...options);
  } catch (err) {
    console.error(err);
  }
}

async function showDocument() {
  if (!can.read) return;
  try {
    const d = await session.open();
    const n = d.citations.length;
    if (!$("report").children.length) {
      const list = d.lists.length ? " and a reference list" : "";
      const lines = [{ text: n ? `${n} citation${n === 1 ? "" : "s"}${list} in this document.` : "No citations in this document yet." }];
      if (d.other.endnote) lines.push({ text: endnoteLine(d.other.endnote) });
      showReport(lines);
    }
  } catch (err) {
    showReport([{ text: `Word couldn't show the citations: ${err.message}`, kind: "problem" }]);
  }
}

// ------------------------------------------------------------------ little helpers
function make(tag, props = {}, ...children) {
  const el = Object.assign(document.createElement(tag), props);
  el.append(...children);
  return el;
}
function debounce(fn, ms) {
  let t = null;
  return () => { clearTimeout(t); t = setTimeout(fn, ms); };
}
function setStatus(text, kind = "") { const el = $("status-text"); el.textContent = text; el.className = kind; }
function showHint(text) { const el = $("hint"); el.textContent = text; el.hidden = !text; }
function note(text, kind = "") {
  Object.assign($("results-note"), { textContent: text, hidden: !text, className: "hint " + kind });
}

function showDetails() {
  const lines = [`Add-in: ${ADDIN_VERSION}`, `Office: ${office.host} | ${office.platform} | ${office.version}`,
    `Page: ${location.origin}`,
    `Citations: read ${can.read ? "yes" : "no"}, write ${can.write ? "yes" : "no"}`];
  if (lastResult) for (const t of lastResult.tried) lines.push(`${t.base}: ${t.ok ? "OK" : t.error} (${t.ms} ms)`);
  if (lastError) lines.push(`Word's last error: ${lastError}`);
  $("details-text").textContent = lines.join("\n");
}

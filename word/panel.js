// The citations panel beside the text: every citation in the order of the text, or every paper with the places it is cited in. A
// click on a citation goes there. What it shows comes from overview.js; this file only draws it and keeps it up to date.
//
// It is the add-in's own page (host.html), which is out of sight otherwise. While it is out of sight nothing is read for it.
import { button, make } from "../shared/dom.js?v=0.8.0";
import { hasAuthor, rowAgain, rowOf, sift } from "./overview.js?v=0.8.0";

const QUIET = 1500;                                    // ms without a change before the document is read again
const LONGEST = 30000;

// Word writes a panel that is open into the file when it saves, and says "This add-in is no longer available" when that file is opened before the add-in was started, or on
// a computer without it (Word for Mac 16.121, 2026-12-31). No add-in hears of a save, so all it can do is say so, until the person has read it on this computer.
const IN_THE_FILE = "florilegium.panelInTheFile";
const isKnown = () => { try { return localStorage.getItem(IN_THE_FILE) === "known"; } catch { return false; } };
const setKnown = () => { try { localStorage.setItem(IN_THE_FILE, "known"); } catch { /* it is said again next time */ } };

const some = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const nameOf = (p) => (hasAuthor(p) ? p.line : [p.title, p.line].filter(Boolean).join(" · "));
const isTheSame = (a, b) => a && JSON.stringify({ ...a, took: 0 }) === JSON.stringify({ ...b, took: 0 });

// `root`: where to draw; `load({again})`: overviewOf's result, what is `waiting` for Update ({citations: how many, list}, or null) and how
// long it `took` in ms, `again` to ask Florilegium anew; `can()`: {read, write, why}; `actions`: show(row), edit(row, isFresh),
// openPaper(id), cite(id), update(), updateAndSave(), each of which says itself what goes wrong.
// `isFresh`: nothing has changed since the row was read.
export function createPanel({ root, load, can, actions, later = (f, ms) => setTimeout(f, ms), forget = clearTimeout, clock = Date.now }) {
  let isOpen = false;
  let seen = null;                                     // what overviewOf gave last
  let view = "text";                                   // or "papers"
  let look = false;                                    // only what needs a look
  let chosen = null;                                   // the row of the citation the cursor is in
  let under = null;                                    // that citation, {raw, text}: it may have changed since the list was read
  let unfolded = "";                                   // the key of the paper whose places are shown
  let timer = null;
  let reading = false;
  let isDue = false;                                   // something changed that hasn't been read yet
  let next = null;                                     // what to do once it has read: null, "later", or "now" with Florilegium asked
  let pause = QUIET;
  let took = 0;
  let touched = 0;                                     // when the person last clicked or typed here

  // ---------------------------------------------------------------- the page
  const counts = make("p", { className: "hint", attrs: { "aria-live": "polite" } });
  const wait = make("p", { className: "wait", hidden: true });
  const note = make("p", { className: "problem", hidden: true, attrs: { role: "status" } });
  const field = make("input", { type: "search", placeholder: "Search author, title or year", autocomplete: "off", spellcheck: false,
    attrs: { "aria-label": "Search the citations", autocorrect: "off", autocapitalize: "off" }, on: { input: () => draw({ anew: true }) } });
  const views = { text: button("In order", () => turn("text")), papers: button("By paper", () => turn("papers")) };
  const looks = button("", () => { look = !look; draw({ anew: true }); }, { className: "look", hidden: true });
  const list = make("ul", { className: "list", on: { keydown: arrows } });
  const inTheFile = make("p", { className: "foot hint", hidden: isKnown() },
    "Close this panel before the last save. Word keeps an open panel in the file, and may say \u201cThis add-in is no longer available\u201d when the file is opened again. ",
    button("Got it", () => { inTheFile.hidden = true; setKnown(); }, { className: "link" }));
  root.replaceChildren(make("h1", { textContent: "Citations" }), counts, wait, field,
    make("div", { className: "switch" }, make("div", { className: "views", attrs: { role: "group", "aria-label": "Order" } }, views.text, views.papers), looks),
    note, list, inTheFile);
  ["pointerdown", "keydown"].forEach((type) => root.addEventListener(type, () => { touched = clock(); }));

  function turn(to) {
    view = to;
    draw({ anew: true });
    showChosen();
  }
  function say(text) { note.textContent = text; note.hidden = !text; }
  // The arrow keys go from one entry to the next, also from a link below it.
  function arrows(e) {
    const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
    if (!step || !document.activeElement) return;
    const all = entries();
    const at = all.indexOf(document.activeElement.closest("li"));
    const to = at < 0 ? null : all[at + step];
    if (to) { e.preventDefault(); to.querySelector("button.entry").focus(); }
  }

  // What a line of the list, and each button in it, stands for: a row or the key of a paper. So the keyboard and what is in view stay
  // where they are when the list is drawn again.
  const entries = () => [...list.querySelectorAll("li")].filter((li) => li.standsFor);
  function entryOf(what, className, ...children) {
    const li = make("li", { className }, ...children);
    li.standsFor = what;
    li.querySelectorAll("button").forEach((b, i) => { b.place = i; });
    return li;
  }
  const again = (what) => (typeof what === "string" ? what : seen.rows.includes(what) ? what : rowAgain(seen.rows, what));
  const entryFor = (what) => { const now = what && again(what); return now ? entries().find((li) => li.standsFor === now) : null; };

  const link = (text, run, more = {}) => button(text, run, { className: "link", ...more });
  const remarks = (x) => [...x.problems.map((t) => make("span", { className: "meta problem", textContent: t })),
    ...x.notes.map((t) => make("span", { className: "meta", textContent: t }))];
  const paperOf = (key) => seen.papers.find((p) => p.key === key);

  function citation(row) {
    const isChosen = row === chosen;
    const papers = row.papers.map(({ key, place }) => ({ p: paperOf(key), place }));
    const entry = button("", () => go(row), { className: "entry", attrs: isChosen ? { "aria-current": "true" } : {} });
    entry.append(make("span", { className: "title", textContent: row.text.trim() || "(shows nothing)" }),
      ...papers.map(({ p, place }) => make("span", { className: "meta paper" },
        make("span", { className: "what", textContent: [nameOf(p), place, hasAuthor(p) ? p.title : ""].filter(Boolean).join(" · ") }),
        p.rows.length > 1 ? make("span", { className: "times", textContent: `${p.rows.length}×`, title: `Cited ${p.rows.length} times` }) : null)),
      ...remarks(row));
    const known = papers.filter(({ p }) => p.id);
    const links = !isChosen ? [] : [
      row.kind === "citation" && can().write ? link("Edit", () => actions.edit(row, !isDue && !reading)) : null,
      ...known.map(({ p }) => link(known.length > 1 ? `Open ${hasAuthor(p) ? p.line : p.title}` : "Open paper", () => actions.openPaper(p.id))),
    ].filter(Boolean);
    return entryOf(row, isChosen ? "chosen" : "", entry, links.length ? make("div", { className: "links" }, ...links) : null);
  }

  function inOrder(rows) {
    const out = [];
    let section = -1;
    for (const row of rows) {
      if (row.section !== section) {
        section = row.section;
        const { text } = seen.sections[section];
        out.push(make("li", { className: "section", textContent: text, title: text }));
      }
      out.push(citation(row));
    }
    return out;
  }

  // The places of a paper: a number for each, behind the heading it is under.
  function placesOf(p) {
    const out = [];
    let section = null;
    p.rows.forEach((i, k) => {
      const row = seen.rows[i];
      if (row.section !== section) {
        section = row.section;
        out.push(make("div", { className: "places" }, make("span", { className: "meta",
          textContent: section >= 0 ? seen.sections[section].text : seen.sections.length ? "At the start" : "In the text" })));
      }
      out[out.length - 1].append(button(String(k + 1), () => go(row), { className: `place${row === chosen ? " chosen" : ""}`,
        title: row.text.trim(), attrs: { "aria-label": `Go to place ${k + 1}: ${row.text.trim()}` } }));
    });
    return out;
  }

  function paper(p) {
    const isOpened = p.key === unfolded;
    const entry = button("", () => { unfolded = isOpened ? "" : p.key; draw(); }, { className: "entry", attrs: { "aria-expanded": String(isOpened) } });
    entry.append(make("span", { className: "meta paper" }, make("span", { className: "title", textContent: nameOf(p) }),
      p.rows.length ? make("span", { className: "times", textContent: `${p.rows.length}×`, title: `Cited ${some(p.rows.length, "time")}` }) : null),
      ...(hasAuthor(p) ? [make("span", { className: "meta", textContent: p.title })] : []), ...remarks(p));
    if (!isOpened) return entryOf(p.key, "", entry);
    const links = p.id ? [link("Open paper", () => actions.openPaper(p.id)),
      ...(can().write ? [link("Cite again", () => actions.cite(p.id), { title: "Where the cursor is in the text" })] : [])] : [];
    return entryOf(p.key, "chosen", entry, ...placesOf(p), links.length ? make("div", { className: "links" }, ...links) : null);
  }

  // `anew`: the list is another one now, and starts at its top.
  function draw({ anew = false } = {}) {
    for (const [name, b] of Object.entries(views)) b.setAttribute("aria-pressed", String(name === view));
    if (!seen) { list.replaceChildren(); return; }
    const { citations, markers, papers, look: n } = seen.counts;
    counts.textContent = [citations ? `${some(citations, "citation")} of ${some(papers, "paper")}` : "", markers ? some(markers, "text marker") : ""].filter(Boolean).join(", ");
    drawWaiting();
    if (!n) look = false;
    looks.hidden = !n;
    looks.textContent = `${n} ${n === 1 ? "needs" : "need"} a look`;
    looks.setAttribute("aria-pressed", String(look));
    const found = sift(seen, { text: field.value, look });
    const lines = view === "text" ? inOrder(found.rows) : found.papers.map(paper);
    if (!lines.length) {
      lines.push(make("li", { className: "empty", textContent: seen.rows.length || seen.papers.length ? "Nothing found."
        : "No citations in this document yet. Cite on the Florilegium tab puts the first one in." }));
    }
    const key = document.activeElement;                // the button with the keyboard, if it is one of the list's
    const holder = key && key.place !== undefined && isHere() ? key.closest("li") : null;
    const at = list.scrollTop;
    const top = anew ? null : entries().find((li) => li.offsetTop + li.offsetHeight > at + list.offsetTop);
    const from = top && top.offsetTop;
    list.replaceChildren(...lines);
    const same = top && entryFor(top.standsFor);
    list.scrollTop = anew ? 0 : at + (same ? same.offsetTop - from : 0);
    const now = holder && entryFor(holder.standsFor);
    if (now) { const all = now.querySelectorAll("button"); (all[key.place] || all[0]).focus({ preventScroll: true }); }
  }
  // "Number as you go": what the next Update does.
  function drawWaiting() {
    const { citations = 0, list: isListDue = false } = (can().write && seen.waiting) || {};
    wait.hidden = !citations && !isListDue;
    if (wait.hidden) { wait.replaceChildren(); return; }
    const what = [citations ? some(citations, "citation") : "", isListDue ? "the reference list" : ""].filter(Boolean).join(" and ");
    const text = `${what[0].toUpperCase()}${what.slice(1)} ${citations > 1 || (citations && isListDue) ? "wait" : "waits"} for Update.`;
    if (wait.firstChild && wait.firstChild.textContent === text) return;                   // the keyboard may be on one of its buttons
    wait.replaceChildren(make("span", { textContent: text }), link("Update", () => actions.update()), link("Update and Save", () => actions.updateAndSave()));
  }
  // Whether the panel has the keyboard, and not the text: then it may be moved about in here.
  const isHere = () => !document.hasFocus || document.hasFocus();

  function showChosen() {
    const entry = view === "text" && chosen && list.querySelector("li.chosen");
    if (entry) entry.scrollIntoView({ block: "nearest" });
  }
  function choose(row) {
    if (row === chosen) return;
    chosen = row;
    draw();
    showChosen();
  }
  async function go(row) {
    say("");
    try { await actions.show(row); under = null; choose(again(row)); } catch (err) { say(err.message); changed(); }
  }

  // ---------------------------------------------------------------- keeping up with the document
  async function read(anew) {
    if (!isOpen) return;
    if (reading) { next = anew ? "now" : next || "later"; return; }
    reading = true;
    [isDue, next] = [false, null];
    const start = clock();
    let isFailed = false;
    if (!seen) counts.textContent = "Reading the citations…";
    try {
      const now = await load({ again: anew });
      took = now.took === undefined ? clock() - start : now.took;    // without the wait for an update that was running
      if (!isTheSame(seen, now)) {
        const was = chosen;
        seen = now;
        chosen = (was && again(was)) || (under && rowOf(seen.rows, under, null)) || null;
        if (!paperOf(unfolded)) unfolded = "";
        draw();
      }
      say("");
    } catch (err) {
      isFailed = true;                                 // Word is busy, perhaps: it is tried again, more and more seldom
      say(`The citations couldn't be read. ${err.message}`);
      if (!seen) counts.textContent = "";
      took = clock() - start;
    }
    pause = Math.min(LONGEST, Math.max(isFailed ? 2 * pause : QUIET, 4 * took));
    reading = false;
    if (next === "now") await read(true); else if (next || isFailed) changed();
  }
  // Something in the document changed: it is read again once nothing has changed for a moment.
  function changed() {
    if (!isOpen) return;
    isDue = true;
    forget(timer);
    timer = later(() => read(false), pause);
  }

  return {
    get isOpen() { return isOpen; },
    async open() {
      if (isOpen) return;
      isOpen = true;
      const { read: readable, why } = can();
      if (!readable) { say(why); return; }
      await read(true);
    },
    close() { isOpen = false; forget(timer); },
    changed,
    // A button changed something: nobody waits for the next moment of quiet then, and Florilegium may know more than before.
    async reread() {
      if (!isOpen || !can().read) return;
      forget(timer);
      isDue = true;
      await read(true);
    },
    isTouchedSince: (time) => touched >= time,
    times: () => (seen ? `the last look took ${took} ms, for ${seen.rows.length} places` : ""),      // for Details
    // The citation the cursor is in now ({raw, text}), or null.
    at(cite) { if (cite) under = cite; if (isOpen && seen && cite) choose(rowOf(seen.rows, cite, chosen)); },
  };
}

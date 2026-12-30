// The citations panel beside the text: every citation in the order of the text, or every paper with the places it is cited in. A
// click on a citation goes there. What it shows comes from overview.js; this file only draws it and keeps it up to date.
//
// It is the add-in's own page (host.html), which is out of sight otherwise. While it is out of sight nothing is read for it.
import { button, make } from "../shared/dom.js?v=0.8.0";
import { rowOf, sift } from "./overview.js?v=0.8.0";

const QUIET = 1500;                                    // ms without a change before the document is read again
const LONGEST = 30000;

const some = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const nameOf = (p) => p.line || p.title;

// `root`: where to draw; `load({again})`: overviewOf's result, `again` to ask Florilegium anew; `can()`: {read, write, why};
// `actions`: show(row), edit(row), openPaper(id), cite(id), each of which says itself what goes wrong.
export function createPanel({ root, load, can, actions, later = (f, ms) => setTimeout(f, ms), forget = clearTimeout, clock = Date.now }) {
  let isOpen = false;
  let seen = null;                                     // what overviewOf gave last
  let view = "text";                                   // or "papers"
  let look = false;                                    // only what needs a look
  let chosen = null;                                   // the row of the citation the cursor is in
  let unfolded = "";                                   // the key of the paper whose places are shown
  let timer = null;
  let reading = false;
  let stale = false;
  let pause = QUIET;
  let took = 0;

  // ---------------------------------------------------------------- the page
  const counts = make("p", { className: "hint", attrs: { "aria-live": "polite" } });
  const note = make("p", { className: "problem", hidden: true, attrs: { role: "status" } });
  const field = make("input", { type: "search", placeholder: "Search author, title or year", autocomplete: "off", spellcheck: false,
    attrs: { "aria-label": "Search the citations", autocorrect: "off", autocapitalize: "off" }, on: { input: () => draw() } });
  const views = { text: button("In order", () => turn("text")), papers: button("By paper", () => turn("papers")) };
  const looks = button("", () => { look = !look; draw(); }, { className: "look", hidden: true });
  const list = make("ul", { className: "list", on: { keydown: arrows } });
  root.replaceChildren(make("h1", { textContent: "Citations" }), counts, field,
    make("div", { className: "switch" }, make("div", { className: "views", attrs: { role: "group", "aria-label": "Order" } }, views.text, views.papers), looks),
    note, list);

  function turn(to) { view = to; draw(); }
  function say(text) { note.textContent = text; note.hidden = !text; }
  // The arrow keys go from one entry to the next.
  function arrows(e) {
    const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
    if (!step) return;
    const all = [...list.querySelectorAll("button.entry")];
    const next = all[all.indexOf(document.activeElement) + step];
    if (next) { e.preventDefault(); next.focus(); }
  }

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
        make("span", { className: "what", textContent: [nameOf(p), place, p.line ? p.title : ""].filter(Boolean).join(" · ") }),
        p.rows.length > 1 ? make("span", { className: "times", textContent: `${p.rows.length}×`, title: `Cited ${p.rows.length} times` }) : null)),
      ...remarks(row));
    const known = papers.filter(({ p }) => p.id);
    const links = !isChosen ? [] : [
      row.kind === "citation" && can().write ? link("Edit", () => actions.edit(row)) : null,
      ...known.map(({ p }) => link(known.length > 1 ? `Open ${nameOf(p)}` : "Open paper", () => actions.openPaper(p.id))),
    ].filter(Boolean);
    return make("li", { className: isChosen ? "chosen" : "" }, entry, links.length ? make("div", { className: "links" }, ...links) : null);
  }

  function inOrder(rows) {
    const out = [];
    let section = -1;
    for (const row of rows) {
      if (row.section !== section) {
        section = row.section;
        out.push(make("li", { className: "section", textContent: seen.sections[section].text }));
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
    const entry = button("", () => { unfolded = isOpened ? "" : p.key; draw(p.key); }, { className: "entry", attrs: { "aria-expanded": String(isOpened) } });
    entry.append(make("span", { className: "meta paper" }, make("span", { className: "title", textContent: nameOf(p) }),
      p.rows.length ? make("span", { className: "times", textContent: `${p.rows.length}×`, title: `Cited ${some(p.rows.length, "time")}` }) : null),
      ...(p.line ? [make("span", { className: "meta", textContent: p.title })] : []), ...remarks(p));
    if (!isOpened) return make("li", {}, entry);
    const links = p.id ? [link("Open paper", () => actions.openPaper(p.id)),
      ...(can().write ? [link("Cite again", () => actions.cite(p.id), { title: "Where the cursor is in the text" })] : [])] : [];
    return make("li", { className: "chosen" }, entry, ...placesOf(p), links.length ? make("div", { className: "links" }, ...links) : null);
  }

  // `focus`: the paper whose entry had the keyboard before.
  function draw(focus = "") {
    for (const [name, b] of Object.entries(views)) b.setAttribute("aria-pressed", String(name === view));
    if (!seen) { list.replaceChildren(); return; }
    const { citations, markers, papers, look: n } = seen.counts;
    counts.textContent = [citations || papers ? `${some(citations, "citation")} of ${some(papers, "paper")}` : "", markers ? some(markers, "text marker") : ""].filter(Boolean).join(", ");
    if (!n) look = false;
    looks.hidden = !n;
    looks.textContent = `${n} ${n === 1 ? "needs" : "need"} a look`;
    looks.setAttribute("aria-pressed", String(look));
    const found = sift(seen, { text: field.value, look });
    const entries = view === "text" ? inOrder(found.rows) : found.papers.map(paper);
    if (!entries.length) {
      entries.push(make("li", { className: "empty", textContent: seen.rows.length || seen.papers.length ? "Nothing found."
        : "No citations in this document yet. Cite on the Florilegium tab puts the first one in." }));
    }
    const at = list.scrollTop;
    list.replaceChildren(...entries);
    list.scrollTop = at;
    if (focus) { const i = found.papers.findIndex((p) => p.key === focus); if (entries[i]) entries[i].querySelector("button.entry").focus(); }
  }

  function choose(row) {
    if (row === chosen) return;
    chosen = row;
    draw();
    const entry = view === "text" && row && list.querySelector("li.chosen");
    if (entry) entry.scrollIntoView({ block: "nearest" });
  }
  async function go(row) {
    say("");
    try { await actions.show(row); choose(row); } catch (err) { say(err.message); changed(); }
  }

  // ---------------------------------------------------------------- keeping up with the document
  async function read(again) {
    if (!isOpen) return;
    if (reading) { stale = true; return; }
    reading = true;
    stale = false;
    const start = clock();
    if (!seen) counts.textContent = "Reading the citations…";
    try {
      const was = chosen;
      seen = await load({ again });
      chosen = rowOf(seen.rows, was, was && seen.rows.find((r) => r.kind === was.kind && r.index === was.index));
      if (!paperOf(unfolded)) unfolded = "";
      say("");
      draw();
    } catch (err) {
      say(`The citations couldn't be read. ${err.message}`);
      if (!seen) counts.textContent = "";
    }
    took = clock() - start;
    pause = Math.min(LONGEST, Math.max(QUIET, 4 * took));
    reading = false;
    if (stale) changed();
  }
  // Something in the document changed: it is read again once nothing has changed for a moment.
  function changed() {
    if (!isOpen) return;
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
    times: () => (seen ? `the last look took ${took} ms, for ${seen.rows.length} places` : ""),      // for Details
    // The citation the cursor is in now ({raw, text}), or null.
    at(cite) { if (isOpen && seen && cite) choose(rowOf(seen.rows, cite, chosen)); },
  };
}

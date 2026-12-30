// The citations panel: what it shows of a document (word/overview.js), its page (word/panel.js), and where the headings are
// (word/document.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import * as doc from "../word/document.js?v=0.8.0";
import { overviewOf, rowOf, sift } from "../word/overview.js?v=0.8.0";
import { createPanel } from "../word/panel.js?v=0.8.0";
import { EMPTY_LIST, ITEM_URI, citationCode, listCode } from "../word/zotero.js?v=0.8.0";
import { FakeWord } from "./word-fake.mjs";
import { installPage } from "./fake-dom.mjs";

const paper = (id, family, year, title) => ({ id, type: "article-journal", title, author: [{ family, given: "A." }], "container-title": "Test Journal",
  issued: { "date-parts": [[year]] } });
const items = Object.fromEntries([paper("RADAMS22222", "Adams", 2020, "Water in <i>porous</i> carbon"), paper("RBROWN22222", "Brown", 2019, "Soft gels"),
  paper("RMUELL22222", "Müller", 2001, "Swelling")].map((p) => [p.id, p]));
const [A, B, M] = Object.keys(items);
let n = 0;
// A citation as it stands in a document; `was` is the text it was given, `more` how each paper is cited.
const cite = (ids, text, { was = text, properties = {}, more = {} } = {}) => ({ text, code: citationCode({ citationID: `id${n += 1}`,
  properties: { plainCitation: was, noteIndex: 0, ...properties },
  citationItems: ids.map((id) => ({ id, uris: [ITEM_URI + id], itemData: items[id], ...more })) }) });
const list = (uncited = []) => ({ code: listCode({ ...EMPTY_LIST, uncited }), text: "Adams. Brown." });
const known = { items, retracted: [] };

const dissertation = () => new FakeWord().install()
  .paragraph(["Before any heading ", cite([A], "(Adams, 2020)"), "."])
  .paragraph("Introduction", "Heading 1")
  .paragraph(["Gels ", cite([B, A], "(Adams, 2020; Brown, 2019)"), " and [[flor: Müller 2001 #RMUELL22222, p. 4]] swell ", cite([B], "(Brown, 2019, p. 3)", { more: { locator: "3" } }), "."])
  .paragraph("Detail", "Heading 4")
  .paragraph("Empty chapter", "Heading 1")
  .paragraph("Methods", "Heading 2")
  .paragraph(["As before ", { note: ["In a note ", cite([A], "Adams, 2020"), "."] }, " and ", cite([A], "(2020)"), "."])
  .paragraph("References", "Heading 1").paragraph([list()]);

test("headings: how many citations and text markers stand in front of each", async () => {
  dissertation();
  const d = await doc.readDocument({ typed: true, headings: true });
  assert.deepEqual(d.sections, [
    { text: "Introduction", level: 1, citations: 1, markers: 0 }, { text: "Empty chapter", level: 1, citations: 3, markers: 1 },
    { text: "Methods", level: 2, citations: 3, markers: 1 }, { text: "References", level: 1, citations: 5, markers: 1 }]);
  assert.deepEqual((await doc.readDocument({ typed: true })).sections, []);
});

test("a Word that doesn't tell the headings, or can't search: the citations are read all the same", async () => {
  const word = dissertation();
  word.refuseOutline = true;
  const d = await doc.readDocument({ typed: true, headings: true });
  assert.deepEqual([d.citations.length, d.markers.length, d.sections], [5, 1, []]);
  word.refuseSearch = true;
  const e = await doc.readDocument({ typed: true, headings: true });
  assert.deepEqual([e.citations.length, e.markers.length, Boolean(e.markerProblem)], [5, 0, true]);
});

test("the overview: every citation in the order of the text, under its heading, with its papers", async () => {
  dissertation();
  const o = overviewOf(await doc.readDocument({ typed: true, headings: true }), known);
  const under = (i) => (i < 0 ? "" : o.sections[i].text);
  assert.deepEqual(o.rows.map((r) => [r.kind, r.text, under(r.section), r.notes.join()]), [
    ["citation", "(Adams, 2020)", "", ""], ["citation", "(Adams, 2020; Brown, 2019)", "Introduction", ""],
    ["marker", "Müller 2001, p. 4", "Introduction", "Text until you click Update"], ["citation", "(Brown, 2019, p. 3)", "Introduction", ""],
    ["citation", "Adams, 2020", "Methods", ""], ["citation", "(2020)", "Methods", ""]]);
  assert.deepEqual(o.rows.map((r) => r.papers.map((p) => p.place).join("; ")), ["", "; ", "p. 4", "p. 3", "", ""]);
  assert.deepEqual(o.papers.map((p) => [p.line, p.title, p.rows]), [["Adams 2020", "Water in porous carbon", [0, 1, 4, 5]],
    ["Brown 2019", "Soft gels", [1, 3]], ["Müller 2001", "Swelling", [2]]]);
  assert.deepEqual(o.counts, { citations: 5, markers: 1, papers: 3, look: 0 });
});

test("the overview says what needs a look, and what isn't in the library", async () => {
  new FakeWord().install().paragraph(["a ", cite([A], "(Adams 2020!)", { was: "(Adams, 2020)" }), cite([B], "(Brown, my way)", { was: "x", properties: { dontUpdate: true } }),
    cite([M], "[?]"), { code: " ADDIN ZOTERO_ITEM CSL_CITATION {broken ", text: "(?)" }, " [[flor: Ng 1999 #RNGNGNG2222]] [[flor: nobody]]"])
    .paragraph([list([[`${ITEM_URI}RSMITH22222`]])]);
  const d = await doc.readDocument({ typed: true, headings: true });
  const { [M]: _, ...others } = items;
  const o = overviewOf(d, { items: others, retracted: [B] });
  assert.deepEqual(o.rows.map((r) => [r.problems.join(), r.notes.join()]), [["You changed this text by hand", ""], ["Retracted", "Keeps your own text"],
    ["Not finished: click Update", ""], ["Can't be read: its data can't be read", ""],
    ["A paper in this text marker isn't in your library", ""], ["A paper in this text marker has no ID", ""]]);
  assert.equal(o.counts.look, 6);
  assert.deepEqual(o.papers.map((p) => [p.line || p.title, p.id, p.notes.join()]), [["(no title)", null, "Only in the reference list,Not in your library"],
    ["Adams 2020", A, ""], ["Brown 2019", B, ""], ["Müller 2001", null, "Not in your library"]]);
  // With Florilegium closed nothing is said about the library, and a text marker's paper goes by the name in the marker.
  assert.deepEqual(overviewOf(d, null).papers.map((p) => [p.line || p.title, p.notes.join()]), [["(no title)", "Only in the reference list"],
    ["Adams 2020", ""], ["Brown 2019", ""], ["Müller 2001", ""], ["Ng 1999", ""]]);
});

test("search: every word, in the citation or its papers, whatever the accents; and only what needs a look", async () => {
  dissertation();
  const o = overviewOf(await doc.readDocument({ typed: true, headings: true }), { items, retracted: [M] });
  const texts = (what) => sift(o, what).rows.map((r) => r.text);
  assert.deepEqual(texts({ text: "muller swell" }), ["Müller 2001, p. 4"]);
  assert.deepEqual(texts({ text: "SOFT 2019" }), ["(Adams, 2020; Brown, 2019)", "(Brown, 2019, p. 3)"]);
  assert.deepEqual(texts({ text: "p. 3" }), ["(Brown, 2019, p. 3)"]);
  assert.deepEqual(texts({ text: "adams swelling" }), []);
  assert.deepEqual(texts({ look: true }), ["Müller 2001, p. 4"]);
  assert.deepEqual(sift(o, { text: "test journal" }).papers.length, 3);
  assert.deepEqual(sift(o, { look: true }).papers.map((p) => p.line), ["Müller 2001"]);
});

test("the citation at the cursor: a copy that was chosen stays chosen", () => {
  const rows = [0, 1, 2].map((index) => ({ kind: "citation", index, raw: "x", text: "(A)" }));
  assert.equal(rowOf(rows, { raw: "x", text: "(A)" }), rows[0]);
  assert.equal(rowOf(rows, { raw: "x", text: "(A)" }, rows[2]), rows[2]);
  assert.equal(rowOf(rows, { raw: "y", text: "(A)" }), null);
  assert.equal(rowOf(rows, null), null);
});

test("a click shows the citation, also the second of two copies, a text marker, and one in a footnote", async () => {
  const same = cite([A], "(Adams, 2020)");
  const word = new FakeWord().install().paragraph(["a ", same, " b ", { ...same }, " [[flor: Brown 2019 #RBROWN22222]] c", { note: [cite([B], "Brown")] }]);
  const chosen = () => { const { story, a, b } = word.selection; return story.text(story.at(a), story.at(b)); };
  const d = await doc.readDocument({ typed: true });
  await doc.showCitation({ ...d.citations[1], index: 1 });
  assert.deepEqual([word.body.text(0, word.body.at(word.selection.a)), chosen()], ["a (Adams, 2020) b ", "(Adams, 2020)"]);
  await doc.showCitation({ ...d.citations[2], index: 0 });       // it moved since
  assert.equal(chosen(), "Brown");
  await doc.showMarker({ text: "[[flor: Brown 2019 #RBROWN22222]]", index: 0 });
  assert.equal(chosen(), "[[flor: Brown 2019 #RBROWN22222]]");
  await assert.rejects(doc.showMarker({ text: "[[flor: gone #RBROWN22222]]" }), /isn't there anymore/);
});

test("the citation at the cursor is found without reading the whole document, and nothing there is no error", async () => {
  const word = dissertation();
  word.cursorIn(word.fields[1]);
  assert.equal((await doc.citationHere()).text, "(Adams, 2020; Brown, 2019)");
  word.cursor("Methods");
  assert.equal(await doc.citationHere(), null);
  word.selection = null;
  assert.equal(await doc.citationHere(), null);
});

// ------------------------------------------------------------------ its page
function setUp({ can = { read: true, write: true, why: "" }, retracted = [] } = {}) {
  const page = installPage("view");
  const said = [];
  const waiting = [];
  const actions = Object.fromEntries(["show", "edit", "openPaper", "cite"].map((name) => [name, async (x) => { said.push([name, x.text || x]); }]));
  const loads = [];
  const t = { page, said, loads, actions, fail: "" };
  t.panel = createPanel({ root: page, can: () => can, actions, later: (f, ms) => { waiting.push({ f, ms }); return f; },
    forget: (id) => { waiting.splice(0, waiting.length, ...waiting.filter((w) => w.f !== id)); },
    load: async (how) => { loads.push(how.again); if (t.fail) throw new Error(t.fail); return overviewOf(await doc.readDocument({ typed: true, headings: true }), { items, retracted }); } });
  t.ring = () => Promise.all(waiting.splice(0).map((w) => w.f()));
  t.waiting = waiting;
  t.list = () => page.querySelector(".list").lines();
  return t;
}

test("the panel lists the citations under their headings; a click goes there, and then it can be edited", async () => {
  dissertation();
  const { page, panel, said, list: rows } = setUp();
  assert.equal(rows().length, 0);
  await panel.open();
  assert.match(page.textContent, /5 citations of 3 papers, 1 text marker/);
  assert.deepEqual(rows().slice(0, 4), ["(Adams, 2020) | Adams 2020 · Water in porous carbon | 4×", "Introduction",
    "(Adams, 2020; Brown, 2019) | Brown 2019 · Soft gels | 2× | Adams 2020 · Water in porous carbon | 4×",
    "Müller 2001, p. 4 | Müller 2001 · p. 4 · Swelling | Text until you click Update"]);
  assert.equal(rows().filter((r) => r === "Empty chapter").length, 0);
  await page.querySelectorAll("button.entry")[1].tell("click");
  assert.match(rows()[2], /Edit \| Open Brown 2019 \| Open Adams 2020$/);
  await page.click("Edit");
  await page.click("Open Adams 2020");
  assert.deepEqual(said, [["show", "(Adams, 2020; Brown, 2019)"], ["edit", "(Adams, 2020; Brown, 2019)"], ["openPaper", A]]);
});

test("by paper: how often each is cited, where, and a way to cite it again", async () => {
  dissertation();
  const { page, panel, said, list: rows } = setUp();
  await panel.open();
  await page.click("By paper");
  assert.deepEqual(rows(), ["Adams 2020 | 4× | Water in porous carbon", "Brown 2019 | 2× | Soft gels", "Müller 2001 | 1× | Swelling"]);
  await page.querySelectorAll("button.entry")[0].tell("click");
  assert.equal(rows()[0], "Adams 2020 | 4× | Water in porous carbon | At the start | 1 | Introduction | 2 | Methods | 3 | 4 | Open paper | Cite again");
  assert.equal(document.activeElement, page.querySelectorAll("button.entry")[0]);
  await page.click("4");
  await page.click("Cite again");
  assert.deepEqual(said, [["show", "(2020)"], ["cite", A]]);
});

test("search and what needs a look; the arrow keys go through the list", async () => {
  dissertation();
  const { page, panel, list: rows } = setUp({ retracted: [M] });
  await panel.open();
  await page.click("1 needs a look");
  assert.deepEqual(rows(), ["Introduction", "Müller 2001, p. 4 | Müller 2001 · p. 4 · Swelling | Retracted | Text until you click Update"]);
  await page.click("1 needs a look");
  const field = page.querySelector("input");
  field.value = "nobody";
  await field.tell("input");
  assert.deepEqual(rows(), ["Nothing found."]);
  field.value = "brown";
  await field.tell("input");
  const entries = page.querySelectorAll("button.entry");
  entries[0].focus();
  await page.querySelector(".list").tell("keydown", { key: "ArrowDown" });
  assert.equal(document.activeElement, entries[1]);
  await page.querySelector(".list").tell("keydown", { key: "ArrowDown" });
  assert.equal(document.activeElement, entries[1]);
});

test("it follows the document a moment after a change, keeps what was chosen, and does nothing once it is closed", async () => {
  const word = dissertation();
  const t = setUp();
  t.panel.changed();
  assert.equal(t.waiting.length, 0);
  await t.panel.open();
  t.panel.at(await (word.cursorIn(word.fields[1]), doc.citationHere()));
  assert.match(t.page.lines(".chosen")[0], /^\(Adams, 2020; Brown, 2019\)/);
  word.body.nodes.splice(0, word.body.find("(Adams, 2020).") + 1);  // the first paragraph's text goes, with its citation
  t.panel.changed();
  t.panel.changed();
  assert.equal(t.waiting.length, 1);
  await t.ring();
  assert.match(t.page.textContent, /4 citations of 3 papers/);
  assert.match(t.page.lines(".chosen")[0], /^\(Adams, 2020; Brown, 2019\)/);
  assert.deepEqual(t.loads, [true, false]);
  t.panel.changed();
  t.panel.close();
  assert.equal(t.waiting.length, 0);
});

test("what goes wrong is said, and the list stays", async () => {
  dissertation();
  const t = setUp();
  await t.panel.open();
  const before = t.list();
  t.fail = "Word is busy.";
  t.panel.changed();
  await t.ring();
  assert.match(t.page.querySelector(".problem").textContent, /couldn't be read\. Word is busy\./);
  assert.deepEqual(t.list(), before);
  t.fail = "";
  t.actions.show = async () => { throw new Error("That citation isn't there anymore."); };
  await t.page.querySelectorAll("button.entry")[0].tell("click");
  assert.match(t.page.querySelector(".problem").textContent, /isn't there anymore/);
  await t.ring();                                      // it looks again by itself
  assert.equal(t.page.querySelector(".problem").hidden, true);
});

test("Word for the web only reads; a Word that is too old says why", async () => {
  dissertation();
  const web = setUp({ can: { read: true, write: false, why: "no" } });
  await web.panel.open();
  await web.page.querySelectorAll("button.entry")[0].tell("click");
  assert.match(web.list()[0], /4× \| Open paper$/);
  const old = setUp({ can: { read: false, write: false, why: "This Word is too old." } });
  await old.panel.open();
  assert.equal(old.page.querySelector(".problem").textContent, "This Word is too old.");
  assert.deepEqual(old.loads, []);
});

test("a document without citations says how to start", async () => {
  new FakeWord().install().paragraph("Nothing yet.");
  const { panel, list: rows } = setUp();
  await panel.open();
  assert.match(rows()[0], /No citations in this document yet/);
});

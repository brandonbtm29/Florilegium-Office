// The citations panel: what it shows of a document (word/overview.js), its page (word/panel.js), and where the headings are
// (word/document.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import * as doc from "../word/document.js?v=0.8.0";
import { overviewOf, rowAgain, rowOf, sift } from "../word/overview.js?v=0.8.0";
import { createPanel } from "../word/panel.js?v=0.8.0";
import { createOurs } from "../word/plan.js?v=0.8.0";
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
  assert.deepEqual(o.counts, { citations: 5, markers: 1, papers: 2, look: 0 });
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

test("a paper that is only in the list counts for no citation, and is listed once when a text marker names it too", async () => {
  new FakeWord().install().paragraph(["a ", cite([A], "(Adams, 2020)"), " [[flor: Brown 2019 #RBROWN22222]]"])
    .paragraph([list([[ITEM_URI + B], [ITEM_URI + M]])]);
  const o = overviewOf(await doc.readDocument({ typed: true, headings: true }), known);
  assert.deepEqual(o.counts, { citations: 1, markers: 1, papers: 1, look: 0 });
  assert.deepEqual(o.papers.map((p) => [p.line || p.id, p.rows.length, p.notes.join()]), [["Adams 2020", 1, ""], ["Brown 2019", 1, ""],
    ["Müller 2001", 0, "Only in the reference list"]]);
});

test("what Update won't turn into a citation, and what an Undo has left halfway, needs a look", () => {
  const c = cite([A], "(Adams, 2020)");
  const ours = createOurs();
  const id = JSON.parse(c.code.slice(c.code.indexOf("{"))).citationID;
  ours.learn([{ runs: [{ text: "(Adams, 2020)" }], before: [{ text: "1" }], was: id, data: { citationID: id } }]);
  const citations = [c.text, "1", "[[flor: Adams 2020 #RADAMS22222]]", "mine"].map((text) => ({ raw: c.code, text }));
  const markers = ["", "holds", "isTracked", "inList", "isHalfway"].map((what) => ({ text: "[[flor: Adams 2020 #RADAMS22222]]", before: 4, twin: "", [what]: true }));
  const { rows } = overviewOf({ citations, lists: [], extras: {}, markers }, known, ours);
  assert.deepEqual(rows.map((r) => r.problems.join()), ["", "Not finished: click Update", "Not finished: click Update", "You changed this text by hand", "",
    "There is a citation, a link, another field, a note or a picture in it, so it stays text", "It has tracked changes, so it stays text",
    "It stands in the reference list, which Update writes anew: put it in the text", "Not finished: click Update"]);
});

test("the same place again after it moved, got another number or was edited", () => {
  const row = (index, more) => ({ kind: "citation", index, raw: `r${index}`, text: `<${index}>`, citationID: `c${index}`, papers: [{ key: "a" }], ...more });
  const was = row(1);
  const now = (...rows) => rows.indexOf(rowAgain(rows, was));
  assert.equal(now(row(0), row(2), row(3, { raw: "r1", text: "<1>" })), 2);
  assert.equal(now(row(0), row(1, { raw: "new", citationID: "x" }), row(2, { citationID: "c1" })), 2);
  assert.equal(now(row(0), row(1, { raw: "new", citationID: "new", text: "<1, p. 7>", papers: [{ key: "a" }, { key: "b" }] })), 1);
  assert.equal(now(row(0), row(1, { raw: "new", citationID: "new", papers: [{ key: "b" }] })), -1);
  assert.equal(rowAgain([row(0)], null), null);
  const marker = (index, text) => ({ kind: "marker", index, raw: "", text, marker: text, papers: [] });
  const marks = [marker(0, "x"), marker(1, "y"), marker(2, "x")];
  assert.equal(rowAgain(marks, marker(3, "x")), marks[2]);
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
  const actions = Object.fromEntries(["show", "edit", "openPaper", "cite", "update", "updateAndSave"].map((name) => (
    [name, async (x = "") => { said.push([name, x.text || x]); }])));
  const loads = [];
  const t = { page, said, loads, actions, fail: "", due: null };
  t.panel = createPanel({ root: page, can: () => can, actions, later: (f, ms) => { waiting.push({ f, ms }); return f; },
    forget: (id) => { waiting.splice(0, waiting.length, ...waiting.filter((w) => w.f !== id)); },
    load: async (how) => { loads.push(how.again); if (t.fail) throw new Error(t.fail); return { ...overviewOf(await doc.readDocument({ typed: true, headings: true }), { items, retracted }), waiting: t.due }; } });
  t.keyboard = page.page;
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
  assert.match(page.textContent, /5 citations of 2 papers, 1 text marker/);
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
  page.querySelectorAll("button.entry")[0].focus();
  await page.querySelectorAll("button.entry")[0].tell("click");
  assert.equal(rows()[0], "Adams 2020 | 4× | Water in porous carbon | At the start | 1 | Introduction | 2 | Methods | 3 | 4 | Open paper | Cite again");
  assert.equal(document.activeElement, page.querySelectorAll("button.entry")[0]);
  await page.click("4");
  await page.click("Cite again");
  assert.deepEqual(said, [["show", "(2020)"], ["cite", A]]);
});

test("that Word keeps an open panel in the file is said until the person has read it on this computer", async () => {
  dissertation();
  const line = (t) => { const p = t.page.querySelector(".foot"); return p.hidden ? "" : p.textContent; };
  const first = setUp();
  await first.panel.open();
  assert.match(line(first), /^Close this panel before the last save\..*no longer available.*Got it$/);
  await first.page.click("Got it");
  assert.equal(line(first), "");
  assert.notEqual(line(setUp()), "", "nowhere to remember it: it is said again");
  const kept = new Map();
  globalThis.localStorage = { getItem: (k) => kept.get(k) ?? null, setItem: (k, v) => kept.set(k, v) };
  try {
    await setUp().page.click("Got it");
    assert.equal(line(setUp()), "");
  } finally { delete globalThis.localStorage; }
});

test("what waits for Update is said, with the buttons for it, and goes when nothing waits", async () => {
  dissertation();
  const t = setUp();
  const line = () => { const p = t.page.querySelector(".wait"); return p.hidden ? "" : p.textContent; };
  await t.panel.open();
  assert.equal(line(), "");
  for (const [due, text] of [[{ citations: 12, list: true }, "12 citations and the reference list wait for Update."], [{ citations: 1, list: false }, "1 citation waits for Update."],
    [{ citations: 0, list: true }, "The reference list waits for Update."]]) {
    t.due = due;
    await t.panel.reread();
    assert.equal(line(), `${text}UpdateUpdate and Save`);
  }
  await t.page.click("Update");
  await t.page.click("Update and Save");
  assert.deepEqual(t.said, [["update", ""], ["updateAndSave", ""]]);
  t.due = { citations: 0, list: false };
  await t.panel.reread();
  assert.equal(line(), "");
  const web = setUp({ can: { read: true, write: false, why: "" } });
  web.due = { citations: 2, list: true };
  await web.panel.open();
  assert.equal(web.page.querySelector(".wait").hidden, true);
});

test("a paper without an author goes by its title, not by its year alone", async () => {
  items.RREPORT222 = { ...paper("RREPORT222", "", 2004, "Carbon handbook"), author: [] };
  new FakeWord().install().paragraph(["See ", cite([B, "RREPORT222"], "(Brown, 2019; Carbon handbook, 2004)"), "."]);
  const { page, panel, list: rows } = setUp();
  await panel.open();
  assert.deepEqual(rows(), ["(Brown, 2019; Carbon handbook, 2004) | Brown 2019 · Soft gels | Carbon handbook · 2004"]);
  await page.querySelectorAll("button.entry")[0].tell("click");
  assert.match(rows()[0], /Open Brown 2019 \| Open Carbon handbook$/);
  await page.click("By paper");
  assert.deepEqual(rows(), ["Brown 2019 | 1× | Soft gels", "Carbon handbook · 2004 | 1×"]);
  delete items.RREPORT222;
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
  assert.match(t.page.textContent, /4 citations of 2 papers/);
  assert.match(t.page.lines(".chosen")[0], /^\(Adams, 2020; Brown, 2019\)/);
  assert.deepEqual(t.loads, [true, false]);
  t.panel.changed();
  t.panel.close();
  assert.equal(t.waiting.length, 0);
});

test("an unfolded paper stays unfolded when others are cited in front of it, and Cite again cites that one", async () => {
  const word = dissertation();
  const t = setUp();
  await t.panel.open();
  await t.page.click("By paper");
  await t.page.querySelectorAll("button.entry")[1].tell("click");
  const { nodes } = word.body;
  const end = nodes.length;
  word.paragraph(["More ", cite([B], "(Brown, 2019)"), "."]);
  nodes.unshift(...nodes.splice(end));                 // now Brown is the first one cited
  await t.panel.reread();
  assert.match(t.list()[1], /^Brown 2019 \| 3× .*Cite again$/);
  assert.ok(!/Cite again/.test(t.list()[0]));
  await t.page.click("Cite again");
  assert.deepEqual(t.said, [["cite", B]]);
});

test("after a button it reads at once and asks Florilegium; nothing is drawn again if nothing is different", async () => {
  const word = dissertation();
  const t = setUp();
  await t.panel.open();
  const first = t.page.querySelector("li");
  t.panel.changed();
  await t.panel.reread();
  assert.deepEqual([t.loads, t.waiting.length], [[true, true], 0]);
  assert.equal(t.page.querySelector("li"), first);
  word.body.nodes.splice(0, word.body.find("(Adams, 2020).") + 1);
  const both = [t.panel.reread(), t.panel.reread()];   // the second one comes while it reads
  await Promise.all(both);
  assert.deepEqual(t.loads, [true, true, true, true]);
  assert.notEqual(t.page.querySelector("li"), first);
  t.panel.close();
  await t.panel.reread();
  assert.equal(t.loads.length, 4);
});

test("an entry clicked while the panel reads is marked all the same; one that was edited, and a text marker, stay marked", async () => {
  const word = dissertation();
  const t = setUp();
  await t.panel.open();
  let go;
  t.actions.show = () => new Promise((r) => { go = r; });
  const click = t.page.querySelectorAll("button.entry")[1].tell("click");
  word.body.nodes.splice(0, word.body.find("(Adams, 2020).") + 1);
  await t.panel.reread();
  go();
  await click;
  assert.match(t.page.lines(".chosen")[0], /^\(Adams, 2020; Brown, 2019\)/);
  const f = word.body.fields()[0];                     // edited: another ID, another text
  f.code = cite([B, A], "(Adams, 2020, p. 7)").code;
  word.body.nodes.splice(word.body.find("; Brown, 2019") - "; Brown, 2019".length + 1, "; Brown, 2019".length);
  await t.panel.reread();
  assert.match(t.page.lines(".chosen")[0], /^\(Adams, 2020\)/);
  const marker = t.page.querySelectorAll("button.entry")[1].tell("click");
  go();
  await marker;
  word.paragraph("One more line.");
  await t.panel.reread();
  assert.match(t.page.lines(".chosen")[0], /^Müller 2001, p. 4/);
});

test("the keyboard stays where it was when the list is drawn again, and goes on from a link; not while the text has it", async () => {
  dissertation();
  const t = setUp();
  await t.panel.open();
  const all = () => t.page.querySelectorAll("button.entry");
  const press = (key) => t.page.querySelector(".list").tell("keydown", { key });
  all()[1].focus();
  await all()[1].tell("click");
  assert.equal(document.activeElement, all()[1]);
  await press("ArrowDown");
  assert.equal(document.activeElement, all()[2]);
  t.page.querySelectorAll("button.link")[0].focus();   // Edit, below the second one
  await press("ArrowDown");
  assert.equal(document.activeElement, all()[2]);
  all()[0].focus();
  t.keyboard.hasFocus = false;                         // the person has clicked in the text since
  await all()[0].tell("click");
  assert.notEqual(document.activeElement, all()[0]);
});

test("a search and the other view start at the top; otherwise the list stays where it was scrolled to", async () => {
  dissertation();
  const t = setUp();
  await t.panel.open();
  const place = t.page.querySelector(".list");
  place.scrollTop = 500;
  await t.page.querySelectorAll("button.entry")[1].tell("click");
  assert.equal(place.scrollTop, 500);
  t.page.querySelector("input").value = "brown";
  await t.page.querySelector("input").tell("input");
  assert.equal(place.scrollTop, 0);
  place.scrollTop = 500;
  await t.page.click("By paper");
  assert.equal(place.scrollTop, 0);
});

test("the list doesn't jump back to the entry clicked last when it is drawn again", async () => {
  const word = dissertation();
  const t = setUp();
  await t.panel.open();
  const place = t.page.querySelector(".list");
  t.page.querySelectorAll("button.entry")[0].focus();
  await t.page.querySelectorAll("button.entry")[0].tell("click");
  place.scrollTop = 500;
  word.paragraph(["One more ", cite([B], "(Brown, 2019)")]);
  t.panel.changed();
  await t.ring();
  assert.equal(document.activeElement, t.page.querySelectorAll("button.entry")[0]);
  assert.equal(place.scrollTop, 500);
});

test("the mark on the citation the cursor is in comes back when that citation has changed", async () => {
  const word = dissertation();
  const t = setUp();
  await t.panel.open();
  const f = word.fields[3];
  word.cursorIn(f);
  t.panel.at(await doc.citationHere());
  assert.match(t.page.lines(".chosen")[0], /^\(2020\)/);
  f.code = citationCode({ ...JSON.parse(f.code.slice(f.code.indexOf("{"), f.code.lastIndexOf("}") + 1)), citationID: "another1" });
  t.panel.at(await doc.citationHere());                // the list doesn't know it yet
  assert.deepEqual(t.page.lines(".chosen"), []);
  t.panel.changed();
  await t.ring();
  assert.match(t.page.lines(".chosen")[0], /^\(2020\)/);
});

test("Word is busy when the panel opens: it tries again by itself, more and more seldom", async () => {
  dissertation();
  const t = setUp();
  t.fail = "Word is busy.";
  await t.panel.open();
  assert.equal(t.list().length, 0);
  const pauses = [];
  for (let i = 0; i < 8; i += 1) { pauses.push(t.waiting[0].ms); await t.ring(); }
  assert.ok(pauses[1] > pauses[0] && pauses.at(-1) === pauses.at(-2), pauses.join());
  t.fail = "";
  await t.ring();
  assert.match(t.page.textContent, /5 citations of 2 papers/);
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

// Every button of the Florilegium tab in Word (word/host.js), against the stand-ins for Word, Office and Florilegium.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { installFlorilegium, installOffice } from "./fake-office.mjs";
import { FakeWord, shown } from "./word-fake.mjs";
import { installPage } from "./fake-dom.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const paper = (id, family, year) => ({ id, type: "article-journal", title: `Paper ${id}`, author: [{ family, given: "A." }],
  "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] } });
const papers = Object.fromEntries([paper("RADAMS22222", "Adams", 2020), paper("RBROWN22222", "Brown", 2019)].map((p) => [p.id, p]));
const [A, B] = Object.keys(papers);
const styles = { nature: read("./fixtures/nature.csl"), apa: read("./fixtures/apa.csl") };

let word;
let office;
let flor;
let round = 0;
beforeEach(async () => {
  word = new FakeWord().install();
  office = installOffice();
  flor = installFlorilegium({ papers, styles });
  console.error = () => {};
  await import(`../word/host.js?test=${round++}`);      // the page starts anew
  word.paragraph("Carbon sorbs it. Gels do too.").paragraph("");
  word.cursor("sorbs it");
});
const problemOf = (w) => w.data.lines.map((l) => l.text).join(" ");

test("the page hides itself, and no button but its own opens the panel", async () => {
  assert.equal(office.hidden, 1);
  for (const name of Object.keys(office.buttons).filter((b) => b !== "citationsPanel")) await office.click(name);
  assert.equal(office.opened, 0);
});

test("Insert Citation: a window to choose in; it goes when the citation is in the text", async () => {
  const w = await office.click("insertCitation");
  assert.deepEqual([w.view, w.data.base], ["cite", "https://127.0.0.1:23121"]);
  await w.press("insert", [A]);
  assert.equal(word.text(), "Carbon sorbs it1. Gels do too.\r\r");
  assert.equal(office.window, null);
  word.cursorIn(word.fields[0]);
  await office.click("insertCitation");
  await office.window.press("insert", [B]);
  assert.match(office.window.answer.error, /cursor is inside a citation/);
  assert.equal(word.fields.length, 1);
});

test("Insert Citation without Florilegium: the window says so, and tries again", async () => {
  flor.running = false;
  const w = await office.click("insertCitation");
  assert.equal(w.data.base, null);
  assert.match(w.data.hint, /Word for Mac connects securely/);
  flor.running = true;
  await w.press("connect");
  assert.equal(w.answer.value.base, "https://127.0.0.1:23121");
});

test("Insert Selected Citation(s): no window at all, unless nothing is selected", async () => {
  await office.click("insertSelected");
  assert.match(problemOf(office.window), /Nothing is selected in Florilegium/);
  flor.selected = [B, A];
  assert.equal(await office.click("insertSelected"), null);
  assert.equal(word.text(), "Carbon sorbs it1,2. Gels do too.\r\r");
});

test("styles, update and bibliography work without a window when all goes well", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  assert.equal(await office.click("styleApa"), null);
  assert.equal(word.text(), "Carbon sorbs it(Adams, 2020). Gels do too.\r\r");
  await office.click("styleAcs");
  assert.match(problemOf(office.window), /isn't installed/);
  const { nodes } = word.body;
  word.selection = word.body.range(nodes.length - 1, nodes.length - 1);
  assert.equal(await office.click("insertBibliography"), null);
  assert.match(word.text(), /Adams, A\. \(2020\)\. Paper RADAMS22222\./);
  assert.equal(await office.click("updateCitations"), null);
  assert.equal(await office.click("styleNature"), null);
  assert.equal(shown(word.fields[0]), "1");
});

test("More Styles: the installed ones and the document's own; choosing one changes the document", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  const w = await office.click("styleMore");
  assert.deepEqual([w.view, w.data.current, w.data.styles.map((s) => s.id)], ["style", "nature", ["apa", "nature"]]);
  await w.press("changeStyle", "apa");
  assert.equal(shown(word.fields[0]), "(Adams, 2020)");
  assert.equal(office.window, null);
});

test("Edit Citation: click in one first; the change is written", async () => {
  await office.click("editCitation");
  assert.match(problemOf(office.window), /Click in a citation in the text first/);
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("styleApa");
  word.cursorIn(word.fields[0]);
  const w = await office.click("editCitation");
  assert.deepEqual([w.view, w.data.model.items[0].title, w.data.locators[0]], ["edit", "Paper RADAMS22222", "page"]);
  Object.assign(w.data.model.items[0], { prefix: "see ", locator: "12" });
  await w.press("saveCitation", w.data.model);
  assert.equal(shown(word.fields[0]), "(see Adams, 2020, p. 12)");
});

test("Open Paper: the paper of the citation at the cursor, or else the library", async () => {
  assert.equal(await office.click("openPaper"), null);
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursorIn(word.fields[0]);
  assert.equal(await office.click("openPaper"), null);
  assert.deepEqual(flor.shown, ["", A]);

  word.cursor("do too");
  flor.selected = [A, B];
  await office.click("insertSelected");
  word.cursorIn(word.fields[1]);
  let w = await office.click("openPaper");
  assert.deepEqual([w.view, w.data.papers.map((p) => p.line)], ["pick", ["Adams · Test Journal", "Brown · Test Journal"]]);
  await w.press("showReference", B);
  assert.deepEqual(flor.shown, ["", A, B]);
  assert.equal(office.window, null);
  w = await office.click("goToFlorilegium");           // the tab from before 0.8.0: the library, also in a citation
  assert.deepEqual([w, flor.shown.at(-1)], [null, ""]);
  word.cursor("Carbon");
  flor.api = 1;
  await office.click("openPaper");
  assert.match(problemOf(office.window), /needs Florilegium 0\.13\.0/);
});

test("a citation changed by hand: the update asks in a window, and does what is chosen", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  word.body.nodes.splice(word.body.nodes.findIndex((n) => n.t === "end"), 0, { t: "ch", c: "!", fmt: {} });
  const w = await office.click("updateCitations");
  assert.deepEqual([w.view, w.data.questions.map((q) => [q.now, q.would])], ["report", [["1!", "1"]]]);
  await w.press("answer", w.data.questions[0].name, "replace");
  assert.equal(shown(word.fields[0]), "1");
  assert.equal(office.window, null);
});

test("Update with nothing to update says so; Preferences and Help", async () => {
  await office.click("updateCitations");
  assert.match(problemOf(office.window), /No citations in this document yet/);
  const w = await office.click("preferences");
  assert.deepEqual([w.view, w.data.connected, w.data.status], ["preferences", true, "Connected to Florilegium 0.13.0."]);
  assert.match(w.data.details.join("\n"), /Citations: read yes, write yes/);
  await office.click("help");
  assert.match(office.links[0], /Florilegium-Office#readme$/);
});

test("Help on the web, where Office can't open a page itself", async () => {
  office = installOffice({ platform: "OfficeOnline" });
  await import(`../word/host.js?test=${round++}`);
  const opened = [];
  globalThis.window = { open: (url) => opened.push(url) };
  try { await office.click("help"); } finally { delete globalThis.window; }
  assert.match(opened[0], /Florilegium-Office#readme$/);
  assert.equal(office.links.length, 0);
});

test("a document that starts the add-in, as those of a test version did: Update and a choice in Preferences end that", async () => {
  await office.click("updateCitations");
  assert.deepEqual(office.startups, []);               // a document that never did stays as it is
  for (const button of ["updateCitations", "instantClick", "instantOn"]) {
    office.startup = "Load";
    await office.click(button);
    assert.equal(office.startup, "None", button);
  }
  await office.click("instantOff");
  assert.equal(office.startups.length, 3);
});

test("Florilegium was closed while the window to choose a paper was open: it says so, and asks nobody", async () => {
  const w = await office.click("insertCitation");
  flor.running = false;
  const asked = flor.asked.length;
  await w.press("insert", [A]);
  assert.match(w.answer.error, /^Florilegium isn't running on this computer\. Start it, then try again\.$/);
  assert.deepEqual(flor.asked.slice(asked).filter((x) => !x.endsWith("/api/status")), []);
});

test("Word for the web only reads: Insert Citation explains it", async () => {
  word = new FakeWord({ platform: "OfficeOnline" }).install();
  office = installOffice({ platform: "OfficeOnline" });
  await import(`../word/host.js?test=${round++}`);
  await office.click("insertCitation");
  assert.match(problemOf(office.window), /Word for the web can't change citations safely yet/);
});

// ------------------------------------------------------------------ since 0.7.0
const quick = setTimeout;
// Instant Formatting waits two seconds; here it is a moment.
async function hurried(job) {
  globalThis.setTimeout = (f, ms) => quick(f, ms >= 1000 ? 1 : ms);
  try { await job(); } finally { globalThis.setTimeout = quick; }
}
const moment = () => new Promise((r) => { quick(r, 60); });
const typed = (text) => {
  const { story, b } = word.selection;
  story.nodes.splice(story.at(b), 0, ...[...text].map((c) => ({ t: "ch", c, fmt: {} })));
  return word.touch();
};

test("Insert Citation shows a paper in other ways too", async () => {
  await office.click("styleApa");
  const w = await office.click("insertCitation");
  assert.deepEqual(w.data.forms.map((f) => f.value), ["", "sentence", "no-author", "no-year", "list"]);
  await w.press("insert", [A], "sentence");
  assert.equal(word.text(), "Carbon sorbs itAdams (2020). Gels do too.\r\r");
  await office.click("insertCitation");
  await office.window.press("insert", [B], "list");
  assert.match(office.window.answer.error, /no reference list yet/);
});

test("Edit Citation in the reference list: the papers that are only there, to take out", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  const { nodes } = word.body;
  word.selection = word.body.range(nodes.length - 1, nodes.length - 1);
  await office.click("insertBibliography");
  await office.click("insertCitation");
  await office.window.press("insert", [B], "list");
  assert.equal(office.window, null);
  const list = word.fields[1];
  assert.match(shown(list), /Brown/);
  word.cursorIn(list);
  const w = await office.click("editCitation");
  assert.deepEqual([w.view, w.data.papers.map((p) => p.title)], ["listed", ["Paper RBROWN22222"]]);
  await w.press("takeFromList", w.data.papers.map((p) => p.uris));
  assert.equal(office.window, null);
  assert.doesNotMatch(shown(list), /Brown/);
});

test("Turn citations into text: all with a word about it, one without, and Update makes them back", async () => {
  await office.click("unformatOne");
  assert.match(problemOf(office.window), /Click in a citation in the text first/);
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursor("do too"); flor.selected = [B];
  await office.click("insertSelected");
  const before = word.text();
  let w = await office.click("unformatAll");
  assert.match(problemOf(w), /2 citations are plain text now: \[\[flor: …\]\].*Until then, Cite puts in such text too/);
  assert.equal(word.fields.length, 0);
  assert.equal(await office.click("insertSelected"), null);          // a text marker, no window
  assert.equal(word.text().match(/flor:/g).length, 3);
  assert.equal(await office.click("updateCitations"), null);
  assert.equal(word.fields.length, 3);
  assert.ok(word.text().length > before.length);
  word.cursorIn(word.fields[0]);
  w = await office.click("unformatOne");
  assert.equal(word.fields.length, 2);
  assert.match(problemOf(w), /The citation is plain text now/);
});

test("Instant Formatting on: a typed marker becomes a citation without a click, off again it waits", async () => {
  await hurried(async () => {
    await office.click("styleNature");
    assert.equal(await office.click("instantOn"), null);
    assert.deepEqual(office.startups, []);             // it doesn't ask Word to start the add-in with the document
    await typed(` [[flor: Adams #${A}]]`);
    await moment();
    assert.equal(word.text(), "Carbon sorbs it 1. Gels do too.\r\r");
    assert.equal(office.window, null);
    word.cursor("do too");
    await typed(` [[flor: Nobody #RNOTTHERE22]]`);     // it stays, and nothing is said until Update
    await moment();
    assert.match(word.text(), /do too \[\[flor: Nobody/);
    assert.equal(office.window, null);
    let w = await office.click("preferences");
    assert.deepEqual([w.data.instant.value, w.data.instant.can, w.data.instant.choices.map((c) => c.value)], ["on", true, ["on", "", "off"]]);
    assert.match(w.data.details.join("\n"), /Updating while you write watches changed paragraphs/);
    await w.press("setInstant", "off");
    assert.equal(word.listeners.length, 0);
    w.closedByPerson();
    w = await office.click("preferences");
    assert.doesNotMatch(w.data.details.join("\n"), /Updating while you write|Watching the text/);              // no error, and nobody watches
    w.closedByPerson();
    await typed(` [[flor: Brown #${B}]]`);
    await moment();
    assert.equal(word.fields.length, 1);
    w = await office.click("updateCitations");
    assert.equal(word.fields.length, 2);
    w.closedByPerson();
    await office.click("instantClick");
    assert.equal((await office.click("preferences")).data.instant.value, "");
  });
});

test("Word doesn't say when the text changes: turning it on says so", async () => {
  word.can.WordApi = 1.5;
  globalThis.Office.context.document = { addHandlerAsync: () => { throw new Error("not here"); } };
  await office.click("instantOn");
  assert.match(problemOf(office.window), /Word doesn't say when the text changes.*waits for Update/);
  assert.deepEqual(office.startups, []);
});

test("a document that has it on is watched from the start; all to text stops it, and Update starts it again", async () => {
  await hurried(async () => {
    flor.selected = [A];
    await office.click("insertSelected");
    await office.click("instantOn");
    word.listeners = [];                               // Word was closed and opened again
    office = installOffice();
    await import(`../word/host.js?test=${round++}`);
    await moment();
    assert.equal(word.listeners.length, 1);
    (await office.click("unformatAll")).closedByPerson();
    await moment();
    assert.deepEqual([word.listeners.length, word.fields.length], [0, 0]);
    assert.equal(await office.click("updateCitations"), null);
    await moment();
    assert.deepEqual([word.listeners.length, word.fields.length], [1, 1]);
    word.cursor("do too");
    await typed(` [[flor: Brown #${B}]]`);
    await moment();
    assert.equal(word.fields.length, 2);
  });
});

test("Citations Panel: lists the citations, follows what the buttons and the person do, and closes with the same button", async () => {
  const page = installPage("view");
  await hurried(async () => {
    flor.selected = [A];
    await office.click("insertSelected");
    assert.equal(await office.click("citationsPanel"), null);
    await moment();
    assert.equal(office.opened, 1);
    assert.match(page.textContent, /1 citation of 1 paper/);
    word.cursor("do too"); flor.selected = [B];
    await office.click("insertSelected");
    await moment();
    assert.match(page.textContent, /2 citations of 2 papers/);
    await page.querySelectorAll("button.entry")[1].tell("click");
    await page.click("Open paper");
    assert.deepEqual(flor.shown, [B]);
    await page.click("Edit");
    assert.deepEqual([office.window.view, office.window.data.model.items[0].title], ["edit", `Paper ${B}`]);
    const { model } = office.window.data;
    model.items[0].locator = "7";
    await office.window.press("saveCitation", model);
    await moment();
    assert.equal(office.window, null);
    await page.click("By paper");
    await page.querySelectorAll("button.entry")[0].tell("click");
    word.cursor("Gels");
    await page.click("Cite again");
    await moment();
    assert.match(page.textContent, /3 citations of 2 papers/);
    assert.equal(word.listeners.length, 2);            // changes of the text, and moves of the cursor
    assert.match((await office.click("preferences")).data.details.join("\n"), /Citations panel: the last look took \d+ ms, for 3 places/);
    office.window.closedByPerson();
    await office.click("citationsPanel");
    await moment();
    assert.deepEqual([office.hidden, word.listeners.length], [2, 0]);
  });
});

test("the panel is closed by the person, and opened from Office's list: the same as with the button", async () => {
  const page = installPage("view");
  await hurried(async () => {
    office.seen("Taskpane");
    await moment();
    assert.match(page.textContent, /No citations in this document yet/);
    assert.equal(word.listeners.length, 2);
    office.seen("Hidden");
    await moment();
    assert.equal(word.listeners.length, 0);
    await office.click("citationsPanel");
    await moment();
    assert.deepEqual([office.opened, word.listeners.length], [1, 2]);
  });
});

test("Citations Panel in a Word that can't show it, and with Florilegium closed", async () => {
  const page = installPage("view");
  flor.running = false;
  await office.click("citationsPanel");
  await moment();
  assert.match(page.textContent, /No citations in this document yet/);
  delete globalThis.Office.addin.showAsTaskpane;
  await office.click("citationsPanel");
  assert.match(problemOf(office.window), /can't show the citations panel/);
});

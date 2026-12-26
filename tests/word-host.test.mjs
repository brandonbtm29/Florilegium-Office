// Every button of the Florilegium tab in Word (word/host.js), against the stand-ins for Word, Office and Florilegium.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { installFlorilegium, installOffice } from "./fake-office.mjs";
import { FakeWord, shown } from "./word-fake.mjs";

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

test("the page hides itself, and no button opens the panel", async () => {
  assert.equal(office.hidden, 1);
  for (const name of Object.keys(office.buttons)) await office.click(name);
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

test("Edit Library Reference and Go to Florilegium bring it forward, with the paper", async () => {
  assert.equal(await office.click("goToFlorilegium"), null);
  await office.click("editReference");
  assert.match(problemOf(office.window), /Click in a citation in the text first/);
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursorIn(word.fields[0]);
  assert.equal(await office.click("editReference"), null);
  assert.deepEqual(flor.shown, ["", A]);

  word.cursor("do too");
  flor.selected = [A, B];
  await office.click("insertSelected");
  word.cursorIn(word.fields[1]);
  const w = await office.click("editReference");
  assert.deepEqual([w.view, w.data.papers.map((p) => p.line)], ["pick", ["Adams · Test Journal", "Brown · Test Journal"]]);
  await w.press("showReference", B);
  assert.deepEqual(flor.shown, ["", A, B]);
  assert.equal(office.window, null);
  flor.api = 1;
  await office.click("goToFlorilegium");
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

test("Word for the web only reads: Insert Citation explains it", async () => {
  word = new FakeWord({ platform: "OfficeOnline" }).install();
  office = installOffice({ platform: "OfficeOnline" });
  await import(`../word/host.js?test=${round++}`);
  await office.click("insertCitation");
  assert.match(problemOf(office.window), /Word for the web can't change citations safely yet/);
});

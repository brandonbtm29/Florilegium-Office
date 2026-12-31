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
async function startAddin() {
  office = installOffice();
  flor = installFlorilegium({ papers, styles });
  console.error = () => {};
  await import(`../word/host.js?test=${round++}`);      // the page starts anew
}
async function openWord() {
  word = new FakeWord().install();
  await startAddin();
  word.paragraph("Carbon sorbs it. Gels do too.").paragraph("");
  word.cursor("sorbs it");
}
beforeEach(openWord);
const problemOf = (w) => w.data.lines.map((l) => l.text).join(" ");
const typeInto = (field, c = "!") => word.body.nodes.splice(word.body.nodes.findIndex((n) => n.t === "end" && n.f === field), 0, { t: "ch", c, fmt: {} });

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
  assert.ok(word.body.nodes.some((n) => n.c === "1" && n.fmt.superscript), "raised, as the style has it");
  assert.equal(office.window, null);
});

test("what the person decided about a citation counts once: the same words later, or back by an Undo, are asked about again", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  const add = () => typeInto(word.fields[0], "!");
  add();
  let w = await office.click("updateCitations");
  await w.press("answer", w.data.questions[0].name, "replace");
  add();
  w = await office.click("updateCitations");
  assert.deepEqual([shown(word.fields[0]), w && w.data.questions.length], ["1!", 1]);
  await w.press("answer", w.data.questions[0].name, "keep");
  assert.equal(await office.click("updateCitations"), null);
  assert.equal(shown(word.fields[0]), "1!");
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

test("a document that starts the add-in, as those of a test version did: every button that changes the document ends that", async () => {
  await office.click("updateCitations");
  assert.deepEqual(office.startups, []);               // a document that never did stays as it is
  installPage("view");
  flor.selected = [A];
  const buttons = ["updateCitations", "instantClick", "instantOn", "insertSelected", "styleApa", "insertBibliography", "unformatAll"];
  for (const button of buttons) {
    if (button === "insertBibliography") word.selection = word.body.range(word.body.nodes.length - 1, word.body.nodes.length - 1);
    office.startup = "Load";
    await office.click(button);
    if (office.window) office.window.closedByPerson();
    assert.equal(office.startup, "None", button);
  }
  for (const button of ["preferences", "openPaper", "citationsPanel"]) {                 // and no other: they leave the document as it is
    office.startup = "Load";
    await office.click(button);
    if (office.window) office.window.closedByPerson();
    assert.equal(office.startup, "Load", button);
  }
  assert.equal(office.startups.length, buttons.length);
  await office.click("citationsPanel");                // closed, or it is still busy in the next test
  await closing();
});

test("Update and Save: everything in order, then saved; not when nothing could be updated, or Word refuses", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("instantOff");
  word.cursor("Carbon"); flor.selected = [B];
  assert.equal(await office.click("insertSelected"), null);
  assert.deepEqual(word.fields.map(shown), ["2", "1"]);
  office.startup = "Load";
  assert.equal(await office.click("updateAndSave"), null);
  assert.deepEqual([word.saves, word.fields.map(shown), office.startup], [[["Prompt", word.text()]], ["1", "2"], "None"]);
  word.refuseSave = new Error("no");
  word.paragraph("[[flor: Nobody 2020 #RNBODY2222]]");
  let w = await office.click("updateAndSave");
  assert.match(problemOf(w), /not in your library: RNBODY2222.*Word didn't save the document.*Save it yourself/s);      // what the update has to say too
  assert.doesNotMatch(problemOf(w), /is saved/);
  w.closedByPerson();
  word.refuseSave = null;
  word.cancelsSave = true;                             // where Word asks for a name
  w = await office.click("updateAndSave");
  assert.match(problemOf(w), /not in your library/);
  assert.deepEqual([word.saves.length, word.saves[1][0]], [2, undefined]);                // it has a file since the first time
});

test("Update and Save in a document that was new when the add-in started: saved every time, also when it got its name elsewhere", async () => {
  const cite = async (id, after) => { flor.selected = [id]; word.cursor(after); await office.click("insertSelected"); };
  await cite(A, "Carbon");
  word.cancelsSave = true;                             // where Word asks for a name
  assert.equal(await office.click("updateAndSave"), null);
  word.cancelsSave = false;
  assert.equal(await office.click("updateAndSave"), null);                                 // and so it asks again
  for (const after of ["sorbs", "it"]) {
    await cite(B, after);
    assert.equal(await office.click("updateAndSave"), null);
    assert.equal(word.saves[word.saves.length - 1][1], word.text());
  }
  assert.deepEqual(word.saves.map(([how]) => how), ["Prompt", undefined, undefined]);
  assert.equal(Office.context.document.url, "");       // as in Office: it doesn't know

  // Named by Word's own Save, before the first Update and Save, or while Word asked.
  for (const when of ["before", "meanwhile"]) {
    await openWord();
    await cite(A, "Carbon");
    if (when === "before") word.url = "C:\\Papers\\Carbon.docx";
    else word.onSave = (how) => { if (how) word.url = "C:\\Papers\\Carbon.docx"; };
    assert.equal(await office.click("updateAndSave"), null, when);
    assert.deepEqual(word.saves, [[undefined, word.text()]], when);
  }

  // Word can't tell, or doesn't save it: never without a word.
  await openWord();
  word.refuseFile = true;
  word.url = "/Papers/Carbon.docx";
  assert.match(problemOf(await office.click("updateAndSave")), /the document isn't saved yet/);
  office.window.closedByPerson();
  Office.context.document.url = "/Papers/Carbon.docx";
  word.isReadOnly = true;
  assert.match(problemOf(await office.click("updateAndSave")), /the document isn't saved yet/);
  assert.equal(word.saves.length, 0);
});

for (const late of [true, "error"]) test(`Update and Save in a new document: Word's window for the name is still open when Word answers${late === "error" ? " with an error" : ""}, and none of ours stands in front of it`, async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  let asked = 0;
  word.savesLate = late;
  word.onSave = (how) => { asked += how === "Prompt"; };
  assert.equal(await office.click("updateAndSave"), null);
  assert.deepEqual([asked, word.saves.length], [1, 0]);
  const w = await office.click("preferences");
  assert.match(w.data.details.join("\n"), /Update and Save, last time: not saved( \(GeneralException at Document\.save\))? after \d+ ms, asked for a name; it had a file: no/);
  w.closedByPerson();
  // With something to say, that comes first, and Word asks for the name when it is dealt with.
  typeInto(word.fields[0], "!");
  const r = await office.click("updateAndSave");
  assert.match(problemOf(r), /The document isn't saved yet: it has no name\. Click Update and Save again, and Word asks for one\./);
  assert.equal(asked, 1);
  await r.press("answer", r.data.questions[0].name, "replace");
  assert.deepEqual([asked, office.window, shown(word.fields[0])], [2, null, "1"]);
  word.paragraph("[[flor: Nobody 2020 #RNBODY2222]]");
  assert.match(problemOf(await office.click("updateAndSave")), /not in your library.*it has no name/s);
  office.window.closedByPerson();
  assert.deepEqual([await office.click("updateAndSave"), asked], [null, 3]);              // the same again: it has been said
  word.url = "/Papers/Carbon.docx";                    // the person has given it a name
  word.savesLate = false;
  await office.click("updateAndSave");
  assert.deepEqual(word.saves, [[undefined, word.text()]]);
});

test("Update and Save while the person types on: Word has saved, so no window says that it hasn't", async () => {
  word.url = "/Papers/Carbon.docx";
  flor.selected = [A];
  await office.click("insertSelected");
  const from = word.saves.length;
  word.beforeSync = () => { if (word.saves.length > from) word.isSaved = false; };       // a letter typed since
  assert.equal(await office.click("updateAndSave"), null);
  assert.equal(word.saves.length, from + 1);
});

test("Update and Save: no window of ours is open when Word asks for a name", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("citationsPanel");
  const open = [];
  word.onSave = () => open.push(office.window && office.window.view);
  await office.click("insertCitation");
  await office.click("updateAndSave");
  word.url = "";
  word.paragraph(["Bad ", { code: " ADDIN ZOTERO_ITEM CSL_CITATION {broken ", text: "?" }]);
  Office.context.document = { ...Office.context.document };                                  // another new document
  const w = await office.click("updateAndSave");
  assert.match(problemOf(w), /Nothing was changed.*The document wasn't saved/s);
  await w.press("updateRest");
  assert.deepEqual(open, [null, null]);
  await office.click("citationsPanel");
  await closing();
});

test("Update and Save clicked while a window's job runs: it comes right after it, and what went wrong is told with it", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("instantOff");
  word.cursorIn(word.fields[0]);
  let w = await office.click("insertCitation");
  await Promise.all([w.press("insert", [B], ""), office.click("updateAndSave")]);
  assert.equal(word.saves.length, 1);
  assert.match(problemOf(office.window), /The cursor is inside a citation/);
  assert.deepEqual([office.window.view, office.window.data.lines.map((l) => l.text).pop()], ["report", "The document is saved."]);
  office.window.closedByPerson();
  word.cursor("Gels");
  flor.selected = [B];
  await office.click("insertSelected");                // and nothing is left over that comes later
  assert.equal(word.saves.length, 1);

  // The same after a button of the tab.
  word.cursorIn(word.fields[0]);
  await Promise.all([office.click("insertSelected"), office.click("updateAndSave"), office.click("updateCitations")]);
  w = office.window;
  assert.match(problemOf(w), /The cursor is inside a citation/);
  assert.equal(word.saves.length, 2);
  w.closedByPerson();
});

test("Update and Save: what the person chooses in its window is saved too", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursor("Carbon"); flor.selected = [B];
  await office.click("insertSelected");
  typeInto(word.fields[1]);
  word.url = "/Papers/Carbon.docx";
  let w = await office.click("updateAndSave");
  assert.deepEqual([w.data.questions.length, word.saves.length], [1, 1]);
  assert.match(problemOf(w), /The document is saved/);
  await w.press("answer", w.data.questions[0].name, "replace");
  assert.deepEqual([word.saves.length, word.saves[1][1], office.window], [2, word.text(), null]);
  // The same question after Update alone: nothing is saved.
  typeInto(word.fields[1], "?");
  w = await office.click("updateCitations");
  await w.press("answer", w.data.questions[0].name, "replace");
  assert.equal(word.saves.length, 2);

  word.fields[0].code = " ADDIN ZOTERO_ITEM CSL_CITATION {broken ";
  w = await office.click("updateAndSave");
  assert.match(problemOf(w), /Nothing was changed.*The document wasn't saved/s);
  assert.equal(word.saves.length, 2);
  await w.press("updateRest");
  assert.deepEqual([word.saves.length, word.saves[2][1]], [3, word.text()]);
});

test("an update that stops because the person types: the window also names the words that it had taken out of the list by then", async () => {
  const all = Array.from({ length: 13 }, (_, i) => paper(`RPAPER${i + 10}222`, `Author${String.fromCharCode(65 + i)}`, 2000 + i));
  const type = (behind, words) => word.body.nodes.splice(word.body.find(behind) + 1, 0, ...[...words].map((c) => ({ t: "ch", c, fmt: {} })));
  let said = 0;
  try {
    all.forEach((p) => { papers[p.id] = p; });
    for (let k = 1; ; k += 1) {
      await openWord();
      flor.selected = all.map((p) => p.id);
      await office.click("insertSelected");
      const { nodes } = word.body;
      word.selection = word.body.range(nodes.length - 1, nodes.length - 1);
      await office.click("insertBibliography");
      type(`Paper ${all[2].id}`, " mine");
      const from = word.log.syncs;
      word.beforeSync = (n) => { if (n === from + k) { word.keep(); type(`Paper ${all[11].id}`, " another"); } };
      const w = await office.click("updateCitations");
      word.beforeSync = null;
      if (k > word.log.syncs - from) break;
      const isGone = !word.text().includes(`${all[2].id} mine`);
      if (isGone) assert.match(problemOf(w), /had typed into .*without .*"mine\.?" in/, `${k}`);
      if (isGone && /document changed/.test(problemOf(w))) said += 1;
    }
    assert.ok(said > 0);
  } finally { all.forEach((p) => { delete papers[p.id]; }); }
});

test("Update and Save in a new document with a citation that can't be read: Update the others names the words that it takes out of the list", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursor("Carbon"); flor.selected = [B];
  await office.click("insertSelected");
  const { nodes } = word.body;
  word.selection = word.body.range(nodes.length - 1, nodes.length - 1);
  await office.click("insertBibliography");
  nodes.splice(word.body.find(`Paper ${A}`) + 1, 0, ...[..." mine"].map((c) => ({ t: "ch", c, fmt: {} })));
  word.fields.find((f) => f.code.includes(B)).code = " ADDIN ZOTERO_ITEM CSL_CITATION {broken ";
  word.savesLate = true;                                // Word's window for the name is still open when it answers
  const w = await office.click("updateAndSave");
  assert.match(problemOf(w), /Nothing was changed: 1 citation can't be read/);
  assert.ok(word.text().includes(`Paper ${A} mine`));
  await w.press("updateRest");
  assert.match(problemOf(office.window), /had typed into .*"mine\.?" in/);
  assert.ok(!word.text().includes(`Paper ${A} mine`));
});

test("Update and Save: an error on the way says that nothing was saved; a click while Update runs comes after it", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  word.cursor("Carbon"); flor.selected = [B];
  await office.click("instantOff");
  await office.click("insertSelected");
  const { writes } = word.log;
  word.beforeSync = () => {
    if (word.log.writes === writes) return;
    word.beforeSync = null;
    throw Object.assign(new Error("GeneralException"), { code: "GeneralException", debugInfo: { errorLocation: "Range.insertText" } });
  };
  const w = await office.click("updateAndSave");
  assert.match(problemOf(w), /Word stopped with an error.*The document wasn't saved/s);
  assert.equal(word.saves.length, 0);
  w.closedByPerson();
  await Promise.all([office.click("updateCitations"), office.click("updateAndSave")]);
  assert.deepEqual([word.saves, word.fields.map(shown), office.window], [[["Prompt", word.text()]], ["1", "2"], null]);
});

test("Settings while citations are text: the setting says so", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  const now = async () => { const w = await office.click("preferences"); const { value, choices } = w.data.instant; w.closedByPerson(); return [choices.find((c) => c.value === value).text, choices.length]; };
  assert.deepEqual(await now(), ["At each click", 3]);
  await office.click("instantOff");
  assert.deepEqual(await now(), ["Number as you go", 3]);
  assert.match(problemOf(await office.click("unformatAll")), /Cite puts in such text too/);
  office.window.closedByPerson();
  assert.deepEqual(await now(), ["As text until you click Update", 4]);
  const w = await office.click("preferences");
  for (const choice of ["", "text"]) await w.press("setInstant", choice);
  w.closedByPerson();
  assert.deepEqual(await now(), ["As text until you click Update", 4]);
  await office.click("updateCitations");
  assert.deepEqual(await now(), ["At each click", 3]);
});

test("Settings while numbers wait: another choice puts everything in order, and only then the panel says nothing", async () => {
  for (const choice of ["", "on"]) {
    word.body.nodes.length = 0;
    word.properties.clear();
    word.paragraph("Carbon sorbs it. Gels do too.").paragraph("");
    flor.selected = [A];
    word.cursor("do too");
    await office.click("insertSelected");
    const w = await office.click("preferences");
    await w.press("setInstant", "off");
    assert.equal(office.window, w, "the window stays");
    w.closedByPerson();
    flor.selected = [B];
    word.cursor("sorbs it");
    await office.click("insertSelected");
    assert.equal(word.text(), "Carbon sorbs it2. Gels do too1.\r\r");
    typeInto(word.fields[1], "!");                      // changed by hand: it asks, as Update does
    const again = await office.click("preferences");
    await again.press("setInstant", choice);
    assert.deepEqual([office.window.view, office.window.data.questions.length], ["report", 1]);
    await office.window.press("answer", office.window.data.questions[0].name, "replace");
    assert.equal(word.text(), "Carbon sorbs it1. Gels do too2.\r\r");
    await office.click("instantClick");
  }
});

test("Edit Citation with the cursor in a number: afterwards it is behind the citation, so the next word doesn't go in there", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  const typed = () => {                                // in place of what is selected, as in Word
    const { story, a, b } = word.selection;
    story.nodes.splice(story.at(a), story.at(b) - story.at(a), { t: "ch", c: "x", fmt: {} });
    return [word.text(), shown(word.fields[0])];
  };
  word.cursorIn(word.fields[0]);
  const w = await office.click("editCitation");
  w.data.model.items[0].locator = "3";
  await w.press("saveCitation", w.data.model);
  assert.deepEqual(typed(), ["Carbon sorbs it1x. Gels do too.\r\r", "1"]);
  for (const leave of [(w2) => w2.closedByPerson(), (w2) => w2.say({ type: "close" })]) {              // the X, and Cancel
    word.cursorIn(word.fields[0]);
    leave(await office.click("editCitation"));
    const { syncs } = word.log;
    await closing();
    assert.equal(word.log.syncs, syncs);               // nothing moves the cursor while the person types on already
    assert.equal(typed()[1], "1");
  }
  // Who clicks somewhere else while the window is open finds the cursor there afterwards, also after Save.
  word.cursorIn(word.fields[0]);
  const again = await office.click("editCitation");
  again.data.model.items[0].locator = "4";
  word.cursor("Gels");
  await again.press("saveCitation", again.data.model);
  await closing();
  assert.match(typed()[0], /Gelsx do/);
  installPage("view");
  await office.click("citationsPanel");
  word.cursorIn(word.fields[0]);
  (await office.click("editCitation")).closedByPerson();
  await closing();
  assert.equal(typed()[1], "1");
  // The same with a citation that is selected as a whole, as after a click on it in the panel.
  word.selection = word.body.range(...["begin", "end"].map((t, i) => word.body.nodes.findIndex((n) => n.t === t) + i));
  (await office.click("editCitation")).closedByPerson();
  await closing();
  assert.equal(typed()[1], "1");
});

test("with the panel open but the keyboard in the text, a window that closes doesn't move the cursor of who types on", async () => {
  const page = installPage("view");
  await office.click("citationsPanel");
  await moment();
  let got = 0;
  word.onSelect = () => { got += 1; };
  word.cursor("Gels");
  await office.click("preferences");
  office.window.closedByPerson();
  page.page.hasFocus = false;
  await closing();
  assert.equal(got, 0);
});

test("the citations panel, the first time it is shown: Word for Mac loses every window that is open then, so none is, however long that takes", async () => {
  installPage("view");
  const lost = () => office.windows.filter((w) => w.isLost && w.open).length;
  // The button first of all, in a slow Word: nothing says "Working…".
  office.panelTakes = 200;
  globalThis.setTimeout = (f, ms) => quick(f, ms === 2500 ? 20 : ms);
  try { await office.click("citationsPanel"); } finally { globalThis.setTimeout = quick; }
  assert.deepEqual([office.opened, office.windows.length], [1, 0]);

  // With a window open, or one that still waits for its data. Clicks on other buttons wait until the panel is there, and the last one counts.
  for (const isOpen of [true, false]) {
    await openWord();
    office.panelTakes = 100;
    if (isOpen) await office.click("insertCitation"); else office.buttons.insertCitation({ completed() {} });
    const shown = office.click("citationsPanel");
    await office.click("preferences");
    await office.click("citationsPanel");              // a second click on the same button would close it again
    await office.click("insertCitation");
    await shown;
    await moment();
    assert.deepEqual([office.opened, lost(), office.window.view], [1, 0, "cite"], `${isOpen}`);
    await office.window.press("insert", [A]);
    await closing();
    assert.deepEqual([word.text(), office.window], ["Carbon sorbs it1. Gels do too.\r\r", null]);
  }
  // A button that opens no window, and a Word that shows no panel: that is said, and no window comes in front of it.
  await openWord();
  office.panelTakes = 100;
  flor.selected = [A];
  let shown = office.click("citationsPanel");
  await office.click("insertCitation");
  await office.click("insertSelected");
  await shown;
  assert.deepEqual([word.text(), office.window], ["Carbon sorbs it1. Gels do too.\r\r", null]);
  await openWord();
  globalThis.Office.addin.showAsTaskpane = async () => { await new Promise((resolve) => { quick(resolve, 50); }); throw new Error("no panel here"); };
  shown = office.click("citationsPanel");
  await office.click("insertCitation");
  await shown;
  await moment();
  assert.match(problemOf(office.window), /no panel here/);
});

test("the citations panel takes the keyboard when it opens: the text gets it back, unless the person does something first", async () => {
  const page = installPage("view");
  let got = 0;
  word.onSelect = () => { got += 1; page.page.hasFocus = false; };
  const open = async (then) => {
    page.page.hasFocus = true;
    got = 0;
    let ring = () => {};                               // half a second later
    globalThis.setTimeout = (f, ms) => { if (ms !== 500) return quick(f, ms); ring = f; return 0; };
    try { await office.click("citationsPanel"); await then(); } finally { globalThis.setTimeout = quick; }
    ring();
    await moment();
    const times = got;
    await office.click("citationsPanel");              // a window that is open closes first, and the text gets the keyboard from that
    return times;
  };
  assert.equal(await open(async () => {}), 1);
  assert.equal(await open(async () => { page.tell("keydown"); }), 0);
  assert.equal(await open(() => office.click("preferences")), 0);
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
const closing = () => new Promise((r) => { quick(r, 260); });          // a window: the add-in waits a moment, in case another one opens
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
  assert.equal(word.text(), "Carbon sorbs it Adams (2020). Gels do too.\r\r");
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
    office.startup = "Load";                           // as a test version left it
    await typed(` [[flor: Brown #${B}]]`);
    await moment();
    assert.deepEqual([word.fields.length, office.startup], [2, "None"]);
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

test("with the panel open, the keyboard goes back to the text when a window closes, unless the person is busy in the panel", async () => {
  const page = installPage("view");
  const closing = () => new Promise((r) => { quick(r, 260); });
  // Word for Mac gives the keyboard to the panel then. Whether selecting something is enough to get it back isn't known.
  const did = [];
  word.onSelect = () => { did.push("select"); page.page.hasFocus = false; };
  word.onActivate = () => { did.push("activate"); page.page.hasFocus = false; };
  const close = async (name) => { await office.click(name); office.window.closedByPerson(); page.page.hasFocus = true; await closing(); };
  await close("preferences");
  assert.deepEqual(did, []);                           // the panel isn't open: Word does it by itself
  await office.click("citationsPanel");
  await moment();
  await close("preferences");
  assert.deepEqual([did, page.page.hasFocus], [["select"], false]);
  const w = await office.click("insertCitation");
  page.page.hasFocus = true;
  did.length = 0;
  await w.press("insert", [A], "");
  await closing();
  assert.deepEqual([office.window, did.at(-1), page.page.hasFocus], [null, "select", false]);
  assert.match((await office.click("preferences")).data.details.join("\n"), /The panel had the keyboard when it opened or the last window closed: before true, after select false/);
  did.length = 0;
  page.tell("keydown");                                // a search, say
  office.window.closedByPerson();
  await closing();
  assert.deepEqual(did, []);
  word.onSelect = () => did.push("select");            // a Word in which that isn't enough
  word.can.WordApiDesktop = 1.3;
  await close("preferences");
  assert.deepEqual(did, ["select"]);
  word.can.WordApiDesktop = 1.4;
  did.length = 0;
  await close("preferences");
  assert.deepEqual([did, page.page.hasFocus], [["select", "activate"], false]);
});

test("Details keep how long the last updates took, so it can be seen whether Word gets slower", async () => {
  const details = async () => { const { data } = await office.click("preferences"); office.window.closedByPerson(); return data.details.join("\n"); };
  assert.doesNotMatch(await details(), /Updates so far/);
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("updateCitations");               // nothing to write
  await office.click("styleApa");
  if (office.window) office.window.closedByPerson();
  word.cursor("too");
  await office.click("insertSelected");
  assert.match(await details(), /Updates so far, text markers \+ citations: (\d\d:\d\d 0 \+ \d+ in \d+\.\d s(, )?){2}$/m);
  // One that stops at a citation it can't read writes nothing, and says no times of the one before.
  word.fields[0].code = word.fields[0].code.replace(/\{.*/, "{broken");
  for (let i = 0; i < 2; i += 1) await office.click("updateCitations");
  assert.match(await details(), /The last update: reading \d+ ms, text markers \d+ ms, nothing written, all of it \d+ ms$/m);
});

// The panel open, a citation in the text for each of `cited` ({after, id, page}), and the entry of the last one clicked.
async function withPanel(cited) {
  const page = installPage("view");
  await office.click("styleNature");
  if (office.window) office.window.closedByPerson();
  for (const { after, id, page: locator } of cited) {
    word.cursor(after);
    flor.selected = [id];
    await office.click("insertSelected");
    if (!locator) continue;
    word.cursorIn(word.fields.at(-1));
    const w = await office.click("editCitation");
    w.data.model.items[0].locator = locator;
    await w.press("saveCitation", w.data.model);
  }
  await office.click("citationsPanel");
  await moment();
  await page.querySelectorAll("button.entry").at(-1).tell("click");
  return { page, edit: page.querySelectorAll("button").find((b) => b.textContent === "Edit") };
}
const pages = () => word.fields.map((f) => JSON.parse(f.code.slice(f.code.indexOf("{"), f.code.lastIndexOf("}") + 1)).citationItems[0].locator || "");

test("Edit in the panel right after the numbers have changed: the citation that was clicked, not another one of the same paper", async () => {
  const { edit } = await withPanel([{ after: "sorbs it", id: A, page: "3" }, { after: "do too", id: A, page: "8" }]);
  word.cursor("Carbon");
  flor.selected = [B];
  await office.click("insertSelected");
  await edit.tell("click");
  const { model } = office.window.data;
  assert.equal(model.items[0].locator, "8");
  model.items[0].locator = "99";
  await office.window.press("saveCitation", model);
  assert.deepEqual(pages(), ["", "3", "99"]);
});

test("a citation or text marker clicked in the panel, then a window: what is typed afterwards comes behind it", async () => {
  const type = () => globalThis.Word.run(async (c) => { c.document.getSelection().insertText("T", "Replace"); });
  const { page, edit } = await withPanel([{ after: "do too", id: A }]);
  page.page.hasFocus = true;
  await edit.tell("click");
  await office.window.say({ type: "close" });
  await closing();
  await type();
  assert.equal(word.text(), "Carbon sorbs it. Gels do too1T. The end.\r\r".replace(" The end.", ""));
  word.cursor("Gels");
  await typed(` [[flor: Brown #${B}]]`);
  await office.click("updateCitations");               // so the panel reads it: a marker of its own for this
  word.cursor("Gels");
  await typed(` [[flor: Nobody #RNOBODY2222]]`);
  const { selection } = word;
  assert.ok(selection);
  const end = word.body.find("#RNOBODY2222]]") + 1;
  word.selection = word.body.range(end - "[[flor: Nobody #RNOBODY2222]]".length, end);
  await office.click("preferences");
  office.window.closedByPerson();
  await closing();
  await type();
  assert.ok(word.text().includes("[[flor: Nobody #RNOBODY2222]]T"), word.text());
});

test("the keyboard stays with what the person used last, the panel or a window", async () => {
  const { page } = await withPanel([{ after: "do too", id: A }]);
  const did = [];
  word.onSelect = () => did.push("select");
  word.onActivate = () => did.push("activate");
  const use = () => { page.tell("pointerdown"); page.page.hasFocus = true; };
  // Cite is open, the person looks something up in the panel, and goes back to the window.
  word.cursor("sorbs it");
  const w = await office.click("insertCitation");
  await moment();
  use();
  await moment();
  await w.press("insert", [B], "");
  await closing();
  assert.ok(did.length > 0);
  // The person searches in the panel while a button works. Its window comes and goes by itself.
  did.length = 0;
  const { fetch } = globalThis;
  globalThis.fetch = async (...args) => { if (String(args[0]).includes("/api/items")) await new Promise((r) => { quick(r, 300); }); return fetch(...args); };
  try {
    globalThis.setTimeout = (f, ms) => quick(f, ms === 2500 ? 100 : ms);       // so soon a window says that it still works
    const update = office.click("updateCitations");
    await moment();
    use();
    await new Promise((r) => { quick(r, 120); });
    assert.equal(office.window.view, "progress");
    await update;
    await closing();
  } finally { globalThis.setTimeout = quick; globalThis.fetch = fetch; }
  assert.deepEqual([office.window, did, page.page.hasFocus], [null, [], true]);
});

test("Edit clicked twice while the document is read: the window opens once, and nothing typed in it goes", async () => {
  const { edit } = await withPanel([{ after: "do too", id: A }]);
  const { run } = globalThis.Word;
  globalThis.Word.run = async (...args) => { await new Promise((r) => { quick(r, 40); }); return run(...args); };
  try {
    word.touch("Carbon");
    const first = edit.tell("click");
    await new Promise((r) => { quick(r, 20); });
    await Promise.all([first, edit.tell("click")]);
  } finally { globalThis.Word.run = run; }
  assert.deepEqual([office.window.view, office.window.got.filter((m) => m.type === "show").length], ["edit", 1]);
});

test("Open paper in the panel leaves an open window alone", async () => {
  const { page, edit } = await withPanel([{ after: "do too", id: A }]);
  await edit.tell("click");
  await page.click("Open paper");
  assert.deepEqual([office.window.view, flor.shown], ["edit", [A]]);
});

test("Word is busy when the panel opens: once it isn't, the panel follows the text", async () => {
  const page = installPage("view");
  flor.selected = [A];
  await office.click("insertSelected");
  const { run } = globalThis.Word;
  await hurried(async () => {
    globalThis.Word.run = async () => { throw new Error("busy"); };
    await office.click("citationsPanel");
    await moment();
    globalThis.Word.run = run;
    for (let i = 0; i < 20 && !/1 citation/.test(page.textContent); i += 1) await moment();
    assert.match(page.textContent, /1 citation of 1 paper/);
    assert.ok(word.listeners.length >= 2, "it listens for changes");
  });
  globalThis.Word.run = run;
});

test("a click in the panel on a citation that has changed since: it goes there, and Edit opens it as it is now", async () => {
  const page = installPage("view");
  await office.click("styleNature");
  await office.window.closedByPerson();
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("citationsPanel");
  await moment();
  await page.querySelectorAll("button.entry")[0].tell("click");
  const { model } = (await page.click("Edit"), office.window.data);
  model.items[0].locator = "7";
  const saved = office.window.press("saveCitation", model);
  await saved;
  await moment();
  const old = page.querySelectorAll("button").find((b) => b.textContent === "Edit");
  word.touch("Carbon");                                // changed, and not read yet
  const { model: next } = (await old.tell("click"), office.window.data);
  assert.equal(next.items[0].locator, "7");
  next.items[0].locator = "8";
  await office.window.press("saveCitation", next);
  await moment();
  assert.equal(office.window, null);
  // The style changed with the old tab's button, say, and the entry is clicked at once.
  const entry = page.querySelectorAll("button.entry")[0];
  const changed = office.click("styleApa");
  await changed;
  await entry.tell("click");
  await moment();
  assert.equal(page.querySelector(".problem").hidden, true);
  assert.match(page.lines(".chosen")[0], /^\(Adams, 2020, p\. 8\)/);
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

const longDocument = async (citations) => {
  await openWord();
  word.paragraph("Water, ice, steam.");
  for (let i = 0; i < citations; i += 1) word.paragraph("Text [[flor: Adams 2020 #RADAMS22222]].");
  assert.equal(await office.click("updateCitations"), null);
};
// Cite, in a Word that takes long for each thing it is asked to do once the citation is there. `also`: what is clicked meanwhile.
const citeSlowly = async (id, after, { isSlow = true, also = null } = {}) => {
  const { now } = Date;
  flor.selected = [id];
  word.cursor(after);
  const { length } = word.fields;
  let late = 0;
  let clicked = null;
  word.beforeSync = () => {
    if (!isSlow || word.fields.length <= length) return;
    late += 1000;
    if (also && !clicked) clicked = office.click(also);
  };
  Date.now = () => now() + late;
  try { await office.click("insertSelected"); await clicked; return office.window; } finally { Date.now = now; word.beforeSync = null; }
};
test("Cite takes long in a long document: the second time the window asks whether to number as you go, and nothing changes by itself", async () => {
  const setting = async () => { const w = await office.click("preferences"); const { value } = w.data.instant; w.closedByPerson(); return value; };
  const [start, cite] = [longDocument, citeSlowly];
  for (const [choice, is] of [["", ""], ["never", ""], ["off", "off"]]) {
    await start(20);
    assert.equal(await cite(B, "sorbs it"), null, "the first one after Word has started always takes longer");
    assert.equal(await cite(B, "Water", { isSlow: false }), null);
    const w = await cite(B, "ice");
    assert.deepEqual([w.view, w.data.offer.title, w.data.lines], ["report", "Citing takes long in this document", []]);
    assert.match(w.data.offer.text, /^Florilegium last worked for \d+ seconds on all the citations.*in the list\. You can/);
    await w.press("takeOffer", choice);
    assert.deepEqual([office.window, await setting()], [null, is], choice);
    assert.equal(await cite(B, "Gels do"), null, "asked once");
    if (is) continue;
    await startAddin();                                // the document is opened again another day
    assert.equal(await cite(B, "too"), null);
    assert.equal(Boolean(await cite(B, "steam")), choice !== "never", choice);
  }
  await start(10);
  assert.equal(await cite(B, "sorbs it"), null);
  assert.equal(await cite(B, "ice"), null, "not such a long document");
});

test("Cite takes long because putting the citation in takes long: that wait counts too", async () => {
  await longDocument(20);
  const { now } = Date;
  const asked = [];
  for (const after of ["sorbs it", "Water"]) {
    const { length } = word.fields;
    let late = 0;
    word.beforeSync = () => { if (word.fields.length <= length) late = Math.min(late + 500, 6000); };          // as long as it isn't there yet
    Date.now = () => now() + late;
    flor.selected = [B];
    word.cursor(after);
    try { await office.click("insertSelected"); } finally { Date.now = now; word.beforeSync = null; }
    assert.ok(late > 1000);
    asked.push(Boolean(office.window));
  }
  assert.deepEqual(asked, [false, true]);
});

test("the question isn't lost: with Update and Save clicked meanwhile, that window is about saving, and the next slow Cite asks", async () => {
  await longDocument(20);
  await citeSlowly(B, "sorbs it");
  assert.equal(await citeSlowly(B, "Water", { also: "updateAndSave" }), null);
  assert.equal(word.saves.length, 1);
  assert.equal((await citeSlowly(B, "ice")).data.offer.title, "Citing takes long in this document");
});

test("updates while the person writes take long: nothing is asked then, but with the next click", async () => {
  for (let i = 0; i < 20; i += 1) word.paragraph("Text [[flor: Adams 2020 #RADAMS22222]].");
  await office.click("updateCitations");
  const { now } = Date;
  let late = 0;
  await hurried(async () => {
    await office.click("instantOn");
    word.beforeSync = () => { late += 1000; };
    Date.now = () => now() + late;
    try {
      for (const after of ["sorbs it", "Gels do"]) {
        const { length } = word.fields;
        word.cursor(after);
        await typed(` [[flor: Brown #${B}]]`);
        for (let i = 0; i < 20 && word.fields.length === length; i += 1) await moment();
        await moment();
        assert.deepEqual([word.fields.length - length, office.window], [1, null]);
      }
    } finally { Date.now = now; word.beforeSync = null; }
    // Whoever chooses in Settings meanwhile isn't asked there, and that doesn't count as asked.
    word.paragraph("Text [[flor: Nobody #RNOBODY2222]].");
    let w = await office.click("preferences");
    await w.press("setInstant", "off");
    await office.window.press("setInstant", "on");
    assert.deepEqual([office.window.view, office.window.data.offer], ["report", undefined]);
    w = await office.click("updateCitations");
    assert.match(w.data.offer.text, /in the list; text markers you type wait for it too\. You can/);
    await w.press("takeOffer", "off");
    assert.equal((await office.click("preferences")).data.instant.value, "off");
  });
});

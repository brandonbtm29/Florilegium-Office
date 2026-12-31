// Every button of the Florilegium tab in PowerPoint (powerpoint/host.js, session.js), against the stand-ins.
import { test, beforeEach, afterEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { Doc } from "./fake-powerpoint.mjs";
import { installFlorilegium, installOffice } from "./fake-office.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const paper = (id, family, year) => ({ id, type: "article-journal", title: `Paper ${id}`, author: [{ family, given: "A." }],
  "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] }, DOI: `10.1/${id.toLowerCase()}` });
const papers = Object.fromEntries([paper("RADAMS22222", "Adams", 2020), paper("RBROWN22222", "Brown", 2019)].map((p) => [p.id, p]));
const [A, B] = Object.keys(papers);
const styles = { nature: read("./fixtures/nature.csl"), apa: read("./fixtures/apa.csl") };
const { timing } = await import("../powerpoint/deck.js");
Object.assign(timing, { settle: 0, wait: 0 });

let doc;
let office;
let flor;
let round = 0;
async function start(options = {}) {
  doc = new Doc(["PFAS sorb onto carbon.", "Gels work too."], options).install();
  if (doc.web) doc.open = doc.slides[0].id;
  office = installOffice({ platform: doc.web ? "OfficeOnline" : "Mac" });
  flor = installFlorilegium({ papers, styles });
  const kept = new Map();
  globalThis.localStorage = { getItem: (k) => (kept.has(k) ? kept.get(k) : null), setItem: (k, v) => kept.set(k, v) };
  console.error = () => {};
  await import(`../powerpoint/host.js?test=${round++}`);
  doc.at(box(0), "carbon");
}
const box = (i) => doc.slides[i].shapes[0];
const problemOf = (w) => w.data.lines.map((l) => l.text).join(" ");
beforeEach(() => start());
afterEach(() => assert.deepEqual(doc.stray, []));

test("the page hides itself, and no button opens the panel", async () => {
  assert.equal(office.hidden, 1);
  for (const name of Object.keys(office.buttons)) await office.click(name);
  assert.equal(office.opened, 0);
  assert.deepEqual(office.links, ["https://github.com/brandonbtm29/Florilegium-Office#readme"]);              // Help
});

for (const web of [false, true]) {
  test(`cite from the window, then selected papers, without the panel${web ? " (web)" : ""}`, async () => {
    if (web) await start({ web: true });
    const w = await office.click("insertCitation");
    assert.deepEqual([w.view, w.data.base], ["cite", "https://127.0.0.1:23121"]);
    await w.press("insert", [A]);
    assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
    assert.equal(office.window, null);
    flor.selected = [B];
    if (web) doc.open = doc.slides[1].id;
    doc.at(box(1), "Gels");
    assert.equal(await office.click("insertSelected"), null);
    assert.equal(box(1).string, "Gels [2] work too.");
  });
}

test("styles, and citations in the text: numbers, or author and year where the style can", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  await office.click("citeAuthorYear");
  assert.match(problemOf(office.window), /style numbers its citations/);
  assert.equal(await office.click("styleApa"), null);
  assert.equal(box(0).string, "PFAS sorb onto carbon (Adams, 2020).");
  assert.equal(await office.click("citeNumbers"), null);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
  assert.equal(await office.click("citeAuthorYear"), null);
  const w = await office.click("styleMore");
  assert.deepEqual([w.view, w.data.current, w.data.markers], ["style", "apa", { can: true, value: "author-year", example: "(Kim et al., 2020)" }]);
  await w.press("changeMarkers", "numbers");
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
  await office.click("styleAcs");
  assert.match(problemOf(office.window), /isn't installed/);
});

test("Update: quiet when all is well, a window when something was changed by hand or nothing is cited", async () => {
  await office.click("updateCitations");
  assert.match(problemOf(office.window), /No citations yet/);
  flor.selected = [A];
  await office.click("insertSelected");
  assert.equal(await office.click("updateCitations"), null);
  assert.equal(await office.click("addReferences"), null);
  assert.equal(doc.slides.length, 3);
});

test("links are a preference; the details say what this file carries", async () => {
  const w = await office.click("preferences");
  assert.deepEqual([w.view, w.data.connected, w.data.links], ["preferences", true, true]);
  await w.press("setLinks", false);
  await w.press("preferences");
  assert.equal(w.answer.value.links, false);
  assert.match(w.answer.value.details.join("\n"), /This file: 0 stored reference/);
  flor.selected = [A];
  await office.click("insertSelected");
  assert.deepEqual(box(0).text.links, []);
});

test("without Florilegium: what needs it says so, the rest works", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  assert.equal(await office.click("goToFlorilegium"), null);
  assert.deepEqual(flor.shown, [""]);
  flor.running = false;
  assert.equal(await office.click("updateCitations"), null);
  for (const name of ["insertSelected", "goToFlorilegium", "styleApa"]) {
    await office.click(name);
    assert.match(problemOf(office.window), /isn't running/, name);
  }
});

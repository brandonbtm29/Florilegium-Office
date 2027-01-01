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
async function start({ style = "styleNature", ...options } = {}) {
  doc = new Doc(["PFAS sorb onto carbon.", "Gels work too."], options).install();
  if (doc.web) doc.open = doc.slides[0].id;
  office = installOffice({ platform: doc.web ? "OfficeOnline" : "Mac" });
  flor = installFlorilegium({ papers, styles });
  const kept = new Map();
  globalThis.localStorage = { getItem: (k) => (kept.has(k) ? kept.get(k) : null), setItem: (k, v) => kept.set(k, v) };
  console.error = () => {};
  await import(`../powerpoint/host.js?test=${round++}`);
  if (style) await office.click(style);
  doc.at(box(0), "carbon");
}
const box = (i) => doc.slides[i].shapes[0];
const foot = (i) => (doc.slides[i].shapes.find((s) => s.tags.has("FLOR_SOURCES")) || { string: "" }).string;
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

test("the usual slide style: a new presentation's citations go to the foot, and the windows say so", async () => {
  await start({ style: "" });
  const w = await office.click("insertCitation");
  assert.match(w.data.where, /^The reference goes to the foot of the open slide\./);
  await w.press("insert", [A]);
  assert.equal(office.window, null);
  assert.equal(box(0).string, "PFAS sorb onto carbon.");
  assert.match(foot(0), /^Adams, A\. Paper RADAMS22222\. Test Journal 2020, 1$/);
  flor.selected = [A];
  await office.click("insertSelected");                        // again on the same slide: nothing changes, so that is said
  assert.match(problemOf(office.window), /cited on this slide already/);
  await office.click("citeNumbers");
  assert.match(problemOf(office.window), /can't tell where in the text/);
  const s = await office.click("styleMore");
  assert.deepEqual([s.data.current, s.data.markers.value, s.data.styles[0]], ["slide-titles", "none", { id: "slide-titles", title: "Paper titles at the foot (for slides)", own: true }]);
  assert.equal(s.data.styles.length, 1 + Object.keys(styles).length);
  await office.click("styleApa");
  assert.match(problemOf(office.window), /can't tell where in the text/);
  assert.match((await office.click("preferences")).data.details.join("\n"), /markers none/);
});

test("the slide style in a presentation with citations in the text: asked first, also without Florilegium", async () => {
  flor.selected = [A];
  await office.click("insertSelected");
  flor.running = false;
  let w = await office.click("styleTitles");
  assert.deepEqual([w.view, w.data.offer.choices.map((c) => c.text)], ["report", ["Cancel", "Take them out"]]);
  assert.match(w.data.offer.text, /The citations of 1 paper go out of it/);
  await w.press("takeOffer", "");
  assert.equal(office.window, null);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
  w = await office.click("styleMore");
  assert.deepEqual([w.data.base, w.data.styles.map((s) => s.id)], [null, ["slide-titles", "nature"]]);
  await w.press("changeStyle", "slide-titles");
  w = office.window;
  assert.equal(w.view, "report");
  await w.press("takeOffer", w.data.offer.choices[1].value);
  assert.equal(office.window, null);
  assert.equal(box(0).string, "PFAS sorb onto carbon.");
  assert.match(foot(0), /^Adams/);
});

test("papers behind the last of two lists: told by Update, not after every citation", async () => {
  doc.addSlide("The end.");
  doc.open = doc.slides[1].id;
  for (const i of [0, 1, 2]) {
    flor.selected = [[A, B, A][i]];
    doc.open = doc.slides[i].id;
    doc.at(box(i), ["carbon", "Gels", "end"][i]);
    await office.click("insertSelected");
  }
  await office.click("addReferences");
  doc.slides.push(doc.slides.splice(2, 1)[0]);                 // the third slide goes behind the list
  doc.open = doc.slides[0].id;
  assert.equal(await office.click("addReferences"), null);      // 0 L 1 L 2
  assert.equal(doc.slides.length, 5);
  await office.click("updateCitations");
  assert.match(problemOf(office.window), /^2 references on 3 slides, in 2 lists with their own numbers\. Slide 5 comes after the last References slide/);
});

test("a title at the foot changed by hand is put right, and a window says so; the next Update is quiet", async () => {
  await start({ style: null });
  flor.selected = [A];
  await office.click("insertSelected");
  const had = foot(0);
  doc.slides[0].shapes.find((s) => s.tags.has("FLOR_SOURCES")).edit("Paper", "My paper");
  await office.click("updateCitations");
  assert.match(problemOf(office.window), /Slide 1: the line of Adams 2020 was changed by hand: “.*My paper.*”\. It's as the style has it again\./);
  assert.equal(foot(0), had);
  assert.equal(await office.click("updateCitations"), null);
});

test("a line deleted at the foot is told each time it happens, also after a citation on another slide", async () => {
  await start({ style: null });
  doc.addSlide("Another slide.");
  for (const i of [0, 1, 0]) {
    for (const slide of [0, 1]) {
      doc.open = doc.slides[slide].id;
      flor.selected = [A];
      await office.click("insertSelected");
    }
    doc.slides[i].shapes.find((s) => s.tags.has("FLOR_SOURCES")).edit(foot(i), "");
    doc.slides[2].shapes.splice(1);                            // or it would say that B is cited there already
    doc.open = doc.slides[2].id;
    flor.selected = [B];
    const w = await office.click("insertSelected");
    assert.match(w ? problemOf(w) : "", new RegExp(`Slide ${i + 1}: the line of Adams 2020 isn't at the foot any more`));
    await office.click("updateCitations");
  }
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

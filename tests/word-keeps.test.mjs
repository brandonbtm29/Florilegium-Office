// What a person must never lose in Word, and what must never come out wrong without a word: markers and citations while the person goes
// on typing or presses Undo (word/document.js, session.js, instant.js), against the stand-in for Word.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { createInstant } from "../word/instant.js";
import { createSession, describe } from "../word/session.js";
import { ITEM_URI, citationCode, newCitation, newPrefs, parseCitation, prefsProperties } from "../word/zotero.js";
import { FakeWord, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const [A, B, C] = ["RAB12CD34E", "RK4QG6M7SERLG", "RZAAAA2222"];
const PAPERS = Object.fromEntries([[A, "Adams", 2020], [B, "Brown", 2019], [C, "Clark", 2021]].map(([id, family, year]) => [id, { id,
  type: "article-journal", title: `Paper ${family}`, author: [{ family, given: "Q." }], "container-title": "Test Journal", issued: { "date-parts": [[year]] } }]));
const STYLES = { apa: read("./fixtures/apa.csl"), nature: read("./fixtures/nature.csl") };
const LIST = ' ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY ';
const library = {
  items: async (_b, ids) => ({ items: ids.filter((i) => PAPERS[i]).map((i) => PAPERS[i]), missing: ids.filter((i) => !PAPERS[i]), retracted: [] }),
  style: async (_b, id) => ({ id, title: id, xml: STYLES[id], parent: "", default_locale: "" }),
  locale: async (_b, lang) => ({ lang, xml: read("../vendor/locales-en-US.xml") }),
};
const marker = (id) => `[[flor: ${PAPERS[id].author[0].family} #${id}]]`;
const cited = (id, text = "[?]") => ({ code: citationCode(newCitation([{ id, uris: [ITEM_URI + id], itemData: PAPERS[id] }])), text });

let word;
let session;
let instant;                                           // While You Write, with a clock that only moves when told
let timers;
function start(style = "apa") {
  word = new FakeWord().install();
  session = createSession({ doc, library, usEnglish: async () => read("../vendor/locales-en-US.xml") });
  session.connect("https://127.0.0.1:23121");
  const p = newPrefs();
  Object.assign(p.style, { id: `http://www.zotero.org/styles/${style}`, locale: "en-US" });
  for (const { key, value } of prefsProperties(p)) word.properties.set(key, value);
  let now = 0;
  timers = [];
  instant = createInstant({ look: () => session.look(), update: () => session.refresh({ meanwhile: true }), clock: () => now,
    later: (f, ms) => { const t = { f, at: now + ms }; timers.push(t); return t; }, forget: (t) => { timers = timers.filter((x) => x !== t); } });
  instant.pause = async () => {                        // a change, and then a long pause
    instant.touched();
    now += 60000;
    timers.splice(0).forEach((t) => t.f());
    await instant.during(async () => ({ cites: undefined })).catch(() => {});
  };
}
beforeEach(async () => { start(); await doc.readDocument({ typed: true }); });      // document.js remembers what stood in the last document
const said = (r) => describe(r).map((l) => l.text).join("\n");
const cites = () => word.fields.filter((f) => f.code.includes("ZOTERO_ITEM"));
const numbers = () => cites().map(shown).join(" ");
const everything = () => word.stories.map((s) => word.text(s)).join("");
const inside = () => word.stories.map((s) => s.nodes.map((n) => ({ begin: "{", sep: "|", end: "}", ch: n.c }[n.t] || "")).join("")).join("");
function type(text) {
  const { story, b } = word.selection;
  const i = story.at(b);
  story.nodes.splice(i, 0, ...[...text].map((c) => ({ t: "ch", c, fmt: {} })));
  word.selection = story.range(i + text.length, i + text.length);
}
function erase(text) {
  const i = word.body.find(text) + 1;
  const { nodes } = word.body;
  let left = text.length;
  for (let k = i - 1; left; k -= 1) if (nodes[k].t === "ch") { nodes.splice(k, 1); left -= 1; }
}
// Something the person does just before the `n`th round trip from here on.
function during(n, act) {
  const from = word.log.syncs;
  word.beforeSync = (k) => { if (k === from + n) act(); };
}

// ------------------------------------------------------------------ text markers
test("a citation inside a text marker: the marker stays, so that citation stays too, and Cite doesn't go in one", async () => {
  word.paragraph([`One [[flor: Adams #${A}, `, cited(B), "]]."]);
  let r = await session.refresh();
  assert.equal(cites().length, 1);
  assert.match(everything(), /One \[\[flor: Adams #RAB12CD34E, \(Brown, 2019\)\]\]/);
  assert.match(said(r), /there is a citation, a link, another field, a note or a picture in it\. Move that out of the brackets/);
  start();
  word.paragraph(`One ${marker(A)} two.`);
  await session.setInstant("off");                     // a marker waits for Update
  word.cursor("[[flor: Ad");
  await assert.rejects(session.insert([B]), /The cursor is inside a text marker.*Click behind its last bracket/);
  await session.setInstant("");
  await assert.rejects(session.insert([B]), /The cursor is inside a text marker/);
  assert.equal(everything(), `One ${marker(A)} two.\r`);
  r = await session.refresh();
  assert.equal(everything(), "One (Adams, 2020) two.\r");
});

test("capitals in a marker: it is found", async () => {
  word.paragraph(`One [[Flor: Adams #${A}]] and [[FLOR: Brown #${B}]].`);
  assert.equal((await session.refresh()).markers.done, 2);
});

test("a marker that has lost a bracket says so, and the whole one behind it becomes a citation", async () => {
  word.paragraph(`One [[flor: Adams #${A} and ${marker(B)}.`).paragraph(`Two [[flor: Clark #${C}] end.`);
  let r = await session.refresh();
  assert.equal(r.markers.done, 1);
  assert.equal(everything(), `One [[flor: Adams #${A} and (Brown, 2019).\rTwo [[flor: Clark #${C}] end.\r`);
  assert.deepEqual(r.markers.left.map(({ text, why }) => [text, why]), [`[[flor: Adams #${A}`, `[[flor: Clark #${C}]`].map((text) => [text, "its ]] is missing"]));
  assert.match(said(r), /Left as text, its \]\] is missing: \[\[flor: Clark/);
  await instant.set(true);                                // and While You Write doesn't try it again and again
  await instant.pause();
  const { writes } = word.log;
  await instant.pause();
  assert.equal(word.log.writes, writes);
  word.cursor(`Clark #${C}]`); type("]");
  r = await session.refresh();
  assert.deepEqual([r.markers.done, r.markers.left.length], [1, 1]);
});

test("Cite over a selection of several paragraphs while a click only puts in text: it isn't taken for an equation", async () => {
  for (const [first, last] of [[`One ${marker(A)} and ${marker(B)} end.`, "Two end."], ["One end.", `Two ${marker(A)} and ${marker(B)} end.`]]) {
    start();
    word.paragraph(first).paragraph(last);
    await doc.writeSettings({ extras: { instant: "off", before: "at each click" } });
    word.selection = word.body.range(word.body.find("One "), word.body.find("Two ") + 1);
    await session.insert([C]);
    assert.equal(everything().match(/\[\[flor: Clark/g).length, 1);
    assert.equal(everything().match(/flor:/g).length, 3);
  }
});

test("a link, a cross-reference or a figure's number in a marker or behind a broken one: Word isn't asked about tracked changes there", async () => {
  for (const [code, text] of [[" REF _Ref123456 \\h ", "Figure 3"], [' HYPERLINK "https://example.org" ', "example.org"], [" SEQ Figure ", "3"]]) {
    const field = { code, text };
    start();
    word.paragraph([`One [[flor: Adams #${A}, `, field, "]] two."]).paragraph([`Three [[flor: Brown #${B}] as `, field, " shows."])
      .paragraph([`Four [[flor: Clark #${C}] and `, field, ` and ${marker(C)}.`]);
    const r = await session.refresh();                 // the stand-in hangs if it is asked
    assert.equal(r.markers.done, 1);
    assert.deepEqual(r.markers.left.map((m) => m.why.slice(0, 19)).sort(), ["its ]] is missing", "its ]] is missing", "there is a citation"]);
    assert.equal(word.fields.filter((f) => f.code === code).length, 3);
    await session.look();
    await session.overview();
  }
});

test("a broken marker that was deleted with Track Changes isn't named, whatever stands behind it", async () => {
  const text = `[[flor: Brown #${B}] as `;
  word.paragraph([`One ${text}`, { code: " REF _Ref123456 \\h ", text: "Figure 3" }, " shows."]);
  const end = word.body.find(text);
  for (let i = end; i > end - text.length; i -= 1) word.body.nodes[i].gone = true;
  assert.deepEqual((await session.refresh()).markers.left, []);
});

test("a broken marker is told about in the same words, whatever comes behind it", async () => {
  start("nature");
  word.paragraph(["One ", cited(B), "."]).paragraph([`Two [[flor: Adams #${A}] and `, cited(C), " end."]);
  const first = said(await session.refresh());
  assert.match(first, new RegExp(`its \\]\\] is missing: \\[\\[flor: Adams #${A}\\]$`, "m"));
  word.cursor("] and ");
  type("gels ");
  word.cursor("One ");
  await session.insert([A]);
  assert.equal(numbers(), "1 2 3");
  const left = (r) => describe(r).map((m) => m.text).filter((t) => t.startsWith("Left as text")).join();
  const next = left(await session.refresh());
  assert.ok(next && first.includes(next), next);
});

for (const balloons of [false, true]) test(`a marker with letters deleted in it, or all of it: ${balloons ? "with deletions in balloons it is what the person sees" : "it waits until that is accepted"}`, async () => {
  word.balloons = balloons;
  word.paragraph(`One [[flor: Adams #${A}, p. 1215]] two ${marker(B)} three ${marker(C)}.`);
  const { nodes } = word.body;
  const at = word.body.find("p. 12");
  nodes[at].gone = true; nodes[at - 1].gone = true;    // "p. 12" is "p. 15" now
  const end = word.body.find(marker(B));
  for (let i = end; i > end - marker(B).length; i -= 1) nodes[i].gone = true;
  const r = await session.refresh();
  if (balloons) {
    assert.deepEqual([r.markers.done, r.markers.left.length, cites().length], [2, 0, 2]);
    assert.match(shown(cites()[0]), /15\)$/);
    return;
  }
  assert.deepEqual([r.markers.done, r.markers.left.length, cites().length], [1, 2, 1]);
  assert.match(said(r), /it has tracked changes\. Accept or reject them first/);
  word.body.nodes = word.body.nodes.filter((n) => !n.gone);                   // accepted
  assert.deepEqual([(await session.refresh()).markers.done, cites().length], [1, 2]);
});

test("a marker typed with Track Changes on, one with letters added, one without its end that was deleted, and one with a citation in it", async () => {
  word.paragraph(`One ${marker(A)} two ${marker(B)} three [[flor: Clark #${C}] end`).paragraph(["Four [[flor: x ", cited(B), `#${C}]].`]);
  const { nodes } = word.body;
  const letters = (text, what) => { const end = word.body.find(text); for (let i = end; i > end - text.length; i -= 1) nodes[i][what] = true; };
  letters(marker(A), "came");
  letters("own", "came");
  letters(`[[flor: Clark #${C}] end`, "gone");
  const r = await session.refresh();
  assert.equal(r.markers.done, 2);
  assert.deepEqual(r.markers.left.map((m) => m.why), ["there is a citation, a link, another field, a note or a picture in it. Move that out of the brackets"]);
});

test("a marker typed at the end of the reference list: Cite leaves it and says so once, Update says that it took it out, While You Write leaves the list", async () => {
  for (const id of [A, "RZZZZ9999"]) {
    start();
    word.paragraph(["One ", cited(A), "."]).paragraph([{ code: LIST, text: "old" }]);
    await session.refresh({ thorough: true });
    const list = word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
    const before = shown(list);
    word.cursorIn(list, "end");
    type(` [[flor: x #${id}]]`);
    await session.refresh({ meanwhile: true });
    assert.equal(shown(list), `${before} [[flor: x #${id}]]`);
    const stands = /1 text marker stands in the reference list.*x #.*Put it in the text instead/;
    assert.match(said(await session.refresh()), stands);
    assert.doesNotMatch(said(await session.refresh()), stands);
    assert.deepEqual([shown(list), cites().length], [`${before} [[flor: x #${id}]]`, 1]);
    const r = await session.refresh({ thorough: true });
    assert.deepEqual([shown(list), cites().length, r.typedOver], [before, 1, []]);
    assert.match(said(r), /1 text marker stood in the reference list.*x #.*Put it in the text instead/);
  }
});

test("a broken marker in the reference list: Cite and Update name it too, and While You Write leaves the list", async () => {
  for (const text of [`[[flor: x #${C}]`, `[[flor: x [2020] #${C}]]`, `[[flor: x #${C}`]) {
    start();
    word.paragraph(["One ", cited(A), " and ", cited(B), "."]).paragraph([{ code: LIST, text: "old" }]);
    await session.refresh({ thorough: true });
    const list = word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
    const before = shown(list);
    word.cursorIn(list, "end");
    type(` ${text}`);
    await session.refresh({ meanwhile: true });
    assert.equal(shown(list), `${before} ${text}`);
    assert.match(said(await session.refresh()), /1 text marker stands in the reference list.*\[\[flor: x.*Put it in the text instead/);
    assert.deepEqual([shown(list), cites().length], [`${before} ${text}`, 2]);
    const r = await session.refresh({ thorough: true });
    assert.deepEqual([shown(list), cites().length, r.markers.left, r.typedOver.length], [before, 2, [], Number(text.includes("[2020]"))]);
    assert.match(said(r), /1 text marker stood in the reference list.*\[\[flor: x.*Put it in the text instead/);
  }
});

test("a marker that Undo had brought back goes, and then something fails: the next Update still says so", async () => {
  word.paragraph(`One ${marker(A)}.`).paragraph([{ code: LIST, text: "old" }]);
  word.past = [];
  await session.refresh();
  while (!everything().includes("flor")) word.undo();
  const { applyPlan } = doc;
  session = createSession({ doc: { ...doc, applyPlan: async (...all) => { if (word.fails) { word.fails = false; throw new Error("busy"); } return applyPlan(...all); } },
    library, usEnglish: async () => read("../vendor/locales-en-US.xml") });
  session.connect("https://127.0.0.1:23121");
  word.fails = true;
  await assert.rejects(session.refresh(), /busy/);
  assert.doesNotMatch(everything(), /flor/);
  assert.match(said(await session.refresh()), /Undo had brought back 1 text marker beside its citation/);
  assert.doesNotMatch(said(await session.refresh()), /Undo had brought back/);
});

test("Word doesn't look for markers this time: Update says so", async () => {
  word.paragraph(["One ", cited(B), ` and ${marker(A)}.`]);
  word.refuseSearch = true;
  assert.equal(describe(await session.refresh()).find((l) => /couldn't look for text markers/.test(l.text)).kind, "problem");
});

test("what an Undo of Cite left, [?], goes at the next Update, also when it is all there is, and Update says so", async () => {
  word.paragraph("One .");
  word.past = [];
  word.cursor("One ");
  await session.insert([A]);
  while (!word.fields.some((f) => /QUOTE/.test(f.code))) word.undo();
  assert.equal(everything(), "One [?].\r");
  const r = await session.refresh();
  assert.equal(everything(), "One .\r");
  assert.match(said(r), /Took out 1 unfinished citation, \[\?\]/);
});

// Undo until the new citation says "[?]": a field that is no citation yet. The cursor is then in it, at its end or right behind it.
async function undoneCite(text = "One .", after = "One ") {
  word.paragraph(text);
  word.past = [];
  word.cursor(after);
  await session.insert([A]);
  while (!word.fields.some((f) => /QUOTE/.test(f.code))) word.undo();
  return word.fields.find((f) => /QUOTE/.test(f.code));
}
const PLACES = { inside: (f) => word.cursorIn(f), "at its end": (f) => word.cursorIn(f, "end"), behind: (f) => word.cursorBeside(f), "in front": (f) => word.cursorBeside(f, false) };
const quoted = () => word.fields.filter((f) => /QUOTE/.test(f.code)).length;

test("typed into what an Undo of Cite left, [?]: the words stay as text, and only the [?] goes", async () => {
  for (const [place, put] of Object.entries(PLACES)) {
    for (const mode of ["", "off"]) {
      start("nature");
      const f = await undoneCite();
      await session.setInstant(mode);
      put(f);
      type(" some words");
      const before = everything().replace("[?]", "");       // between the brackets, they are the person's words too
      const r = await session.refresh();
      assert.deepEqual([everything(), word.fields.length], [before, 0], `${place}, ${mode}`);
      assert.match(said(r), /Took out 1 unfinished citation/);
      assert.match(said(await session.refresh()), /^No citations in this document yet/);
    }
  }
  // Letters of "[?]" that are gone, a new paragraph, and a text marker, which becomes a citation all the same.
  start("nature");
  let f = await undoneCite();
  word.cursorIn(f);
  erase("?]");
  type("see Adams");
  assert.equal(everything(), "One [see Adams.\r");
  await session.refresh();
  assert.deepEqual([everything(), word.fields.length], ["One [see Adams.\r", 0]);
  start("nature");
  f = await undoneCite();
  word.cursorIn(f, "end");
  type(` and ${marker(B)}`);
  await session.refresh();
  assert.deepEqual([everything(), quoted(), cites().length], ["One  and 1.\r", 0, 1]);
});

test("cited again with the cursor in what an Undo of Cite left: the citation goes in its place, and stays", async () => {
  for (const [place, put] of Object.entries(PLACES)) {
    for (const mode of ["", "off", "text"]) {
      start("nature");
      const f = await undoneCite("One . Two .");
      await session.setInstant(mode);
      put(f);
      await session.insert([B]);
      const text = mode === "text" ? "[[flor: Brown 2019 #" + B + "]]" : "1";
      assert.deepEqual([everything(), quoted()], [`One ${text}. Two .\r`, 0], `${place}, ${mode}`);
      await session.refresh();
      assert.deepEqual([everything(), cites().length], ["One 1. Two .\r", 1], `${place}, ${mode}`);
    }
  }
  start("nature");                                             // with words in it, which stay
  const f = await undoneCite();
  word.cursorIn(f, "end");
  type(" as shown by ");
  await session.insert([B]);
  assert.deepEqual([everything(), quoted()], ["One  as shown by 1.\r", 0]);
});

test("a citation in what an Undo of Cite left, as from a paste, or words in a Word that can't make text of a field: it stays, and Update says so", async () => {
  start("nature");
  const f = await undoneCite("One . Two .");
  const { nodes } = word.body;
  const g = { code: cited(B).code, story: word.body };
  nodes.splice(nodes.findIndex((n) => n.t === "end" && n.f === f), 0, { t: "begin", f: g }, { t: "sep", f: g }, ...[..."(?)"].map((c) => ({ t: "ch", c, fmt: {} })), { t: "end", f: g });
  let r = await session.refresh({ answers: new Map() });
  assert.deepEqual([cites().length, quoted()], [1, 1]);
  assert.match(said(r), /Left as it is: an unfinished citation, \[\?\], with something of yours in it: "\[\?\]\(.*Cut out what you want/);
  assert.doesNotMatch(said(r), /Took out/);
  word.cursorIn(f);                                    // and no other citation goes in there
  await assert.rejects(session.insert([C]), /inside an unfinished citation, \[\?\]\. Click beside it/);
  assert.deepEqual([cites().length, quoted()], [1, 1]);
  word.cursorIn(f, "end");
  await assert.rejects(session.insert([C]), /inside an unfinished citation/);
  assert.deepEqual([cites().length, quoted()], [1, 1]);

  for (const how of ["old", "GeneralException", "quietly"]) {
    start("nature");
    if (how === "old") word.can.WordApiDesktop = 1.3; else word.refuseUnlink = how;
    word.cursorIn(await undoneCite(), "end");
    type(" my words");
    r = await session.refresh();
    assert.match(everything(), /^One (\[\?\])? my words\.\r$/, how);
    assert.match(said(r), /Left as it is: an unfinished citation/, how);
    assert.doesNotMatch(said(r), /Took out/, how);
  }
});

test("one [?] in another one: both go, and what was typed stays", async () => {
  start("nature");
  const f = await undoneCite();
  const { nodes } = word.body;
  const g = { code: f.code, story: word.body };
  nodes.splice(nodes.findIndex((n) => n.t === "end" && n.f === f), 0, { t: "begin", f: g }, { t: "sep", f: g }, ...[..."[?]"].map((c) => ({ t: "ch", c, fmt: {} })), { t: "end", f: g },
    { t: "ch", c: "x", fmt: {} });
  assert.equal(everything(), "One [?][?]x.\r");
  assert.match(said(await session.refresh()), /Took out 2 unfinished citations/);
  assert.deepEqual([everything(), word.fields.length], ["One x.\r", 0]);
});

test("typed into [?] while Update takes it out: no letter is lost, whenever it happens", async () => {
  for (const words of ["", " more"]) {
    for (let n = 1; n < 16; n += 1) {
      start("nature");
      const f = await undoneCite();
      word.cursorIn(f, "end");
      if (words) type(words);
      let typed = "";
      during(n, () => { typed = "XYZ"; type(typed); });
      await session.refresh();
      word.beforeSync = null;
      await session.refresh();
      assert.deepEqual([everything(), word.fields.length], [`One ${words}${typed}.\r`, 0], `${n}`);
    }
  }
});

test("letters typed one by one while Update takes [?] out: they stay in order, and none of them is selected", async () => {
  for (const place of ["inside", "at its end", "behind"]) {
    for (let n = 1; n < 16; n += 1) {
      start("nature");
      PLACES[place](await undoneCite("One "));
      const typed = [..."abcdef"];
      const from = word.log.syncs + n;
      word.beforeSync = (k) => { if (k >= from && typed.length) type(typed.shift()); };
      await session.refresh();
      word.beforeSync = null;
      type(typed.join(""));
      await session.refresh();
      assert.deepEqual([everything().replace(/[[?\]]/g, ""), word.fields.length], ["One abcdef\r", 0], `${place}, ${n}`);
    }
  }
});

test("a ? typed in the place of [?], or any other of its letters: it is the person's, and stays", async () => {
  for (const text of ["?", "]", "[]", "[?"]) {
    for (const how of ["update", "cite", "off"]) {
      start("nature");
      const f = await undoneCite("Does it sorb Yes.", "sorb");
      if (how === "off") await session.setInstant("off");
      word.cursorIn(f, "end");
      erase("[?]");
      type(text);
      if (how === "update") await session.refresh(); else await session.insert([B]);
      assert.deepEqual([everything(), quoted()], [`Does it sorb${text}${how === "update" ? "" : "1"} Yes.\r`, 0], `${text}, ${how}`);
    }
  }
  start("nature");                                     // a [?] of their own beside it: nothing tells which is which
  const f = await undoneCite();
  word.cursorIn(f, "end");
  type(" (as in [?])");
  assert.match(said(await session.refresh()), /Left as it is: an unfinished citation.*as in/);
  assert.equal(everything(), "One [?] (as in [?]).\r");
});

test("words in [?] that were deleted with Track Changes stay until that is accepted, also when Word shows them in balloons", async () => {
  for (const balloons of [true, false]) {
    start("nature");
    const f = await undoneCite();
    word.balloons = balloons;
    word.cursorIn(f, "end");
    type(" my words");
    const { nodes } = word.body;
    const from = nodes.findIndex((n) => n.t === "end" && n.f === f) - " my words".length;
    nodes.slice(from, from + 9).filter((n) => n.t === "ch").forEach((n) => { n.gone = true; });
    await session.refresh();
    assert.equal(quoted(), 0);
    assert.match(word.body.nodes.filter((n) => n.t === "ch").map((n) => n.c).join(""), /^One  ?my words?\.\r$/, `${balloons}`);
  }
});

test("a text marker in a [?] that has to stay: it stays as text too, and Update says so", async () => {
  for (const how of ["old", "field", "once"]) {
    start("nature");
    const f = await undoneCite("One . Two .");
    word.cursorIn(f, "end");
    type(` as in ${marker(B)}`);
    if (how === "old") word.can.WordApiDesktop = 1.3;
    if (how === "field") {
      const { nodes } = word.body;
      const g = { code: " REF _Ref1 \\h ", story: word.body };
      nodes.splice(nodes.findIndex((n) => n.t === "end" && n.f === f), 0, { t: "begin", f: g }, { t: "sep", f: g }, { t: "ch", c: "3", fmt: {} }, { t: "end", f: g });
    }
    if (how === "once") word.refuseUnlink = "GeneralException";
    const r = await session.refresh();
    assert.deepEqual([cites().length, quoted()], [0, 1], how);
    assert.match(said(r), /Left as text, it stands in an unfinished citation, \[\?\]: \[\[flor: Brown/, how);
    if (how !== "once") continue;
    word.refuseUnlink = "";
    await session.refresh();
    assert.deepEqual([everything().replace(/ +/g, " "), cites().length, quoted()], ["One as in 1. Two .\r", 1, 0]);
  }
});

test("a text marker that begins in [?] and ends behind it, or in a citation: Word isn't asked what would freeze it", async () => {
  for (const on of [false, true]) {
    start("nature");
    await instant.set(on);
    const f = await undoneCite("One . Two .");
    word.cursorIn(f, "end");
    type(` as in [[flor: Brown #${B}`);
    word.cursorBeside(f);
    type("]]");
    if (on) { await instant.pause(); assert.equal(cites().length, 0); }
    await session.refresh();
    assert.deepEqual([everything(), quoted()], ["One  as in 1. Two .\r", 0]);
  }
  start("nature");
  word.paragraph(["One ", cited(A, "1"), " end."]);
  word.cursorIn(cites().length ? word.fields[0] : null);
  type(`[[flor: Brown #${B}`);
  word.cursorBeside(word.fields[0]);
  type("]]");
  const r = await session.refresh();
  assert.match(said(r), /Left as text, there is a citation/);
});

test("a new paragraph in [?]: Cite further down doesn't go in there, in a footnote neither", async () => {
  start("nature");
  const f = await undoneCite("One . Two .");
  word.cursorIn(f, "end");
  type(" was shown before.\rA new paragraph");
  await session.insert([B]);
  type(" and more");
  await session.insert([C]);
  assert.deepEqual([everything(), quoted(), cites().length], ["One  was shown before.\rA new paragraph1 and more2. Two .\r", 0, 2]);
  start("nature");
  word.paragraph(["Text", { note: ["See ."] }, "."]);
  const { story } = word.notes.Footnote[0];
  word.past = [];
  word.cursor("See ", story);
  await session.insert([A]);
  while (!word.fields.some((x) => /QUOTE/.test(x.code))) word.undo();
  const g = word.fields.find((x) => /QUOTE/.test(x.code));
  word.cursorIn(g, "end");
  type(" and more.\rThen ");
  await session.insert([B]);
  assert.deepEqual([word.text(story).trim(), quoted(), cites().length], ["See  and more.\rThen 1.", 0, 1]);
});

test("[?] somewhere else in the document: Cite doesn't touch it", async () => {
  start("nature");
  await undoneCite("One . Two .");
  word.paragraph("Three .");
  word.cursor("Three ");
  const { past } = word;
  await session.setInstant("off");
  await session.insert([B]);
  assert.deepEqual([everything(), quoted(), past === word.past], ["One [?]. Two .\rThree 1.\r", 1, true]);
});

test("Word doesn't search: a [?] stops neither Update nor Cite", async () => {
  start("nature");
  await undoneCite("One . Two .");
  word.paragraph(["Three ", cited(B, "[?]"), "."]);
  word.refuseSearch = true;
  const r = await session.refresh();
  assert.deepEqual([everything(), quoted()], ["One . Two .\rThree 1.\r", 0]);
  assert.match(said(r), /couldn't look for text markers/);
});

test("Update stops after it took a [?] out: the next one still says so, and While You Write doesn't use that up", async () => {
  start("nature");
  await undoneCite("One . Two .");
  word.paragraph(["Three ", cited(B, "[?]"), "."]);
  const { clearUnfinished } = doc;
  let fails = true;
  session = createSession({ doc: { ...doc, clearUnfinished: async (...all) => { const done = await clearUnfinished(...all); if (fails) word.cursor("Two "); return done; },
    applyPlan: async (...all) => { if (fails) { fails = false; throw new Error("busy"); } return doc.applyPlan(...all); } }, library, usEnglish: async () => read("../vendor/locales-en-US.xml") });
  session.connect("https://127.0.0.1:23121");
  await assert.rejects(session.refresh(), /busy/);
  assert.equal(quoted(), 0);
  await session.refresh({ meanwhile: true });
  assert.match(said(await session.refresh()), /Took out 1 unfinished citation/);
  assert.doesNotMatch(said(await session.refresh()), /Took out/);
});

test("While You Write: the same marker typed somewhere else than in a [?] becomes a citation", async () => {
  start("nature");
  await instant.set(true);
  const f = await undoneCite("One . Two .");
  word.cursorIn(f, "end");
  type(` as in ${marker(B)}`);
  await instant.pause();
  await instant.pause();
  word.paragraph(`Three ${marker(B)}.`);
  word.cursor("Three ");
  for (let i = 0; i < 3; i += 1) await instant.pause();
  assert.deepEqual([everything(), quoted()], [`One [?] as in ${marker(B)}. Two .\rThree 1.\r`, 1]);
});

test("Insert Reference List again after an Undo of it: the list isn't put into what is left, [?]", async () => {
  for (const isEmpty of [true, false]) {
    start("nature");
    word.paragraph(["One ", cited(A, "1"), "."]).paragraph("").paragraph("The end.");
    word.past = [];
    const at = word.body.find("The end.") - 8;
    word.selection = word.body.range(at, at);
    await session.addList();
    while (!word.fields.some((f) => /QUOTE/.test(f.code))) word.undo();
    const f = word.fields.find((x) => /QUOTE/.test(x.code));
    word.cursorIn(f, "end");
    if (isEmpty) erase("[?]");
    await session.addList();
    assert.deepEqual([quoted(), word.fields.filter((x) => /BIBL/.test(x.code)).length], [0, 1]);
    assert.doesNotMatch(said(await session.refresh()), /unfinished/);
    assert.match(everything(), /^One 1\.\r1\.\tAdams.*\rThe end\.\r$/);
  }
});

test("While you write leaves [?] alone: the person may be typing in it. A text marker in there waits for a click on Update", async () => {
  start("nature");
  await instant.set(true);
  const f = await undoneCite();
  await instant.pause();
  assert.equal(everything(), "One [?].\r");
  word.cursorIn(f, "end");
  type(` as in ${marker(B)}`);
  for (let i = 0; i < 3; i += 1) await instant.pause();
  assert.deepEqual([everything(), cites().length], [`One [?] as in ${marker(B)}.\r`, 0]);
  await session.refresh();
  assert.deepEqual([everything(), word.fields.length], ["One  as in 1.\r", 1]);
});

test("a page typed into a marker while Update works: it stays as text, and Update says so", async () => {
  for (let n = 1; n < 12; n += 1) {
    start();
    word.paragraph(`One ${marker(A)} two. Three ${marker(B)}.`);
    await doc.readDocument({ typed: true });
    during(n, () => { word.cursor(`#${A}`); type(", p. 7"); });
    let r = null;
    try { r = await session.refresh(); } catch (err) { assert.match(err.message, /document changed/); }
    word.beforeSync = null;
    // Either it came in time and is in the citation, or it stands there, or it was typed behind a marker that is a citation already.
    if (everything().includes("[[flor: Adams")) assert.match(everything(), /\[\[flor: Adams #RAB12CD34E(, p\. 7)?\]\]/, `${n}`);
    else assert.ok(everything().includes("7") || !r, `${n}: ${everything()}`);
    await session.refresh();
    assert.equal(cites().length, 2, `${n}: ${inside()}`);
  }
});

test("Undo pressed while a marker is being converted: the marker or its citation is there, whenever it happens", async () => {
  for (let n = 1; n < 14; n += 1) {
    start();
    word.paragraph(`One ${marker(A)} two.`);
    word.past = [];
    during(n, () => { if (word.past.length) word.undo(); });
    try { await session.refresh(); } catch (err) { assert.match(err.message, /document changed|didn't|Undo/, `${n}: ${err.message}`); }
    word.beforeSync = null;
    assert.ok(everything().includes(marker(A)) || cites().length === 1, `${n}: ${inside()}`);
    await session.refresh();
    assert.deepEqual([everything(), cites().length], ["One (Adams, 2020) two.\r", 1], `${n}`);
  }
});

test("the person types on behind the marker while it is converted: the letters stay in order, behind the citation", async () => {
  const words = " and more words";
  for (const from of [3, 5, 7]) {
    start();
    word.paragraph(`One ${marker(A)}`);
    word.cursor(marker(A));
    const typed = [...words];
    const at = word.log.syncs + from;
    word.beforeSync = (k) => { if (k >= at && typed.length) type(typed.shift()); };
    await session.refresh({ meanwhile: true });
    word.beforeSync = null;
    type(typed.join(""));
    await session.refresh({ meanwhile: true });        // a letter may have come between its looks: then it is for the next time
    assert.equal(everything(), `One (Adams, 2020)${words}\r`, `${from}`);
    assert.equal(shown(cites()[0]), "(Adams, 2020)");
  }
});

// ------------------------------------------------------------------ Undo of citations made into text
test("into text, some Undos, and Update at any of them: never a citation inside another one", async () => {
  for (const style of ["apa", "nature"]) for (const one of [true, false]) {
    const make = async () => {
      start(style);
      word.paragraph(["One ", cited(A), " two ", cited(B), "."]);
      await session.refresh();
      const before = everything();
      word.cursorIn(cites()[0]);
      word.past = [];
      await session.unformat({ one });
      return { before, steps: word.past.length };
    };
    const { steps } = await make();
    for (let k = 1; k <= steps; k += 1) {
      const { before } = await make();
      word.undo(k);
      const r = await session.refresh();
      assert.doesNotMatch(inside(), /\{[^}]*\{/, `${style} ${k} of ${steps}`);
      assert.deepEqual([everything(), cites().length, r.questions.length], [before, 2, 0], `${style} ${k} of ${steps}`);
    }
  }
});

test("a marker right in front of its citation: into text says so first, because both would become citations", async () => {
  word.paragraph(`One ${marker(A)} two.`);
  word.past = [];
  await session.refresh();
  while (!everything().includes("flor")) word.undo();
  assert.equal(cites().length, 1);
  const before = everything();
  await assert.rejects(session.unformat(), /A text marker stands right in front of a citation that says the same.*Nothing was changed/);
  assert.equal(everything(), before);
  assert.notEqual((await doc.readSettings()).extras.instant, "off");
});

test("all into text, then Undo until the citations are back: Cite puts in a citation again", async () => {
  await session.setInstant("on");
  word.paragraph(["One ", cited(A), ". Two ."]);
  await session.refresh();
  word.past = [];
  await session.unformat();
  word.undo(word.past.length);
  assert.equal(cites().length, 1);
  word.cursor("Two ");
  await session.insert([B]);
  assert.equal(everything(), "One (Adams, 2020). Two (Brown, 2019).\r");
  assert.equal((await doc.readSettings()).extras.instant, "on");
});

test("an Undo brings a marker back that knows a citation of Zotero's: its address isn't forgotten", async () => {
  const uris = ["http://zotero.org/users/1/items/ZZZZ1111", ITEM_URI + A];
  word.paragraph(["One ", { code: citationCode(newCitation([{ id: A, uris, itemData: PAPERS[A] }])), text: "(old)" }, "."]);
  await session.refresh();
  await session.unformat();
  word.past = [];
  await session.refresh();                             // the document needs nothing more for the way back now
  word.undo(word.past.length);
  await session.refresh();
  assert.deepEqual(parseCitation(cites()[0].code).data.citationItems[0].uris, uris);
});

// ------------------------------------------------------------------ what isn't Florilegium's, and what it can't read
test("a QUOTE field of the person's own that starts with [?] stays", async () => {
  for (const code of [' QUOTE "[?] what we don\'t know yet" ', ' QUOTE "[?]s" ']) {
    start();
    word.paragraph(["See ", { code, text: "[?] what" }, ` and ${marker(A)}.`]);
    await session.refresh();
    assert.deepEqual([word.fields.length, everything()], [2, "See [?] what and (Adams, 2020).\r"]);
  }
});

test("a citation that can't be read: no marker gets a number either, and they say why they wait", async () => {
  start("nature");
  word.paragraph([`One ${marker(B)}. Two `, cited(A, "1"), "."]).paragraph(["Bad ", { code: ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"x","citat', text: "9" }, "."]);
  const before = everything();
  const r = await session.refresh();
  assert.equal(everything(), before);
  assert.match(said(r), /Left as text, it waits for the citation that can't be read: \[\[flor: Brown/);
  assert.match(said(r), /Nothing was changed: 1 citation can't be read/);
  assert.equal((await session.refresh({ leaveBroken: true })).markers.done, 1);
});

test("a reference list in a footnote in front of the one in the text: both are written", async () => {
  word.paragraph(["One ", cited(A), " and ", cited(B), { note: ["See ", { code: LIST, text: "old list" }] }, "."]).paragraph([{ code: LIST, text: "old" }]);
  await session.refresh({ thorough: true });
  const lists = word.fields.filter((f) => f.code.includes("ZOTERO_BIBL")).map(shown);
  assert.equal(lists.length, 2);
  for (const l of lists) assert.match(l, /^Adams, Q\. \(2020\).*Brown, Q\. \(2019\)/s);
});

test("a citation from Mendeley with a text of the person's own: Update asks first", async () => {
  const mendeley = (manualFormatting) => ({ text: manualFormatting || "(Adams 2020)", code: `ADDIN CSL_CITATION ${JSON.stringify({
    citationItems: [{ id: "ITEM-1", itemData: PAPERS[A], uris: ["http://www.mendeley.com/documents/?uuid=1"] }],
    mendeley: { formattedCitation: "(Adams 2020)", plainTextFormattedCitation: "(Adams 2020)", ...(manualFormatting ? { manualFormatting } : {}) },
    properties: { noteIndex: 0 } })}` });
  word.paragraph(["As ", mendeley("Adams (2020)"), " says, and ", mendeley(), "."]);
  const r = await session.refresh();
  assert.deepEqual(r.questions.map((q) => [q.now, q.would]), [["Adams (2020)", "(Adams, 2020)"]]);
  assert.equal(everything(), "As Adams (2020) says, and (Adams, 2020).\r");
});

// ------------------------------------------------------------------ Undo of new numbers
test("an Undo that stops between a citation's text and its code: nobody changed it by hand, also after the next numbers", async () => {
  const make = async () => {
    start("nature");
    word.paragraph("One . Zero .").paragraph(["Old ", cited(A), " and ", cited(B), "."]);
    await session.refresh();
    word.past = [];
    word.cursor("One ");
    await session.insert([C]);
    return word.past.length;
  };
  const steps = await make();
  for (let k = 1; k <= steps; k += 1) {
    await make();
    word.undo(k);
    word.cursor("Zero ");
    const r = await session.insert([C]);               // the numbers move again
    assert.deepEqual([r.questions.length, r.odd.length], [0, 0], `${k} of ${steps}`);
    assert.match(numbers(), /^(1 )?1 2 3$/, `${k} of ${steps}`);
  }
  await make();                                        // what the person typed is still asked about
  const { nodes } = word.body;
  nodes.splice(nodes.findIndex((n) => n.t === "end" && n.f === cites()[1]), 0, { t: "ch", c: "!", fmt: {} });
  assert.equal((await session.refresh()).questions.length, 1);
});

// ------------------------------------------------------------------ Edit Citation
test("Edit Citation beside a marker that Undo brought back: Update still knows that the two are one", async () => {
  word.paragraph(`One ${marker(A)} two.`);
  word.past = [];
  await session.refresh();
  while (!everything().includes("flor")) word.undo();
  word.cursorIn(cites()[0]);
  const model = await session.openCitation();
  model.items[0].locator = "12";
  const r = await session.saveCitation(model);
  assert.deepEqual([everything(), cites().length, r.markers.undone.length], ["One (Adams, 2020, p. 12) two.\r", 1, 1]);
});

test("the citation gets another number while its Edit window is open: the edit is saved all the same", async () => {
  start("nature");
  word.paragraph(["One . Two ", cited(A), "."]);
  await session.refresh();
  word.cursorIn(cites()[0]);
  const model = await session.openCitation();
  word.cursor("One ");
  await session.insert([B]);
  assert.equal(numbers(), "1 2");
  model.items[0].suffix = " (review)";
  await session.saveCitation(model);
  assert.equal(numbers(), "1 2 (review)");
  await assert.rejects(session.saveCitation(model), /changed or was deleted meanwhile/);
});

// ------------------------------------------------------------------ While You Write
test("While You Write: several markers at once, Undo with a pause at every step: it stays undone, until Update", async () => {
  for (const style of ["apa", "nature"]) {
    start(style);                                      // another text each time: document.js remembers
    word.paragraph(`One . Two . Three . ${style}`);
    await instant.set(true);
    for (const [where, id] of [["One ", A], ["Two ", B], ["Three ", C]]) { word.cursor(where); type(marker(id)); }
    const typed = everything();
    word.past = [];
    await instant.pause();
    const done = everything();
    assert.equal(cites().length, 3);
    while (word.past.length) {
      word.undo();
      const was = [inside(), word.past.length];
      await instant.pause();
      assert.deepEqual([inside(), word.past.length], was);
    }
    assert.equal(everything(), typed);
    assert.equal((await session.refresh()).markers.done, 3);
    assert.equal(everything(), done);
  }
});

test("While You Write: Undo of an update before the last one, or of what a button converted, stays undone too", async () => {
  word.paragraph("One . Two .");
  await instant.set(true);
  word.past = [];
  word.cursor("One "); type(marker(A));
  await instant.during(() => session.refresh());       // Update was faster
  word.cursor("Two "); type(marker(B));
  await instant.pause();
  assert.equal(cites().length, 2);
  word.undo(word.past.length);
  await instant.pause();
  assert.deepEqual([cites().length, everything().includes(marker(A))], [0, true]);
  word.cursor("One ");
  type(marker(C));                                     // and a new one is converted, while that one stays
  await instant.pause();
  assert.deepEqual([numbers(), everything().includes(marker(A))], ["(Clark, 2021)", true]);
});

test("While You Write: one Undo, and the person goes on writing: new markers become citations, that place waits for Update", async () => {
  word.paragraph("Uno . Due .");
  await instant.set(true);
  word.cursor("Uno "); type(marker(A));
  word.past = [];
  await instant.pause();
  while (!everything().includes("flor")) word.undo();
  await instant.pause();
  const place = `Uno ${marker(A)}(Adams, 2020). Due `;
  assert.ok(everything().startsWith(place));
  word.cursor("Due "); type(marker(B));
  await instant.pause();
  assert.equal(everything(), `${place}(Brown, 2019).\r`);
  await instant.pause();
  assert.equal(everything(), `${place}(Brown, 2019).\r`);
  const r = await instant.during(() => session.refresh());
  assert.deepEqual([everything(), r.markers.undone.length], ["Uno (Adams, 2020). Due (Brown, 2019).\r", 1]);
});

test("While You Write: the citation is deleted and its marker pasted elsewhere: that is no Undo", async () => {
  word.paragraph("Eins .").paragraph("Zwei .");
  await instant.set(true);
  word.cursor("Eins "); type(marker(A));
  await instant.pause();
  const { nodes } = word.body;
  const [from, to] = ["begin", "end"].map((t) => nodes.findIndex((n) => n.t === t));
  nodes.splice(from, to - from + 1);
  word.cursor("Zwei "); type(marker(A));
  await instant.pause();
  assert.equal(everything(), "Eins .\rZwei (Adams, 2020).\r");
});

test("While You Write: a change of Track Changes is never lost: what the person types meanwhile is tracked", async () => {
  word.tracking = "TrackAll";
  word.paragraph(`Un ${marker(A)}. Deux ${marker(B)}.`);
  const seen = [];
  word.beforeSync = () => seen.push(word.tracking);
  await session.refresh({ meanwhile: true });
  assert.deepEqual([[...new Set(seen)], word.tracking, word.log.tracked, cites().length], [["TrackAll"], "TrackAll", 0, 2]);
});

test("Track Changes from one look at the document to the next: nothing the add-in writes is tracked, also in the list", async () => {
  for (const meanwhile of [true, false]) {
    start("nature");
    word.tracking = "TrackAll";
    word.paragraph(["One ", cited(A), " two ", cited(B), " three ", cited(C), "."]).paragraph([{ code: LIST, text: "old" }]).paragraph("End.");
    await session.refresh({ meanwhile });
    assert.ok(word.log.writes > 20);
    assert.deepEqual([word.log.tracked, word.tracking], [0, "TrackAll"], `meanwhile: ${meanwhile}`);
  }
});

test("Word fails to give the next look at the document: Track Changes is on again afterwards, or the message says that it isn't", async () => {
  const { run } = globalThis.Word;
  for (const meanwhile of [true, false]) for (let n = 1, isHit = true; isHit; n += 1) {
    start("nature");
    word.tracking = "TrackAll";
    word.paragraph(["One ", cited(A), " two ", cited(B), "."]).paragraph([{ code: LIST, text: "old" }]).paragraph("End.");
    const { run: again } = globalThis.Word;
    let k = 0;
    isHit = false;
    globalThis.Word.run = (...args) => { k += 1; if (k !== n) return again(...args); isHit = true; return Promise.reject(new Error("GeneralException")); };
    let said = "";
    try { await session.refresh({ meanwhile }); } catch (err) { said = err.message; } finally { globalThis.Word.run = again; }
    assert.ok(word.tracking === "TrackAll" || /Track Changes was paused/.test(said), `run ${n}: ${said}`);
    assert.ok(isHit || n > 5);
  }
  globalThis.Word.run = run;
});

test("While You Write: a marker moved or deleted while Florilegium takes long to answer: the document is read again", async () => {
  const now = Date.now;
  try {
    for (const act of ["moved into the list", "deleted, with Track Changes on"]) {
      start("nature");
      word.paragraph([`${act}: one `, cited(A), " two."]).paragraph([{ code: LIST, text: "old" }]).paragraph("");
      await session.refresh();
      word.cursor("one ");
      type(marker(B));
      await session.look();
      if (act.startsWith("deleted")) {
        const end = word.body.find(marker(B));
        for (let i = end; i > end - marker(B).length; i -= 1) word.body.nodes[i].gone = true;
      } else {
        erase(marker(B));
        word.cursorIn(word.fields.find((f) => f.code.includes("ZOTERO_BIBL")), "end");
        type(marker(B));
      }
      Date.now = () => now() + 5000;                   // Florilegium's answer
      const r = await session.refresh({ meanwhile: true });
      Date.now = now;
      assert.equal(r.markers.done, 0, act);
      assert.ok(everything().includes(marker(B)), act);
      assert.equal(cites().length, 1);
    }
    // Also at once: a marker that is in the list by now isn't the one that was read.
    start("nature");
    word.paragraph(["Right away: one ", cited(A), " two."]).paragraph([{ code: LIST, text: "old" }]).paragraph("");
    await session.refresh();
    word.cursor("one ");
    type(marker(B));
    await session.look();
    erase(marker(B));
    word.cursorIn(word.fields.find((f) => f.code.includes("ZOTERO_BIBL")), "end");
    type(marker(B));
    await assert.rejects(session.refresh({ meanwhile: true }), /changed while Florilegium/);
    assert.ok(everything().includes(marker(B)));
  } finally { Date.now = now; }
});

test("While You Write: Undo pressed while an update writes the numbers: the next look puts them right", async () => {
  let wrong = 0;
  for (let n = 1; n < 24; n += 1) for (const presses of [1, 2, 4]) {
    start("nature");
    word.paragraph([`Numbers ${n} ${presses}: `, cited(A), " one ", cited(B), " two ", cited(C), " three."]).paragraph([{ code: LIST, text: "old" }]);
    await session.refresh({ thorough: true });
    await instant.set(true);
    await instant.pause();
    word.cursor(" three");
    word.past = [];
    const f = cites()[0];                              // the first citation goes, and the others get other numbers
    const [i, j] = ["begin", "end"].map((t) => word.body.nodes.findIndex((x) => x.t === t && x.f === f));
    word.body.nodes.splice(i, j - i + 1);
    during(n, () => { word.beforeSync = null; if (word.past.length > presses) word.undo(presses); });
    await instant.pause();
    word.beforeSync = null;
    if (numbers() !== "1 2") wrong += 1;
    for (const more of [" and on", " and on"]) { type(more); await instant.pause(); }
    assert.equal(numbers(), "1 2", `round trip ${n}, ${presses} steps`);
  }
  assert.ok(wrong > 0, "it was never wrong to begin with");
});

test("While You Write: a marker in the list holds the list back; once it is gone the list follows by itself", async () => {
  start("nature");
  word.paragraph(["Held back: one ", cited(A), " two."]).paragraph([{ code: LIST, text: "old" }]).paragraph("");
  await session.refresh({ thorough: true });
  await instant.set(true);
  await instant.pause();
  const list = () => shown(word.fields.find((f) => f.code.includes("ZOTERO_BIBL")));
  word.cursorIn(word.fields.find((f) => f.code.includes("ZOTERO_BIBL")), "end");
  type(marker(C));
  await instant.pause();
  word.cursor("Held back: ");
  type(marker(B));
  await instant.pause();
  assert.equal(numbers(), "1 2");
  assert.ok(list().startsWith("1.\tAdams") && list().includes(marker(C)));
  erase(marker(C));
  await instant.pause();
  assert.match(list(), /^1\.\tBrown.*\r2\.\tAdams/);
});

test("While You Write: after a citation whose papers got the order of their letters, Undo goes back step by step", async () => {
  const [X, Y] = ["Alpha", "Beta"].map((title, i) => ({ ...PAPERS[A], id: `RK2222222${i + 2}`, title }));
  Object.assign(PAPERS, { [X.id]: X, [Y.id]: Y });
  try {
    word.paragraph("One . Two .");
    word.cursor("One ");
    await instant.set(true);
    word.past = [];
    await instant.during(() => session.insert([Y.id, X.id]));
    assert.match(word.text(), /One \(Adams, 2020a, 2020b\)\./);
    assert.deepEqual(parseCitation(cites()[0].code).data.citationItems.map((it) => it.itemData.title), ["Alpha", "Beta"]);
    while (word.past.length) {
      const steps = word.past.length;
      word.undo();
      await instant.pause();
      assert.equal(word.past.length, steps - 1);
    }
    assert.match(word.text(), /^One \. Two \./);
  } finally { delete PAPERS[X.id]; delete PAPERS[Y.id]; }
});

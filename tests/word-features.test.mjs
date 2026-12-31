// Citations in a sentence, without the author or the year, only in the reference list, and as text with the way back
// (word/session.js and word/document.js), against the stand-in for Word.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { createSession, describe } from "../word/session.js";
import { ITEM_URI, citationCode, newCitation, newPrefs, parseCitation, parseList, parsePrefs, prefsProperties } from "../word/zotero.js";
import { FakeWord, look, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const [A, B, C, D] = ["RAB12CD34E", "RK4QG6M7SERLG", "RZAAAA2222", "RD2222DDDD"];
const paper = (id, families, year, more = {}) => ({ id, type: "article-journal", title: `Paper ${id.slice(0, 2)}`,
  author: families.map((family) => ({ family, given: "Q." })), "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] }, ...more });
const PAPERS = { [A]: paper(A, ["Adams"], 2020), [B]: paper(B, ["Brown", "Ng"], 2019, { note: "my remark" }), [C]: paper(C, ["Clark", "Ng", "Wu"], 2021),
  [D]: paper(D, ["Dunn"], 2022) };
const STYLES = { apa: read("./fixtures/apa.csl"), nature: read("./fixtures/nature.csl") };
const library = {
  items: async (_b, ids) => ({ items: ids.filter((i) => PAPERS[i]).map((i) => PAPERS[i]), missing: ids.filter((i) => !PAPERS[i]), retracted: [] }),
  styles: async () => ({ default: "apa", styles: [] }),
  style: async (_b, id) => ({ id, title: id, xml: STYLES[id], parent: "", default_locale: (/default-locale="([^"]+)"/.exec(STYLES[id]) || [])[1] || "" }),
  locale: async (_b, lang) => ({ lang, xml: read("../vendor/locales-en-US.xml") }),
};
const FLORILEGIUM = "https://127.0.0.1:23121";

let word;
let session;
let instants;
function start(options, style = "apa") {
  word = new FakeWord(options).install();
  instants = [];
  session = createSession({ doc, library, usEnglish: async () => read("../vendor/locales-en-US.xml"), onInstant: (v) => instants.push(v) });
  session.connect(FLORILEGIUM);
  if (style) {
    const p = newPrefs();
    Object.assign(p.style, { id: `http://www.zotero.org/styles/${style}`, locale: "en-US" });
    for (const { key, value } of prefsProperties(p)) word.properties.set(key, value);
  }
}
beforeEach(() => start());
const data = (f) => parseCitation(f.code).data;
const extras = async () => (await doc.readSettings()).extras;
const said = (r) => describe(r).map((l) => l.text).join("\n");
const list = () => word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
const cites = () => word.fields.filter((f) => !f.code.includes("ZOTERO_BIBL"));
const lastLine = () => { const n = word.body.nodes.length - 1; word.selection = word.body.range(n, n); };
// Text typed where the cursor is, by the person.
function type(text) {
  const { story, b } = word.selection;
  const math = story.inEquation(story.at(b));
  story.nodes.splice(story.at(b), 0, ...[...text].map((c) => ({ t: "ch", c, fmt: {}, math })));
}

// As after "Turn All Citations into Text".
const asText = async () => doc.writeSettings({ extras: { ...(await extras()), instant: "off", before: "at each click" } });

// ------------------------------------------------------------------ in a sentence
test("a paper the style has nothing to print for, and lines of a list that are no entries, or have a text marker in them: a window says so", () => {
  const [r, address] = [{ total: 2, references: 2, lists: 1 }, "https://example.org/a"];
  const problems = (more) => describe({ ...r, ...more }).filter((x) => x.kind === "problem").map((x) => x.text);
  assert.deepEqual(problems({}), []);
  assert.deepEqual(problems({ unlisted: [address] }), [`The style has nothing to print in the reference list for "${address}". Add title and authors in Florilegium, then click Update.`]);
  assert.deepEqual(problems({ stays: ["My line"] }), ['1 line in the reference list fits none of its entries: "My line". Florilegium has left it there, in case you typed it. Update takes it out.']);
  assert.match(problems({ stays: ["A", "B"] })[0], /^2 lines in the reference list fit none of its entries: "A", "B"\. Florilegium has left them there, in case you typed them\. Update takes them out\.$/);
  const own = (...all) => all.map((words) => ({ words, line: words, isOwn: true }));
  assert.match(problems({ typedOver: own("A") })[0], /^1 line in the reference list fitted none of its entries, so Florilegium has taken it out: "A"\. Undo/);
  assert.match(problems({ typedOver: own("A", "B") })[0], /^2 lines in the reference list fitted none of its entries, so Florilegium has taken them out: "A", "B"\. Undo/);
  assert.match(problems({ typedOver: [{ words: "4. An entry", line: "4. An entry", isOwn: true, isInRow: true }, ...own("A")] })[0], /out: "A", "4\. An entry"\./);
  assert.deepEqual(problems({ markers: { stays: ["[[flor: x]]"] } }), ['1 text marker stands in the reference list, where Florilegium makes no citations: "[[flor: x]]". Put it in the text instead.']);
  assert.match(problems({ markers: { stays: ["A", "B"] } })[0], /^2 text markers stand in the reference list, .*"A", "B"\. Put them in the text instead\.$/);
});

test("in a sentence: the name is the document's text, the citation behind it follows the style", async () => {
  word.paragraph("As shown by .");
  word.cursor("shown by ");
  await session.insert([A], "sentence");
  assert.equal(word.text(), "As shown by Adams (2020).\r");
  assert.equal(shown(cites()[0]), "(2020)");
  assert.equal(data(cites()[0]).citationItems[0]["suppress-author"], true);
  type(" and others");                                 // the cursor is behind it
  assert.equal(word.text(), "As shown by Adams (2020) and others.\r");
  await session.changeStyle("nature");
  assert.equal(word.text(), "As shown by Adams 1 and others.\r");
  assert.equal((await session.refresh()).written, 0);
});

for (const tellsCodes of [false, true]) test(`several papers in a sentence: each name with its own citation, and in a style with raised numbers no space${tellsCodes ? " (Word gives the codes too)" : ""}`, async () => {
  start({}, "nature");
  word.tellsCodes = tellsCodes;
  word.paragraph("See .");
  word.cursor("See ");
  await session.insert([B, A, C], "sentence");
  assert.equal(word.text(), "See Brown and Ng1, Adams2, and Clark et al.3.\r");
  assert.deepEqual(cites().map(look), ["<sup>1</sup>", "<sup>2</sup>", "<sup>3</sup>"]);
  await session.insert([A], "sentence");               // right behind a raised number
  assert.ok(word.text().includes("Clark et al.3 Adams2."));
  assert.ok(word.body.nodes.filter((n) => n.t === "ch" && /[A-Za-z]/.test(n.c)).every((n) => !n.fmt.superscript));
});

test("if Word doesn't take the citation, the name goes too; inside a citation nothing is written", async () => {
  word.paragraph("Energy E = \u222b.");                 // right behind an equation
  word.cursor("\u222b");
  await assert.rejects(session.insert([A]), /didn't store the citation.*right behind an equation/);
  assert.deepEqual([word.text(), word.fields.length], ["Energy E = \u222b.\r", 0]);
  await assert.rejects(session.insert([A], "sentence"), /didn't store the citation.*right behind an equation/);
  assert.deepEqual([word.text(), word.fields.length], ["Energy E = \u222b.\r", 0]);
  word.cursor("Energy");
  await session.insert([A], "sentence");
  assert.equal(word.text(), "Energy Adams (2020) E = \u222b.\r");
  word.cursorIn(word.fields[0]);
  await assert.rejects(session.insert([B], "sentence"), /cursor is inside a citation/);
  assert.equal(word.text(), "Energy Adams (2020) E = \u222b.\r");
  word.cursor("E =");
  let made = 0;                                        // the second of two isn't taken: both go, with their names
  word.changeText = (t) => { made += t.startsWith("[?") ? 1 : 0; return made > 2 ? "" : t; };
  await assert.rejects(session.insert([B, A], "sentence"), /didn't store the citation/);
  assert.deepEqual([word.text(), word.fields.length], ["Energy Adams (2020) E = \u222b.\r", 1]);
});

test("in a sentence, right behind a word: a space comes first, elsewhere none", async () => {
  for (const [before, is] of [["and", "and Adams"], ["and ", "and Adams"], ["", "Adams"], ["(", "(Adams"], ["\u201c", "\u201cAdams"], ["10%", "10% Adams"],
    ["\u00e9t\u00e9", "\u00e9t\u00e9 Adams"], ["non-", "non-Adams"], ["\u8bf4", "\u8bf4Adams"],
    ["Andre\u0301", "Andre\u0301 Adams"], ["\u05db\u05e4\u05d9", "\u05db\u05e4\u05d9 Adams"], ["\uae40\uc740", "\uae40\uc740 Adams"], ["\u00bb", "\u00bbAdams"]]) {
    word = new FakeWord().install();
    word.paragraph(`${before}.`);
    word.selection = word.body.range(before.length, before.length);
    await doc.insertPieces([{ text: "Adams", isWord: true }]);
    assert.equal(word.text(), `${is}.\r`);
    await doc.insertPieces([{ text: "[[flor: Kim #RAB12CD34E]]" }]);    // a citation without a name goes where the cursor is
    assert.equal(word.text(), `${is}[[flor: Kim #RAB12CD34E]].\r`);
  }
  word = new FakeWord().install();
  word.paragraph("As shown by").paragraph("Next.");
  word.selection = word.body.range(0, "As shown by\r".length);           // a whole paragraph, with its mark
  await doc.insertPieces([{ text: "Adams", isWord: true }]);
  assert.equal(word.text(), "As shown by Adams\rNext.\r");
});

// ------------------------------------------------------------------ without the author, without the year
test("without the author and without the year, through a style with numbers and back, also by Edit Citation", async () => {
  word.paragraph("One. Two. Three.");
  word.cursor("One"); await session.insert([A], "no-author");
  word.cursor("Two"); await session.insert([A], "no-year");
  word.cursor("Three"); await session.insert([A]);
  assert.equal(word.text(), "One(2020). Two(Adams). Three(Adams, 2020).\r");
  assert.equal(data(cites()[1]).properties.custom, "(Adams)");          // Zotero prints this as it is
  await session.changeStyle("nature");
  assert.equal(word.text(), "One1. Two1. Three1.\r");
  assert.equal(data(cites()[1]).properties.custom, undefined);
  await session.changeStyle("apa");
  assert.equal(word.text(), "One(2020). Two(Adams). Three(Adams, 2020).\r");
  assert.equal((await session.refresh()).written, 0);

  word.cursorIn(cites()[1]);
  const { view, model } = await session.openAtCursor();
  assert.deepEqual([view, model.items[0].leaveOutYear], ["edit", true]);
  model.items[0].leaveOutYear = false;
  await session.saveCitation(model);
  assert.equal(shown(cites()[1]), "(Adams, 2020)");
});

// ------------------------------------------------------------------ only in the reference list
test("only in the reference list: there with Florilegium closed too, until it is taken out", async () => {
  word.paragraph("One.").paragraph("");
  await assert.rejects(session.insert([B], "list"), /no reference list yet.*More > Insert Reference List/);
  word.cursor("One"); await session.insert([A]);
  lastLine(); await session.addList();
  word.cursor("One");
  const r = await session.insert([B], "list");
  assert.deepEqual([cites().length, r.onlyListed, r.alreadyCited], [1, 1, []]);
  assert.match(shown(list()), /^Adams[^\r]*\rBrown[^\r]*$/);
  assert.deepEqual(parseList(list().code).data.uncited, [[ITEM_URI + B]]);
  assert.ok(!JSON.stringify(await extras()).includes("my remark"), "private notes stay out of the document");

  session.connect(null);
  assert.equal((await session.refresh()).listsWritten, 0);
  list().code = " ADDIN ZOTERO_BIBL {\"uncited\":[],\"omitted\":[],\"custom\":[]} CSL_BIBLIOGRAPHY ";   // Zotero took it out
  word.cursor("One");
  session.connect(FLORILEGIUM);
  assert.equal((await session.refresh()).listsWritten, 1);
  assert.match(shown(list()), /Brown/);

  // A Florilegium from before 0.7.0 throws the document's own copy away: it is there again after the next update, and what Zotero put into the list has none.
  const { listed, ...others } = await extras();
  await doc.writeSettings({ extras: others });
  const zoteros = ["http://zotero.org/users/1/items/ABCD2345"];
  list().code = list().code.replace(`[["${ITEM_URI + B}"]]`, `[["${ITEM_URI + B}"],${JSON.stringify(zoteros)}]`);
  assert.deepEqual(parseList(list().code).data.uncited, [[ITEM_URI + B], zoteros]);
  await session.refresh();
  assert.deepEqual((await extras()).listed, listed);
  assert.equal(listed.length, 1);
  list().code = list().code.replace(`,${JSON.stringify(zoteros)}`, "");
  await session.refresh();
  assert.match(shown(list()), /^Adams[^\r]*\rBrown[^\r]*$/);

  const already = await session.insert([A], "list");
  assert.deepEqual(already.alreadyCited, ["Paper RA"]);
  assert.match(said(already), /Cited in the text already, so it is in the reference list/);

  word.cursorIn(list());
  const { view, papers } = await session.openAtCursor();
  assert.deepEqual([view, papers.map((p) => p.title)], ["listed", ["Paper RK"]]);
  await session.takeFromTheList(papers.map((p) => p.uris));
  assert.doesNotMatch(shown(list()), /Brown/);
  assert.equal((await extras()).listed, undefined);
  word.cursorIn(list());
  assert.deepEqual((await session.openAtCursor()).papers, []);
});

test("a document with nothing but papers in the list", async () => {
  word.paragraph("Further reading").paragraph("");
  lastLine(); await session.addList();
  await session.insert([B, A], "list");
  assert.match(shown(list()), /^Adams[^\r]*\rBrown/);
  assert.equal((await session.refresh()).listsWritten, 0);
  await session.changeStyle("nature");
  assert.match(shown(list()), /^1\.\t/);
});

// ------------------------------------------------------------------ citations as text, and back
const zotero = (key, item, text, props = {}) => {
  const d = newCitation([{ id: 9, uris: [`http://zotero.org/users/5/items/${key}`], itemData: item }], text);
  Object.assign(d.properties, props);
  return { code: citationCode(d), text };
};
async function threeCitations(style) {
  start({}, style);
  word.paragraph(["Zotero's ", zotero("AAAA2222", PAPERS[C], "old"), ". One. Two."]).paragraph("");
  word.cursor("One"); await session.insert([B, A]);
  word.cursor("Two"); await session.insert([A], "no-author");
  lastLine(); await session.addList();
  word.cursor("Zotero's");
}

test("all citations as text and back: the document is as it was, in both kinds of style", async () => {
  for (const style of ["apa", "nature"]) {
    await threeCitations(style);
    const before = [word.text(), word.fields.map(look), cites().map((f) => data(f).citationItems.map((it) => it.uris))];
    const r = await session.unformat();
    assert.deepEqual([r.unformatted.done, r.unformatted.left, cites().length], [3, [], 0]);
    assert.ok(word.text().startsWith(`Zotero's [[flor: Clark et al. 2021 #${C}]]. One[[flor: Brown and Ng 2019 #${B}; Adams 2020 #${A}]].`), word.text());
    assert.ok(word.text().includes(`Two[[flor: -Adams 2020 #${A}]].`), word.text());
    assert.ok(word.body.nodes.every((n) => !n.fmt || !n.fmt.superscript), "no raised text is left");
    assert.match(said(r), /3 citations are plain text now/);
    assert.deepEqual([instants, (await extras()).before], [["off"], "at each click"]);
    const back = await session.refresh();
    assert.equal(back.markers.done, 3);
    assert.deepEqual([word.text(), word.fields.map(look)], before.slice(0, 2));
    cites().forEach((f, i) => data(f).citationItems.forEach((it, k) => {
      for (const u of before[2][i][k]) assert.ok(it.uris.includes(u), u);              // Zotero knows its paper again
    }));
    const { addresses, before: left, instant } = await extras();
    assert.deepEqual([instants, addresses, left, instant], [["off", ""], undefined, undefined, undefined]);
    assert.equal((await session.refresh()).written, 0);
  }
});

test("only the citation at the cursor; a copy of a citation is refused", async () => {
  await threeCitations("apa");
  await assert.rejects(session.unformat({ one: true }), /Click in a citation in the text first/);
  word.cursorIn(cites()[2]);
  const r = await session.unformat({ one: true });
  assert.deepEqual([r.unformatted.done, cites().length], [1, 2]);
  assert.ok(word.text().includes(`Two[[flor: -Adams 2020 #${A}]].`));
  assert.match(said(r), /^The citation is plain text now/);
  const copy = cites()[0];
  word.paragraph(["Copied ", { code: copy.code, text: shown(copy) }]);
  word.cursorIn(copy);
  await assert.rejects(session.unformat({ one: true }), /was copied/);
});

test("what stays a citation is named, and the person's own text isn't lost", async () => {
  await threeCitations("apa");
  const f = cites()[1];
  word.body.nodes.splice(word.body.nodes.findIndex((n) => n.t === "end" && n.f === f), 0, { t: "ch", c: "!", fmt: {} });
  const r = await session.unformat();
  assert.deepEqual([r.unformatted.done, r.unformatted.left.map((l) => l.why), cites().length], [2, ["its text was changed by hand"], 1]);
  assert.equal(shown(cites()[0]), "(Adams, 2020; Brown & Ng, 2019)!");
  assert.match(said(r), /changed by hand/);
});

test("Word can't make text of a citation: nothing changes, whatever way it fails", async () => {
  for (const how of ["GeneralException", "quietly"]) {
    await threeCitations("nature");
    const before = [word.text(), word.fields.map(look), JSON.stringify(await extras())];
    word.refuseUnlink = how;
    await assert.rejects(session.unformat(), /Word didn't turn a citation into text .*Nothing was changed/);
    assert.deepEqual([word.text(), word.fields.map(look), JSON.stringify(await extras())], before);
    assert.deepEqual([instants, word.tracking], [["off", ""], "Off"]);
    word.refuseUnlink = null;
    assert.equal((await session.refresh()).written, 0);
  }
  start({ desktop: 1.3 });
  await assert.rejects(session.unformat(), /version 2508 or later/);
  start({ platform: "OfficeOnline" });
  await assert.rejects(session.unformat(), /Word for the web/);
  await threeCitations("apa");
  session.connect(null);
  await assert.rejects(session.unformat(), /Start Florilegium first/);
  assert.equal(cites().length, 3);
});

test("Word for the web: the citations panel makes no Undo steps, so it lists no text markers there", async () => {
  for (const platform of ["OfficeOnline", "Mac"]) {
    start({ platform });
    word.paragraph(["One ", { code: citationCode(newCitation([{ id: A, itemData: PAPERS[A] }], "(Adams, 2020)")), text: "(Adams, 2020)" }, ` two [[flor: Brown #${B}]] and [[flor: Clark #${C}].`]);
    const seen = await session.overview();
    word.cursorBeside(word.fields[0]);
    const here = await doc.citationHere();
    word.cursorIn(word.fields[0]);
    assert.equal((await doc.citationHere()).text, "(Adams, 2020)");
    assert.deepEqual([seen.counts.citations, seen.counts.markers, Boolean(here), word.log.stretched > 0], platform === "Mac" ? [1, 1, true, true] : [1, 0, false, false]);
  }
});

test("the text changed while it worked: it stops and says so", async () => {
  await threeCitations("apa");
  const seen = await session.open();
  word.body.nodes.splice(0, word.body.nodes.findIndex((n) => n.t === "end") + 1);      // the first citation is gone
  await assert.rejects(doc.writeMarkers(seen, [{ index: 1, text: "[[flor: x]]", before: [] }]), (err) => err.nothingChanged === true);
});

test("Track Changes is off while citations become text, and on again afterwards", async () => {
  await threeCitations("apa");
  word.tracking = "TrackAll";
  await session.unformat();
  assert.deepEqual([word.tracking, word.log.tracked], ["TrackAll", 0]);
});

test("more than one batch of citations", async () => {
  start({}, "nature");
  for (let i = 0; i < 45; i += 1) word.paragraph([`P${i}`, zotero("AAAA2222", PAPERS[C], "9"), "."]);
  await session.refresh();
  assert.equal((await session.unformat()).unformatted.done, 45);
  assert.equal(word.text().match(/\[\[flor:/g).length, 45);
  assert.equal((await session.refresh()).markers.done, 45);
  assert.equal(shown(cites()[44]), "1");
});

// ------------------------------------------------------------------ Number as you go: one citation at a time, and the rest at Update
// Three citations in Nature, 1 to 3, a list, and room for more; the clicks from here on write only their own citation.
async function longDocument(style = "nature") {
  start({}, style);
  word.paragraph("Zero. One. Two. Three. Four.").paragraph("");
  for (const [at, id] of [["One", A], ["Two", B], ["Three", C]]) { word.cursor(at); await session.insert([id]); }
  lastLine(); await session.addList();
  await session.setInstant("off");
  [word.past, word.log.writes, instants] = [[], 0, []];
}
const texts = () => cites().map(shown).join(" ");

test("Number as you go: Cite writes the next free number and nothing else, and Update puts all in order", async () => {
  await longDocument();
  const [was, codes] = [shown(list()), cites().map((f) => f.code)];
  word.cursor("Zero");
  const r = await session.insert([D]);
  assert.deepEqual([r.quiet, said(r), texts()], [true, "", "4 1 2 3"]);
  assert.equal(look(cites()[0]), "<sup>4</sup>");
  assert.deepEqual([shown(list()), cites().slice(1).map((f) => f.code)], [was, codes]);
  type("!");                                           // the cursor is behind it
  assert.match(word.text(), /^Zero4!\. One1\. Two2\./);
  assert.ok(word.body.nodes.find((n) => n.c === "!" && !n.fmt.superscript));
  word.cursor("Four"); await session.insert([A, D]);   // both are cited already
  assert.equal(texts(), "4 1 2 3 1,4");
  assert.deepEqual((await session.overview()).waiting, { citations: 5, list: true });
  const done = await session.refresh();
  assert.deepEqual([done.written, texts(), await session.instantNow()], [5, "1 2 3 4 1,2", "off"]);
  assert.match(shown(list()), /^1\.\s*Dunn.*\r2\.\s*Adams.*\r3\.\s*Brown.*\r4\.\s*Clark/s);
  assert.deepEqual((await session.overview()).waiting, { citations: 0, list: false });
  assert.equal((await session.refresh()).written, 0);
});

test("Number as you go: behind all others a citation is right at once, and only the list waits", async () => {
  await longDocument();
  word.cursor("Four"); await session.insert([D]);
  assert.deepEqual([texts(), (await session.overview()).waiting], ["1 2 3 4", { citations: 0, list: true }]);
  const r = await session.refresh();
  assert.deepEqual([r.written, r.listsWritten], [0, 1]);
});

test("Number as you go: the panel counts with the text markers, which an Update makes into citations", async () => {
  await longDocument();
  const waiting = async () => (await session.overview()).waiting;
  word.cursorIn(cites()[0]);
  await session.unformat({ one: true });               // the only one of its paper: without it, all others would get another number
  assert.deepEqual(await waiting(), { citations: 1, list: false });
  const r = await session.refresh();
  assert.deepEqual([r.markers.done, r.written, r.listsWritten, await waiting()], [1, 0, 0, { citations: 0, list: false }]);

  word.cursor("One");
  type(` [[flor: Dunn #${D}]]`);                       // a new paper, in front of all
  assert.deepEqual(await waiting(), { citations: 4, list: true });
  session.connect(null);                               // it stays text then
  assert.deepEqual(await waiting(), { citations: 0, list: false });
  session.connect(FLORILEGIUM);
  const done = await session.refresh();
  assert.deepEqual([done.markers.done, done.written, done.listsWritten], [1, 3, 1]);
});

test("Number as you go: only in the reference list, for a paper that is cited: whether the list has it yet", async () => {
  await longDocument();
  const there = await session.insert([A], "list");
  assert.deepEqual([there.quiet, there.later], [true, false]);
  assert.match(said(there), /Cited in the text already, so it is in the reference list: "/);
  word.cursor("Four"); await session.insert([D]);
  const waits = await session.insert([D], "list");
  assert.match(said(waits), /so it is in the reference list after the next Update: "/);
  await session.refresh();
  assert.match(said(await session.insert([D], "list")), /so it is in the reference list: "/);
});

test("only in the reference list, for a cited paper that Zotero's Edit Bibliography took out of it: it comes back", async () => {
  for (const mode of ["", "off"]) {
    await longDocument();
    await session.setInstant(mode);
    list().code = ` ADDIN ZOTERO_BIBL ${JSON.stringify({ uncited: [], omitted: [[ITEM_URI + B]], custom: [] })} CSL_BIBLIOGRAPHY `;
    await session.refresh();
    assert.doesNotMatch(shown(list()), /Brown/);
    const r = await session.insert([B], "list");
    assert.deepEqual([r.alreadyCited, parseList(list().code).data.omitted], [[], []]);
    if (mode) assert.match(said(r), /The reference list follows with the next Update/);
    await session.refresh();
    assert.match(shown(list()), /Brown/);
  }
});

test("Number as you go: only in the reference list, for a paper that is there already: nothing follows", async () => {
  await longDocument();
  assert.match(said(await session.insert([D], "list")), /The reference list follows with the next Update/);
  await session.refresh();
  const r = await session.insert([D], "list");
  assert.deepEqual([r.quiet, r.alreadyCited, said(r)], [true, [], ""]);
});

test("Number as you go: the panel says what waits also when Florilegium was closed and a text marker is in the text", async () => {
  await longDocument();
  word.cursor("Zero"); await session.insert([D]);
  const { waiting } = await session.overview();
  assert.deepEqual(waiting, { citations: 4, list: true });
  word.paragraph("Five [[flor: Evans #RE3333EEEE]].");
  const { items } = library;
  library.items = async () => { throw new Error("Florilegium doesn't answer"); };
  try { assert.deepEqual((await session.overview()).waiting, waiting); } finally { library.items = items; }
});

test("Number as you go: a click writes the same in a document of any length", async () => {
  const writes = [];
  for (const n of [3, 60]) {
    start({}, "nature");
    word.paragraph("Zero.");
    for (let i = 0; i < n; i += 1) word.paragraph([`P${i}`, { code: citationCode(newCitation([{ id: C, uris: [ITEM_URI + C], itemData: PAPERS[C] }])), text: "[?]" }, "."]);
    await session.refresh();
    await session.setInstant("off");
    word.cursor("Zero");
    word.log.writes = 0;
    await session.insert([A]);
    writes.push(word.log.writes);
    assert.equal(shown(cites()[0]), "2");
  }
  assert.equal(writes[0], writes[1]);
  assert.ok(writes[0] < 12, String(writes[0]));
});

test("Number as you go: a deleted citation, and the number of its paper, which the list still has", async () => {
  await longDocument();
  const { nodes } = word.body;                         // Clark's citation, 3, goes
  const from = nodes.findIndex((n) => n.f === cites()[2]);
  nodes.splice(from, nodes.findIndex((n, i) => i > from && n.t === "end") - from + 1);
  assert.equal(texts(), "1 2");
  word.cursor("Zero"); await session.insert([D]);
  assert.equal(texts(), "4 1 2");
  word.cursor("Four"); await session.insert([B]);
  assert.equal(texts(), "4 1 2 2");
  await session.refresh();
  assert.equal(texts(), "1 2 3 3");
});

test("Number as you go in a sentence: several new papers count on, each with its name", async () => {
  await longDocument();
  word.cursor("Zero"); await session.insert([D, B], "sentence");
  assert.match(word.text(), /^Zero Dunn4 and Brown and Ng2\. One1/);
  await session.refresh();
  assert.match(word.text(), /^Zero Dunn1 and Brown and Ng2\. One3\. Two2/);
});

test("Number as you go: Edit Citation writes that citation only, with its own number", async () => {
  await longDocument("apa");
  word.cursor("Zero"); await session.insert([D]);
  const codes = cites().map((f) => f.code);
  word.cursorIn(cites()[2]);
  const { model } = await session.openAtCursor();
  model.items[0].locator = "5";
  const r = await session.saveCitation(model);
  assert.deepEqual([r.quiet, said(r)], [true, ""]);
  assert.match(word.text(), /^Zero\(Dunn, 2022\)\. One\(Adams, 2020\)\. Two\(Brown & Ng, 2019, p\. 5\)\./);
  assert.deepEqual([0, 1, 3].map((i) => cites()[i].code === codes[i]), [true, true, true]);
  assert.equal((await session.refresh()).written, 0);
  await longDocument();
  word.cursor("Zero"); await session.insert([D, A]);
  word.cursorIn(cites()[0]);
  const again = (await session.openAtCursor()).model;
  assert.equal(shown(cites()[0]), "1,4");
  again.items.shift();                                 // Dunn goes
  await session.saveCitation(again);
  assert.deepEqual([texts(), look(cites()[0])], ["1 1 2 3", "<sup>1</sup>"]);
});

test("Number as you go: a citation changed by hand, copied, or gone when its edit is saved", async () => {
  await longDocument();
  word.cursorIn(cites()[1]);
  const { model } = await session.openAtCursor();
  cites()[1].code = cites()[1].code.replace(/"citationID":"\w+"/, '"citationID":"other"');
  await assert.rejects(session.saveCitation(model), /changed or was deleted meanwhile/);
  const f = cites()[0];
  const at = word.body.nodes.findIndex((n) => n.t === "ch" && n.c === "1");
  word.body.nodes[at].c = "x";
  word.cursorIn(f);
  const mine = (await session.openAtCursor()).model;
  assert.equal(mine.byHand, true);
  await session.saveCitation(mine);
  assert.match(look(cites()[0]), /^<sup>\d<\/sup>$/);
  cites()[1].code = cites()[0].code;                   // a copy
  word.cursorIn(cites()[2]);
  await session.saveCitation((await session.openAtCursor()).model);
  word.cursorIn(cites()[0]);
  await assert.rejects(session.saveCitation((await session.openAtCursor()).model), /copied, and the copies are still linked/);
});

test("Number as you go: Undo at any step after Cite, then Update, and everything is right", async () => {
  const wanted = "1 2 3 4";
  for (let k = 0; ; k += 1) {
    await longDocument();
    word.cursor("Zero"); await session.insert([D]);
    const steps = word.past.length;
    if (k > steps) break;
    word.undo(k);
    const r = await session.refresh();
    assert.deepEqual([r.questions.length, [wanted, "1 2 3"].includes(texts())], [0, true], `${k} of ${steps}: ${texts()}`);
    assert.doesNotMatch(word.text(), /\[\?\]/);
  }
});

test("Number as you go: Track Changes stays on and marks nothing of it", async () => {
  await longDocument();
  word.tracking = "TrackAll";
  word.cursor("Zero"); await session.insert([D]);
  assert.deepEqual([word.tracking, word.log.tracked], ["TrackAll", 0]);
});

test("Number as you go: papers only for the list wait too, and a word about it", async () => {
  await longDocument();
  let r = await session.insert([D], "list");
  assert.match(said(r), /^The reference list follows with the next Update\.$/);
  assert.doesNotMatch(shown(list()), /Dunn/);
  r = await session.insert([A], "list");
  assert.match(said(r), /^Cited in the text already, so it is in the reference list/);
  await session.refresh();
  assert.match(shown(list()), /4\.\s*Dunn/);
  word.cursorIn(list());
  const { papers } = await session.openAtCursor();
  r = await session.takeFromTheList(papers.map((p) => p.uris));
  assert.match(said(r), /follows with the next Update/);
  await session.refresh();
  assert.doesNotMatch(shown(list()), /Dunn/);
});

test("Number as you go: text markers wait for Update, and count for no number", async () => {
  await longDocument();
  word.cursor("One"); type(` [[flor: Dunn #${D}]]`);
  word.cursor("Zero"); await session.insert([D]);
  assert.equal(texts(), "4 1 2 3");
  assert.match(word.text(), /flor: Dunn/);
  assert.equal((await session.refresh()).markers.done, 1);
  assert.equal(texts(), "1 1 2 3 4");
});

test("Number as you go: a style with names, the first citation of a document, and a new style", async () => {
  start({}, "");
  await session.setInstant("off");
  word.paragraph("One. Two.");
  word.cursor("One"); await session.insert([A]);
  word.cursor("Two"); await session.insert([B], "no-year");
  assert.equal(word.text(), "One(Adams, 2020). Two(Brown & Ng).\r");
  assert.equal((await session.refresh()).written, 0);
  const r = await session.changeStyle("nature");       // that changes everything at once
  assert.deepEqual([r.written, texts()], [2, "1 2"]);
});

test("the text markers are all deleted: the document goes back to its setting", async () => {
  await threeCitations("apa");
  await session.unformat();
  word.body.nodes = [];
  word.paragraph("Nothing left.");
  await session.refresh();
  const { addresses, before, instant } = await extras();
  assert.deepEqual([addresses, before, instant, instants], [undefined, undefined, undefined, ["off", ""]]);
});

test("a Word that can't search for text markers makes none", async () => {
  await threeCitations("apa");
  word.refuseSearch = true;
  await assert.rejects(session.unformat(), /can't look for them.*Nothing was changed/);
  assert.deepEqual([cites().length, instants], [3, ["off", ""]]);
});

test("Number as you go: a citation of several formats goes in, and only one the cursor was in is refused", async () => {
  // As Science does with its numbers; Harvard Cite Them Right has "et al." like that.
  STYLES.italic = STYLES.nature.replace(/<layout vertical-align="sup"([^>]*)>\s*<text variable="citation-number"\/>/, '<layout prefix="(" suffix=")"$1><text variable="citation-number" font-style="italic"/>');
  assert.notEqual(STYLES.italic, STYLES.nature);
  await longDocument("italic");
  word.cursor("Zero");
  await session.insert([C]);
  assert.equal(look(cites()[0]), "(<i>3</i>)");
  type("!");
  assert.match(word.text(), /^Zero\(3\)!\. One\(1\)/);
  word.cursorIn(cites()[1]);
  await assert.rejects(session.insert([D]), /cursor is inside a citation/);
  assert.equal(cites().length, 4);
});
test("Number as you go: one citation into text changes nothing for the others, nor for Cite", async () => {
  await longDocument();
  word.cursorIn(cites()[2]);
  const r = await session.unformat({ one: true });
  assert.deepEqual([r.unformatted.turnsOff, await session.isTextNow(), await session.instantNow()], [false, false, "off"]);
  assert.doesNotMatch(said(r), /Cite puts in such text/);
  word.cursor("Zero"); await session.insert([D]);
  assert.equal(texts(), "4 1 2");
  word.cursorIn(cites()[1]);
  const { model } = await session.openAtCursor();
  model.items[0].suffix = "!";
  await session.saveCitation(model);
  assert.equal(texts(), "4 1! 2");
  await session.refresh();
  assert.deepEqual([texts(), await session.instantNow()], ["1 2! 3 4", "off"]);
});
test("Number as you go: citations that don't carry their references, as those of an old Zotero", async () => {
  for (const [style, before, edited, again] of [["apa", "(Adams, 2020) (Brown & Ng, 2019) (Clark et al., 2021)", "(Adams, 2020, p. 5)", "(Clark et al., 2021)"], ["nature", "1 2 3", "1", "3"]]) {
    await longDocument(style);
    for (const f of cites()) f.code = citationCode({ ...data(f), citationItems: data(f).citationItems.map(({ itemData: _, ...it }) => it) });
    assert.equal(texts(), before);
    word.cursorIn(cites()[0]);
    const { model } = await session.openAtCursor();
    model.items[0].locator = "5";
    assert.equal(said(await session.saveCitation(model)), "");
    assert.equal(shown(cites()[0]), edited);
    word.cursor("Zero"); await session.insert([C]);
    assert.equal(shown(cites()[0]), again);
  }
  await longDocument("apa");
  cites()[0].code = citationCode({ ...data(cites()[0]), citationItems: data(cites()[0]).citationItems.map(({ itemData: _, ...it }) => it) });
  session.connect(null);                               // Florilegium is closed
  word.cursorIn(cites()[0]);
  const { model } = await session.openAtCursor();
  model.items[0].locator = "5";
  assert.match(said(await session.saveCitation(model)), /^"\(Adams, 2020\)" keeps its text for now: it doesn't carry its reference/);
  assert.equal(data(cites()[0]).citationItems[0].locator, "5");
});
test("text again while it was off already: Cite puts in text until Update, which doesn't turn it on", async () => {
  await threeCitations("apa");
  await session.setInstant("off");
  const r = await session.unformat();
  assert.deepEqual([r.unformatted.turnsOff, await session.isTextNow()], [true, true], "from now on Cite puts in text");
  word.cursor("One"); await session.insert([C]);
  assert.deepEqual([cites().length, word.text().match(/flor:/g).length], [0, 4]);
  await session.refresh();
  assert.deepEqual([cites().length, await session.isTextNow()], [4, false]);
  assert.equal(await session.instantNow(), "off");
  await session.setInstant("on");
  await session.unformat();
  assert.equal(await session.instantNow(), "off");
  await session.refresh();
  assert.equal(await session.instantNow(), "on");
  // Another choice in Settings, and back again: Update still goes back to a setting the person had.
  await session.unformat();
  await session.setInstant("");
  assert.equal(await session.isTextNow(), false);
  await session.setInstant("text");
  await session.setInstant("text");
  assert.equal(await session.isTextNow(), true);
  await session.refresh();
  assert.deepEqual([await session.instantNow(), await session.isTextNow()], ["", false]);
});

test("the cursor stays behind a marker that becomes a citation", async () => {
  word.paragraph("One . Two.");
  word.cursor("One ");
  type(`[[flor: Adams #${A}]]`);
  await session.refresh();
  type(" more");
  assert.equal(word.text(), "One (Adams, 2020) more. Two.\r");
  word.paragraph("Three.");
  word.cursor("Thr");                                  // the cursor is somewhere else: it stays there
  word.body.nodes.splice(3, 0, ...[...`[[flor: Brown #${B}]]`].map((c) => ({ t: "ch", c, fmt: {} })));
  await session.refresh();
  type("+");
  assert.match(word.text(), /Thr\+ee\.\r$/);
});

test("one marker where Word takes no citation stays as text; the others become citations", async () => {
  word.paragraph(`One [[flor: Adams #${A}]]. Two [[flor: Brown #${B}]].`);
  word.noFieldBehind = `Two [[flor: Brown #${B}]]`;
  const r = await session.refresh();
  assert.equal(word.text(), `One (Adams, 2020). Two [[flor: Brown #${B}]].\r`);
  assert.deepEqual([r.markers.done, cites().length], [1, 1]);
  assert.match(said(r), /Right behind an equation it needs a space/);
});

test("right behind an equation while citations go in as text: refused too, nothing is left there", async () => {
  start({}, "apa");
  word.paragraph(`One [[flor: Brown #${B}]]. E = \u222b.`);
  await asText();
  const was = word.text();
  for (const how of ["", "sentence"]) {
    word.cursor("\u222b");
    await assert.rejects(session.insert([A], how), /in an equation.*taken out.*Right arrow once, type a space, then/);
    assert.equal(word.text(), was);
  }
  word.cursor("One ");                                 // elsewhere in that paragraph it goes in
  await session.insert([A]);
  assert.equal(word.text().match(/flor:/g).length, 2);
});

test("another style: the space in front of a citation behind a name is the person's, so a word about it", async () => {
  start({}, "nature");
  word.paragraph("See  and .");
  word.cursor("See ");
  await session.insert([A], "sentence");
  word.cursor("and ");
  await session.insert([B]);
  let r = await session.changeStyle("apa");
  assert.match(said(r), /Check the space in front of 1 citation behind a name/);
  assert.doesNotMatch(said(await session.refresh()), /Check the space/);
  r = await session.changeStyle("nature");             // there never was a space
  assert.doesNotMatch(said(r), /Check the space/);
  await session.changeStyle("apa");
  word.cursor("Adams"); type(" ");
  assert.doesNotMatch(said(await session.changeStyle("apa")), /Check the space/);
  r = await session.changeStyle("nature");
  assert.match(said(r), /Check the space in front of 1 citation/);
});

test("the document says when a new style is chosen, and what else it carries stays", async () => {
  await threeCitations("apa");
  await session.setInstant("on");
  await session.insert([B], "list").catch(() => {});
  const had = await extras();
  await session.changeStyle("nature");
  const { style, locale, language, ...rest } = await extras();
  const { style: _s, locale: _l, language: _g, ...before } = had;
  assert.deepEqual([rest, style.name], [before, "nature"]);
  assert.equal(parsePrefs([...word.properties].map(([key, value]) => ({ key, value }))).style.id, "http://www.zotero.org/styles/nature");
});

test("watching: Word says when a paragraph changed, an older one when the cursor moved", async () => {
  for (const [wordApi, how] of [[1.9, /changed paragraphs, 1 so far/], [1.5, /moves of the cursor, 1 so far/]]) {
    start({ wordApi });
    let heard = 0;
    const stop = await doc.watch(() => { heard += 1; });
    await word.touch();
    assert.equal(heard, 1);
    assert.match(doc.howWatched(), how);
    await stop();
    await word.touch();
    assert.deepEqual([heard, doc.howWatched()], [1, ""]);
  }
});

// ------------------------------------------------------------------ Undo of an update, step by step
for (const [style, parts, undos] of [["apa", ["By [[flor: x #" + B + "]]."], 4], ["nature", ["By [[flor: x #" + B + "]]."], 5],
  ["apa", ["See", { note: ["Also [[flor: x #" + B + "]] and ", { code: citationCode(newCitation([{ id: A, uris: [ITEM_URI + A], itemData: PAPERS[A] }])), text: "[?]" }] }], 4]]) {
  const where = parts.length > 1 ? "in a footnote" : "in the text";
  test(`a marker back by Undo, ${style}, ${where}: few steps, left alone on the way, never a second citation`, async () => {
    const typed = async () => {
      start({}, style);
      word.tellsCodes = style === "nature";
      word.paragraph(parts);
      await session.refresh({ typed: false });         // the one that is there already is up to date
      word.past = [];
      const before = await session.look();
      const was = word.stories.map((s) => word.text(s)).join("");
      assert.equal((await session.refresh()).markers.done, 1);
      const steps = word.past.length;
      assert.equal(steps, undos);
      return { before, was, after: await session.look(), steps };
    };
    const { before, was, after, steps } = await typed();
    for (let left = steps; left > 0; left -= 1) {
      word.undo();
      const now = await session.look();
      const known = [before, after].some((s) => s.cites === now.cites && s.markers.join() === now.markers.join());
      assert.ok(now.halfway.length || known, `${steps - left + 1}: ${word.text()}`);
    }
    assert.equal(word.stories.map((s) => word.text(s)).join(""), was);
    assert.deepEqual(await session.look(), { ...before, back: before.markers });
    // Update, wherever Undo stopped
    for (let k = 1; k <= steps; k += 1) {
      await typed();
      const done = word.stories.map((s) => word.text(s)).join("");
      word.undo(k);
      const there = word.stories.some((s) => word.text(s).includes("[[flor"));
      const r = await session.refresh();
      if (there) assert.equal(r.markers.done + r.markers.undone.length, 1);            // it became a citation, or Update says that it is gone
      if (r.markers.undone.length) assert.match(said(r), /Undo had brought back 1 text marker beside its citation\. The citation stays, the marker is gone: "\[\[flor: x/);
      assert.equal(word.stories.map((s) => word.text(s)).join(""), done, `after ${k} of ${steps}`);
      assert.equal(cites().length, parts.length);
    }
  });
}

// ------------------------------------------------------------------ a marker beside a citation of the same paper that isn't its own
const marker = `[[flor: Brown and Ng 2019 #${B}]]`;
const cited = (id) => ({ code: citationCode(newCitation([{ id, uris: [ITEM_URI + id], itemData: PAPERS[id] }])), text: "(old)" });
for (const tellsCodes of [false, true]) {
  for (const [what, parts] of [["at the end of the line before", [[`One ${marker}`], [cited(B), " says so."]]], ["a new line in between", [[`One ${marker}\v`, cited(B), "."]]],
    ["a tab in between", [[`${marker}\t`, cited(B)]]], ["a space in between", [[`One ${marker} `, cited(B), "."]]], ["the edge of a table cell in between", [[`${marker}\u0007`, cited(B)]]]]) {
    test(`a marker, and then the same citation, ${what}${tellsCodes ? ", where Word tells the codes" : ""}: both are citations`, async () => {
      word.tellsCodes = tellsCodes;
      parts.forEach((p) => word.paragraph(p));
      assert.deepEqual((await doc.readDocument({ typed: true })).markers.map((m) => m.twin), [""]);
      const now = await session.look();
      assert.deepEqual([now.markers, now.halfway, now.unsure], [[marker], [], []]);                   // While You Write takes it at once
      const r = await session.refresh({ answers: new Map() });
      assert.deepEqual([r.markers.done, r.markers.undone, cites().length], [1, [], 2]);
      assert.deepEqual(cites().map((f) => data(f).citationItems[0].uris[0]), [ITEM_URI + B, ITEM_URI + B]);
      assert.doesNotMatch(word.text(), /flor/);
    });
  }

  test(`the same with a citation Florilegium made of the same marker${tellsCodes ? ", where Word tells the codes" : ""}`, async () => {
    word.tellsCodes = tellsCodes;
    word.paragraph("One ").paragraph(`${marker} says so.`);
    await session.refresh();
    word.cursor("One "); type(marker);
    assert.equal((await session.refresh()).markers.done, 1);
    assert.equal(word.text(), "One (Brown & Ng, 2019)\r(Brown & Ng, 2019) says so.\r");
    word.cursor("One "); type(`${marker} `);           // one space, and it is a citation of its own
    assert.equal((await session.refresh()).markers.done, 1);
    assert.equal(cites().length, 3);
  });

  test(`a marker right in front of the same citation, and nobody knows why: both stay, and Update says so${tellsCodes ? " (codes told)" : ""}`, async () => {
    word.tellsCodes = tellsCodes;
    word.paragraph([`One ${marker}`, cited(B), "."]).paragraph(`Two [[flor: Adams 2020 #${A}]].`);
    const r = await session.refresh();
    assert.deepEqual([r.markers.done, r.markers.undone, r.markers.left.map((m) => m.text)], [1, [], [marker]]);
    assert.ok(word.text().startsWith(`One ${marker}(`), word.text());
    assert.equal(cites().length, 2);
    assert.match(said(r), /Left as text, the same citation stands right behind it\. Delete one of the two: \[\[flor: Brown and Ng 2019/);
    assert.deepEqual([(await session.look()).unsure, (await session.look()).halfway], [[marker], []]);
    word.body.nodes.splice(word.body.nodes.findIndex((n) => n.t === "begin"), word.body.nodes.findIndex((n) => n.t === "end") - word.body.nodes.findIndex((n) => n.t === "begin") + 1);
    assert.equal((await session.refresh()).markers.done, 1);                              // the citation was deleted: the marker is one again
    assert.equal(cites().length, 2);
  });
}

test("Word can't tell what stands between a marker and a citation of the same: nothing is taken out", async () => {
  word.refuseStretch = true;
  word.paragraph([`One ${marker}`, cited(B), "."]);
  assert.equal((await session.refresh()).markers.done, 1);
  assert.equal(cites().length, 2);
  word.paragraph(`Two ${marker}.`);
  word.past = [];
  await session.refresh();
  while (!word.text().includes("flor")) word.undo();   // now it is one that Undo brought back, as far as anyone can tell
  const { left, undone } = (await session.refresh()).markers;
  assert.deepEqual([left.length, undone.length], [1, 0]);
  assert.ok(word.text().includes(marker));
});

test("the citation beside a marker goes while Update works: the marker isn't taken out", async () => {
  word.paragraph(`One ${marker}.`);
  word.past = [];
  await session.refresh();
  while (!word.text().includes("flor")) word.undo();
  const d = await doc.readDocument({ typed: true });
  assert.equal(d.markers[0].twin, "undone");
  const { nodes } = word.body;
  nodes.splice(nodes.findIndex((n) => n.t === "begin"), nodes.findIndex((n) => n.t === "end") - nodes.findIndex((n) => n.t === "begin") + 1);
  await assert.rejects(doc.replaceMarkers(d.markers, [], [0]), /document changed/);
  assert.ok(word.text().includes(marker));
  assert.equal((await session.refresh()).markers.done, 1);
});

test("Undo beside a citation that has Zotero's name for its paper: left alone, and taken out by Update", async () => {
  await threeCitations("apa");
  await session.unformat();
  word.past = [];
  await session.refresh();
  while (!word.text().includes("[[flor: Clark")) word.undo();
  const now = await session.look();
  assert.equal(now.halfway.length, 1);
  const { total, markers } = await session.refresh();
  assert.deepEqual([total, cites().length, markers.done + markers.undone.length > 0], [3, 3, true]);
});

test("two reference lists: both are written", async () => {
  word.paragraph(["One ", cited(A), "."]);
  for (const words of ["old list", "older list"]) word.paragraph([{ code: ' ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY ', text: words }]);
  await session.refresh({ thorough: true });
  assert.deepEqual(word.fields.filter((f) => f.code.includes("ZOTERO_BIBL")).map((f) => /^Adams, Q\. \(2020\)/.test(shown(f))), [true, true]);
});

test("Undo of Insert Citation that stopped just before the end: Update takes the rest out", async () => {
  word.paragraph(["One ", { code: citationCode(newCitation([{ id: A, uris: [ITEM_URI + A], itemData: PAPERS[A] }])), text: "[?]" }, "."]);
  word.paragraph("By .");
  await session.refresh();
  word.past = [];
  word.cursor("By ");
  await session.insert([B]);
  word.undo(word.past.length - 1);
  assert.equal(word.text(), "One (Adams, 2020).\rBy [?].\r");
  await session.refresh();
  assert.equal(word.text(), "One (Adams, 2020).\rBy .\r");
  assert.equal(word.fields.length, 1);
});

test("reading the document takes few round trips, also with notes", async () => {
  word.paragraph(["By [[flor: x #" + B + "]]."]);
  await session.refresh();
  let before = word.log.syncs;
  await session.look();
  assert.ok(word.log.syncs - before <= 3, `${word.log.syncs - before}`);
  word.paragraph(["See", { note: "Also [[flor: x #" + A + "]]." }]);
  await session.refresh();
  before = word.log.syncs;
  await session.look();
  assert.ok(word.log.syncs - before <= 5, `${word.log.syncs - before}`);
});

test("the markers in paragraphs that changed", async () => {
  word.paragraph("One [[flor: a #RAB12CD34E]] and [[flor: b #RAB12CD34E]].");
  word.paragraph("Two [[flor: unfinished");
  const [one, two] = [1, 2].map((n) => word.idOf(word.body.markAt(word.body.find(n === 1 ? "One" : "Two"))));
  assert.deepEqual(await doc.peek([one, two]), ["[[flor: a #RAB12CD34E]]", "[[flor: b #RAB12CD34E]]"]);
  assert.equal(await doc.peek([one, "gone"]), null);
});

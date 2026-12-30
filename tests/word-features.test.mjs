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
const [A, B, C] = ["RAB12CD34E", "RK4QG6M7SERLG", "RZAAAA2222"];
const paper = (id, families, year, more = {}) => ({ id, type: "article-journal", title: `Paper ${id.slice(0, 2)}`,
  author: families.map((family) => ({ family, given: "Q." })), "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] }, ...more });
const PAPERS = { [A]: paper(A, ["Adams"], 2020), [B]: paper(B, ["Brown", "Ng"], 2019, { note: "my remark" }), [C]: paper(C, ["Clark", "Ng", "Wu"], 2021) };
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

// ------------------------------------------------------------------ in a sentence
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

test("several papers in a sentence: each name with its own citation, and in a style with raised numbers no space", async () => {
  start({}, "nature");
  word.paragraph("See .");
  word.cursor("See ");
  await session.insert([B, A, C], "sentence");
  assert.equal(word.text(), "See Brown and Ng1, Adams2, and Clark et al.3.\r");
  assert.deepEqual(cites().map(look), ["<sup>1</sup>", "<sup>2</sup>", "<sup>3</sup>"]);
  await session.insert([A], "sentence");               // right behind a raised number
  assert.ok(word.text().includes("Clark et al.3Adams2."));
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
  assert.equal(word.text(), "EnergyAdams (2020) E = \u222b.\r");
  word.cursorIn(word.fields[0]);
  await assert.rejects(session.insert([B], "sentence"), /cursor is inside a citation/);
  assert.equal(word.text(), "EnergyAdams (2020) E = \u222b.\r");
  word.cursor("E =");
  let made = 0;                                        // the second of two isn't taken: both go, with their names
  word.changeText = (t) => { made += t.startsWith("[?") ? 1 : 0; return made > 2 ? "" : t; };
  await assert.rejects(session.insert([B, A], "sentence"), /didn't store the citation/);
  assert.deepEqual([word.text(), word.fields.length], ["EnergyAdams (2020) E = \u222b.\r", 1]);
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

// ------------------------------------------------------------------ Instant Formatting off: text markers until Update
test("only when you click Update: Insert puts in text markers, and nothing else is touched", async () => {
  word.paragraph("One. Two. Three.");
  word.cursor("Two"); await session.insert([A]);
  await session.setInstant("off");
  assert.deepEqual([instants, await session.instantNow()], [["off"], "off"]);
  word.cursor("One");
  const r = await session.insert([B]);
  assert.deepEqual([r, describe(r)], [{ quiet: true }, []]);
  type("!");                                           // the cursor is behind it
  word.cursor("Three"); await session.insert([C], "sentence");
  assert.equal(word.text(), `One[[flor: Brown and Ng 2019 #${B}]]!. Two(Adams, 2020). ThreeClark et al. [[flor: -Clark et al. 2021 #${C}]].\r`);
  word.cursorIn(cites()[0]);                           // an edit updates the citations, and leaves the markers for Update
  const { model } = await session.openAtCursor();
  model.items[0].locator = "5";
  const edited = await session.saveCitation(model);
  assert.match(word.text(), /Two\(Adams, 2020, p\. 5\)\. Three/);
  assert.deepEqual([edited.markers.done, word.text().match(/flor/g).length], [0, 2]);
  assert.equal((await session.refresh()).markers.done, 2);
  assert.equal(word.text(), "One(Brown & Ng, 2019)!. Two(Adams, 2020, p. 5). ThreeClark et al. (2021).\r");
  assert.equal(await session.instantNow(), "off");     // the person's choice stays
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

test("text again while it was off already: Update doesn't turn it on", async () => {
  await threeCitations("apa");
  await session.setInstant("off");
  const r = await session.unformat();
  assert.equal(r.unformatted.turnsOff, false);
  await session.refresh();
  assert.equal(await session.instantNow(), "off");
  await session.setInstant("on");
  await session.unformat();
  assert.equal(await session.instantNow(), "off");
  await session.refresh();
  assert.equal(await session.instantNow(), "on");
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
  await session.setInstant("off");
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
      assert.ok(now.halfway || known, `${steps - left + 1}: ${word.text()}`);
    }
    assert.equal(word.stories.map((s) => word.text(s)).join(""), was);
    assert.deepEqual(await session.look(), before);
    // Update, wherever Undo stopped
    for (let k = 1; k <= steps; k += 1) {
      await typed();
      const done = word.stories.map((s) => word.text(s)).join("");
      word.undo(k);
      await session.refresh();
      assert.equal(word.stories.map((s) => word.text(s)).join(""), done, `after ${k} of ${steps}`);
      assert.equal(cites().length, parts.length);
    }
  });
}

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

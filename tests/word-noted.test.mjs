// Numbers that a citation's hidden data leaves open (word/noted.js), so that Update writes only the text when a citation gets another number.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { createSession } from "../word/session.js";
import { isAsNoted, isOpen, note, notedIn, notedRuns } from "../word/noted.js";
import { makeDocumentFormatter } from "../word/cite.js";
import { ITEM_URI, citationCode, newCitation, newPrefs, parseCitation, prefsProperties } from "../word/zotero.js";
import { FakeWord, look, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const [A, B, C, D] = ["RAB12CD34E", "RK4QG6M7SERLG", "RZAAAA2222", "RD2222DDDD"];
const paper = (id, family, year) => ({ id, type: "article-journal", title: `Paper ${id.slice(0, 2)}`, author: [{ family, given: "Q." }],
  "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] } });
const PAPERS = { [A]: paper(A, "Adams", 2020), [B]: paper(B, "Brown", 2019), [C]: paper(C, "Clark", 2021), [D]: paper(D, "Dunn", 2022) };
const STYLES = Object.fromEntries(["apa", "nature", "american-chemical-society"].map((id) => [id, read(`./fixtures/${id}.csl`)]));
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const library = {
  items: async (_b, ids) => ({ items: ids.filter((i) => PAPERS[i]).map((i) => PAPERS[i]), missing: [], retracted: [] }),
  styles: async () => ({ default: "nature", styles: [] }),
  style: async (_b, id) => ({ id, title: id, xml: STYLES[id], parent: "", default_locale: "" }),
  locale: async (_b, lang) => ({ lang, xml: locales["en-US"] }),
};

test("what a text still has of the noted one, when the person has typed something beside it or into its brackets", () => {
  for (const [text, open, now, has] of [["2", "#", "see 2", "2"], ["[2, p. 5]", "[#, p. 5]", "[see 14, p. 5; and more]", "14, p. 5"], ["3\u20135", "#\u2013#", "see 3\u20135!", "3\u20135"],
    ["2", "#", "7,2", null], ["2", "#", "", null], ["(2)", null, "(cf. 2)", "2"], ["(2)", null, "(cf. 21)", null], ["(Lo #2)", null, "(see Lo #2)", "Lo #2"], ["2", "#", "S2", null]]) {
    const props = {};
    note(props, [{ text }], open && [{ text: open }]);
    assert.equal(notedIn(props, now), has, `${text} in ${now}`);
  }
  assert.equal(notedIn({}, "2"), null);
});

let word;
let session;
const connected = () => {
  const s = createSession({ doc, library, usEnglish: async () => locales["en-US"], onInstant: () => {} });
  s.connect("https://127.0.0.1:23121");
  return s;
};
function start(style = "nature") {
  word = new FakeWord().install();
  session = connected();
  const p = newPrefs();
  Object.assign(p.style, { id: `http://www.zotero.org/styles/${style}`, locale: "en-US" });
  for (const { key, value } of prefsProperties(p)) word.properties.set(key, value);
}
beforeEach(() => start());
const data = (f) => parseCitation(f.code).data;
const notes = (f) => { const { formattedCitation, plainCitation } = data(f).properties; return [formattedCitation, plainCitation]; };
const cites = () => word.fields.filter((f) => !f.code.includes("ZOTERO_BIBL"));
const numbers = () => cites().map(shown).join(" ");
const write = (f, text) => {                           // by the person, in place of the citation's text
  const { nodes } = f.story;
  const from = nodes.findIndex((n) => n.t === "sep" && n.f === f) + 1;
  nodes.splice(from, nodes.findIndex((n) => n.t === "end" && n.f === f) - from, ...[...text].map((c) => ({ t: "ch", c, fmt: { sup: true } })));
};
// As Zotero or an older Florilegium wrote it.
const old = (id, text) => {
  const d = newCitation([{ id, uris: [ITEM_URI + id], itemData: PAPERS[id] }], text);
  d.properties.formattedCitation = `\\super ${text}\\nosupersub{}`;
  return { code: citationCode(d), text };
};

test("what a citation shows against what its data notes", () => {
  const open = (formattedCitation) => ({ formattedCitation });
  const fits = (rtf, ...texts) => texts.map((t) => isAsNoted(open(rtf), t));
  assert.deepEqual(fits("\\super #\\nosupersub{}", "3", "12", "3,4", "3a", "see 3", ""), [true, true, false, false, false, false]);
  assert.deepEqual(fits("[#, #\\uc0\\u8211{}#, p. 4]", "[1, 3\u20135, p. 4]", "[1,\u00a03\u20135, p.\u00a04]", "[1, 3\u20135, p. 5]", "[1, 3, p. 4]"), [true, true, false, false]);
  assert.deepEqual(fits("(#) see (a|b)*", "(7) see (a|b)*", "(7) see a"), [true, false]);
  assert.deepEqual([isAsNoted({ plainCitation: "#2", formattedCitation: "#2" }, "32"), isAsNoted({}, "anything")], [false, true], "Zotero's own data");
  const runs = notedRuns(open("{\\i{}see} \\super #,#\\nosupersub{}"), "see 11,2");
  assert.deepEqual(runs.map((r) => [r.text, r.i, r.sup]), [["see", true, false], [" ", false, false], ["11,2", false, true]]);
  assert.equal(notedRuns(open("#,#"), "1").map((r) => r.text).join(""), "#,#", "another text: as it is noted");
});

test("the formatter tells the numbers of papers from a page, a year or a suffix", () => {
  const styled = (id) => makeDocumentFormatter({ id, xml: STYLES[id] }, { locales });
  const three = [{ id: A }, { id: B }, { id: C }];
  const given = [{ citationItems: three }, { citationItems: [{ id: B, locator: "12", label: "page" }, { id: D, suffix: " of 1999" }] }, { citationItems: [{ id: A, prefix: "see #3, " }] }];
  const nature = styled("nature").format(given, PAPERS);
  assert.deepEqual(nature.citations.map((t) => t.replace(/<[^>]*>/g, "")), ["1\u20133", "2,4 of 1999", "see #3, 1"]);
  assert.deepEqual(nature.open, ["<sup>#\u2013#</sup>", "<sup>#,# of 1999</sup>", null], "a # of the person's own: no number is left open");
  assert.match(nature.list.entries[0].html, />1\.</);
  const acs = styled("american-chemical-society").format(given.slice(0, 2), PAPERS);
  assert.deepEqual(acs.open.map((t) => t.replace(/<[^>]*>/g, "").replace(/\s/g, " ")), acs.citations.map((t, i) => t.replace(/<[^>]*>/g, "").replace(/\s/g, " ").replace(i ? /[24](?=[,)( ]|$)/g : /[13]/g, "#")));
  assert.deepEqual(styled("apa").format(given, PAPERS).open, [null, null, null]);
  assert.ok(![nature, acs].some((made) => /[\ufdd0-\ufdd9]/.test(JSON.stringify([made.citations, made.list]))));
  const alone = styled("nature").withNumbers(given[1], new Map([[B, 7], [D, 12]]), PAPERS);
  assert.deepEqual([alone.html, alone.open], ["<sup>7,12 of 1999</sup>", "<sup>#,# of 1999</sup>"]);
});

test("a citation in front of others: only their numbers are written, not their data", async () => {
  word.paragraph("Zero . One . Two . Three .");
  for (const [at, ...ids] of [["One ", A], ["Two ", B, C], ["Three ", A, C]]) { word.cursor(at); await session.insert(ids); }
  assert.equal(numbers(), "1 2,3 1,3");
  assert.deepEqual(cites().map(notes), [["\\super #\\nosupersub{}", undefined], ["\\super #,#\\nosupersub{}", undefined], ["\\super #,#\\nosupersub{}", undefined]]);
  const were = cites().map((f) => f.code);
  word.past = [];
  word.cursor("Zero ");
  await session.insert([D]);
  assert.equal(numbers(), "1 2 3,4 2,4");
  assert.deepEqual(cites().slice(1).map((f) => f.code), were);
  assert.deepEqual(cites().map(look), ["<sup>1</sup>", "<sup>2</sup>", "<sup>3,4</sup>", "<sup>2,4</sup>"]);
  assert.deepEqual([await session.refresh()].map((r) => [r.written, r.questions.length]), [[0, 0]], "nothing is left to write");
  word.cursorIn(cites()[2]);                           // an edit of one, with its number as it is
  const model = await session.openCitation();
  assert.equal(model.byHand, false);
  model.items[0].locator = "9";
  await session.saveCitation(model);
  assert.deepEqual([numbers(), notes(cites()[2])[1]], ["1 2 3,4 2,4", undefined]);
});

test("one citation is written first and looked at only until Word has taken a number as written", async () => {
  word.paragraph("Zero . One . Two . Three .");
  for (const [at, id] of [["Zero ", A], ["One ", B], ["Two ", C], ["Three ", D]]) { word.cursor(at); await session.insert([id]); }
  session = connected();                               // Word was closed in between, say
  const trips = [];
  for (let k = 0; k < 2; k += 1) {
    const f = cites()[0];                              // the first citation goes, and the others get other numbers
    const [i, j] = ["begin", "end"].map((t) => word.body.nodes.findIndex((x) => x.t === t && x.f === f));
    word.body.nodes.splice(i, j - i + 1);
    const { syncs } = word.log;
    assert.equal((await session.refresh()).written, 3 - k);
    trips.push(word.log.syncs - syncs);
  }
  assert.deepEqual([numbers(), trips[1] < trips[0]], ["1 2", true], trips.join());
});

test("three numbers in a row become a range: that is noted once, and its next numbers aren't", async () => {
  word.paragraph("Zero . One . Two . Three .");
  for (const [at, ...ids] of [["One ", A], ["Two ", B], ["Three ", A, B, C]]) { word.cursor(at); await session.insert(ids); }
  const last = () => cites()[cites().length - 1];
  assert.deepEqual([shown(last()), notes(last())[0]], ["1\u20133", "\\super #\\uc0\\u8211{}#\\nosupersub{}"]);
  word.cursor("Zero ");
  await session.insert([B]);
  assert.equal(numbers(), "1 2 1 1\u20133");
  const { code } = last();
  word.cursor("Zero ");
  await session.insert([D]);
  assert.deepEqual([numbers(), last().code === code], ["1 2 3 2 2\u20134", true]);
});

test("citations of Zotero or an older Florilegium: left alone while their numbers are right, open from their next number on", async () => {
  word.paragraph(["Zero . One ", old(A, "1"), " two ", old(B, "2"), "."]);
  const were = cites().map((f) => f.code);
  assert.equal((await session.refresh()).written, 0);
  assert.deepEqual(cites().map((f) => f.code), were);
  word.cursor("Zero ");
  await session.insert([C]);
  assert.deepEqual([numbers(), cites().map((f) => notes(f)[1])], ["1 2 3", [undefined, undefined, undefined]]);
  assert.deepEqual(cites().slice(1).map((f) => data(f).citationID), were.map((code) => parseCitation(code).data.citationID));
});

test("a number typed over by hand is put right; anything else that was changed is asked about", async () => {
  word.paragraph("One . Two .");
  for (const [at, id] of [["One ", A], ["Two ", B]]) { word.cursor(at); await session.insert([id]); }
  write(cites()[1], "7");
  const r = await session.refresh();
  assert.deepEqual([r.questions.length, numbers()], [0, "1 2"]);
  write(cites()[1], "2, 5");
  const asked = await session.refresh();
  assert.deepEqual([asked.questions.map((q) => [q.now, q.would]), numbers()], [[["2, 5", "2"]], "1 2, 5"]);
  await session.refresh({ answers: new Map([[asked.questions[0].name, "keep"]]) });
  assert.deepEqual([numbers(), notes(cites()[1])[1], data(cites()[1]).properties.dontUpdate], ["1 2, 5", "2, 5", true]);
});

test("a style with names notes the whole text again, and back", async () => {
  word.paragraph("One . Two .");
  for (const [at, id] of [["One ", A], ["Two ", B]]) { word.cursor(at); await session.insert([id]); }
  await session.changeStyle("apa");
  assert.deepEqual(cites().map(notes), [["(Adams, 2020)", "(Adams, 2020)"], ["(Brown, 2019)", "(Brown, 2019)"]]);
  await session.changeStyle("american-chemical-society");
  assert.deepEqual([cites().map((f) => isOpen(data(f).properties)), cites().map(look)], [[true, true], ["<sup>1</sup>", "<sup>2</sup>"]]);
});

// The Word side (word/document.js) and the pane's steps (word/session.js) against a stand-in for Word (word-fake.mjs). What
// real Word does with the same calls is checked by hand: word/CHECK.md.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { createSession, describe } from "../word/session.js";
import { ITEM_URI, citationCode, listCode, newCitation, newPrefs, parseCitation, parsePrefs, prefsProperties } from "../word/zotero.js";
import { FakeWord, loadDocumentXml, look, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const paper = (id, family, year, more = {}) => ({ id, type: "article-journal", title: `Paper ${id}`, author: [{ family, given: "A." }],
  "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] }, ...more });
const PAPERS = Object.fromEntries([paper("RA", "Adams", 2020), paper("RB", "Brown", 2019), paper("RC", "Clark", 2021, { note: "my remark" }),
  paper("RZEFGH2345", "Zhou", 2018)].map((p) => [p.id, p]));
const NOTE_STYLE = `<?xml version="1.0" encoding="utf-8"?><style xmlns="http://purl.org/net/xbiblio/csl" class="note" version="1.0"><info>
  <title>Notes for tests</title><id>http://www.zotero.org/styles/test-notes</id><updated>2026-01-01T00:00:00+00:00</updated></info>
  <citation><layout suffix="." delimiter="; "><names variable="author"><name form="short"/></names><text variable="title" prefix=", " font-style="italic"/>
  </layout></citation></style>`;
const STYLES = { apa: read("./fixtures/apa.csl"), nature: read("./fixtures/nature.csl"), "test-notes": NOTE_STYLE };
const usEnglish = async () => read("../vendor/locales-en-US.xml");

const asked = [];
const library = {
  items: async (_b, ids) => { asked.push(ids); return { items: ids.filter((i) => PAPERS[i]).map((i) => PAPERS[i]), missing: ids.filter((i) => !PAPERS[i]), retracted: ids.filter((i) => i === "RB") }; },
  styles: async () => ({ default: "nature", styles: [] }),
  style: async (_b, id) => { if (!STYLES[id]) throw new Error("Florilegium: The style isn't installed."); return { id, title: id, xml: STYLES[id], parent: "", default_locale: (/default-locale="([^"]+)"/.exec(STYLES[id]) || [])[1] || "" }; },
  locale: async (_b, lang) => ({ lang, xml: (await usEnglish()).replace("“", "‘").replace("”", "’") }),
};

let word;
let session;
function start(options) {
  word = new FakeWord(options).install();
  asked.length = 0;
  session = createSession({ doc, library, usEnglish });
  session.connect("https://127.0.0.1:23121");
}
beforeEach(() => start());
const data = (f) => parseCitation(f.code).data;
const settings = () => parsePrefs([...word.properties].map(([key, value]) => ({ key, value })));
const zotero = (key, item, text, props = {}) => {
  const d = newCitation([{ id: 9, uris: [`http://zotero.org/users/5/items/${key}`], itemData: item }], text);
  Object.assign(d.properties, props);
  return { code: citationCode(d), text };
};
const useStyle = (name, more = {}) => {
  const p = newPrefs();
  Object.assign(p.style, { id: `http://www.zotero.org/styles/${name}`, locale: "en-US" }, more);
  for (const { key, value } of prefsProperties(p)) word.properties.set(key, value);
};

test("a first citation: a Zotero field at the cursor, numbered, with Zotero's settings and the style in the document", async () => {
  word.paragraph("Carbon sorbs it. Gels do too.");
  word.cursor("sorbs it");
  const r = await session.insert(["RA"]);
  assert.equal(word.text(), "Carbon sorbs it1. Gels do too.\r");
  assert.equal(look(word.fields[0]), "<sup>1</sup>");
  const { code } = word.fields[0];
  assert.ok(code.startsWith(' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"') && code.endsWith("} "));
  assert.equal(data(word.fields[0]).properties.formattedCitation, "\\super #\\nosupersub{}");      // see noted.js
  assert.deepEqual(data(word.fields[0]).citationItems[0].uris, [ITEM_URI + "RA"]);
  assert.equal(settings().style.id, "http://www.zotero.org/styles/nature");
  assert.equal(settings().prefs.fieldType, "Field");
  assert.equal(word.xmlParts.length, 1);
  assert.deepEqual(await session.styleNow(), { id: "nature", title: "nature" });
  assert.deepEqual([r.total, r.references, r.odd.length], [1, 1, 0]);

  word.cursor("Carbon");
  await session.insert(["RC", "RB"]);
  assert.equal(word.text(), "Carbon1,2 sorbs it3. Gels do too.\r");
  assert.equal(word.xmlParts.length, 1);
  assert.ok(!word.fields[0].code.includes("my remark"), "private notes stay out of the document");
});

test("Refresh works with Florilegium closed, and writes nothing when nothing changed", async () => {
  word.paragraph("One. Two.");
  word.cursor("One"); await session.insert(["RA"]);
  word.cursor("Two"); await session.insert(["RB"]);
  session.connect(null);
  word.log.writes = 0;
  assert.equal(describe(await session.refresh())[0].text, "2 citations of 2 references. Everything was already up to date.");
  assert.equal(word.log.writes, 0);
  // The first citation is deleted in the text: the other one becomes number 1.
  const { body } = word;
  body.nodes.splice(body.nodes.findIndex((n) => n.t === "begin"), body.nodes.findIndex((n) => n.t === "end") - body.nodes.findIndex((n) => n.t === "begin") + 1);
  await session.refresh();
  assert.equal(word.text(), "One. Two1.\r");
});

test("the reference list: in its own empty line, formatted, in Word's Bibliography style, and the text after it stays apart", async () => {
  word.paragraph("Both").paragraph("").paragraph("Appendix", "Heading 1");
  word.cursor("Both");
  await assert.rejects(session.addList(), /empty line/);
  await session.insert(["RB", "RA"]);
  word.selection = word.body.range(word.body.nodes.length - 10, word.body.nodes.length - 10);
  await session.addList();
  const bib = word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
  assert.equal(bib.code, listCode());
  assert.equal(look(bib), "1.\tBrown, A. Paper RB. <i>Test Journal</i> <b>1</b>, (2019).\r2.\tAdams, A. Paper RA. <i>Test Journal</i> <b>1</b>, (2020).");
  const styles = word.body.nodes.filter((x) => x.c === "\r").map((x) => x.style);
  assert.deepEqual(styles, ["Normal", "Bibliography", "Bibliography", "Heading 1"]);
  assert.ok(word.text().endsWith("(2020).\rAppendix\r"));
  assert.equal(word.styles.Bibliography.leftIndent > 0 && word.styles.Bibliography.firstLineIndent < 0, true);
  assert.equal(settings().style.bibliographyStyleHasBeenSet, true);

  word.styles.Bibliography = { mine: true };                    // the person's own changes to the style stay
  word.cursor("Both"); await session.insert(["RC"]);
  assert.deepEqual(word.styles.Bibliography, { mine: true });
  assert.equal(shown(bib).split("\r").length, 3);
  assert.match(look(bib), /^1\.\tClark/);
  await assert.rejects(session.addList(), /already has a reference list/);
});

test("a list Zotero made, which ends with a paragraph mark: the next heading doesn't join the last entry", async () => {
  useStyle("nature", { bibliographyStyleHasBeenSet: true });
  word.paragraph(["As shown", zotero("AAAA1111", PAPERS.RA, "7"), "."]);
  word.paragraph([{ code: listCode(), text: "7.\tOld entry.\rAnother.\r" }, "Appendix"], "Bibliography");
  await session.refresh({ thorough: true });
  assert.equal(word.text(), "As shown1.\r1.\tAdams, A. Paper RA. Test Journal 1, (2020).\rAppendix\r");
});

test("a list that ends with a paragraph mark gets no empty lines, however often the style changes", async () => {
  for (const keepsMark of [true, false]) {             // Word on a Mac leaves the last mark there itself
    start();
    word.keepsMark = keepsMark;
    useStyle("nature", { bibliographyStyleHasBeenSet: true });
    word.paragraph(["As shown", zotero("AAAA1111", PAPERS.RA, "7"), zotero("BBBB1111", PAPERS.RB, "8"), "."]);
    word.paragraph([{ code: listCode(), text: "7.\tOld entry.\rAnother.\r" }, "Appendix"], "Bibliography");
    for (const style of ["apa", "nature", "apa", "nature"]) {
      const r = await session.changeStyle(style);
      assert.deepEqual([r.listsWritten, r.odd, r.unstyled], [1, [], ""]);
      assert.match(word.text(), /[^\r]\r[^\r]+\r[^\r]+\rAppendix\r$/, `${style}, ${keepsMark}`);
    }
    assert.equal((await session.refresh()).listsWritten, 0);
  }
});

test("an entry that starts in italics (a work without an author) stays apart from the one before it", async () => {
  useStyle("apa");
  const note = { id: "RN", type: "report", title: "Understanding rheology", issued: { "date-parts": [[2015]] }, publisher: "TA" };
  word.paragraph([zotero("AAAA1111", PAPERS.RA, "x"), zotero("NNNN1111", note, "y"), zotero("ZZZZ1111", PAPERS.RZEFGH2345, "z")]);
  word.paragraph([{ code: listCode(), text: "old\r" }], "Bibliography");
  const r = await session.refresh({ thorough: true });
  assert.match(look(word.fields[3]), /<i>\rUnderstanding rheology<\/i>/);      // the break goes with the entry behind it
  const entries = shown(word.fields[3]).split("\r");
  assert.equal(entries.length, 4);                     // three and the list's own last mark
  assert.match(entries[0], /^Adams, A\. \(2020\)/);
  assert.match(entries[1], /^Understanding rheology\. \(2015\)/);
  assert.match(entries[2], /^Zhou/);
  assert.deepEqual(r.odd, []);
});

test("two entries that Word joined are noticed, and the next Refresh sets them apart again", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "x"), zotero("BBBB1111", PAPERS.RB, "y"), "."]);
  word.paragraph([{ code: listCode(), text: "old" }], "Bibliography");
  word.changeText = (t) => t.replace("\n", "");
  const r = await session.refresh();
  assert.equal(r.odd.length, 1);
  assert.match(describe(r).map((l) => l.text).join("\n"), /shows something else than Florilegium wrote in 1 place/);
  word.changeText = (t) => t;
  assert.equal((await session.refresh()).listsWritten, 1);
  assert.equal(shown(word.fields[2]).split("\r").length, 2);
});

test("Word refuses the paragraph style: the list is written all the same, and the pane says so", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "x"), zotero("BBBB1111", PAPERS.RB, "y"), zotero("CCCC1111", PAPERS.RC, "z"), "."]);
  word.paragraph([{ code: listCode(), text: "old\rlist\rhere" }], "Bibliography");
  word.changeText = (t) => {                           // a new paragraph comes in another style
    if (/Paper R/.test(t)) word.body.nodes.filter((n) => n.c === "\r")[2].style = "Other";
    return t;
  };
  word.refuseStyle = true;
  const r = await session.refresh({ thorough: true });
  assert.match(shown(word.fields[3]), /^1\.\tAdams, A\. Paper RA\. Test Journal 1, \(2020\)\.\r2\.\tBrown, A\. Paper RB\. Test Journal 1, \(2019\)\.\r3\.\tClark/);
  assert.equal(r.unstyled, "InvalidArgument at Paragraph.style");
  assert.match(describe(r).map((l) => l.text).join("\n"), /didn't take the style of its paragraphs.*InvalidArgument at Paragraph\.style/);
});

test("a citation in a footnote counts where the footnote's number stands", async () => {
  useStyle("nature");
  const cite = (key, id) => zotero(key, PAPERS[id], "9");
  word.paragraph(["First", cite("AAAA1111", "RA"), " then a note", { note: ["See ", cite("BBBB1111", "RB"), "."] }, " and", cite("CCCC1111", "RC"), "."]);
  word.paragraph(["End", { kind: "Endnote", note: [cite("BBBB1111", "RB")] }, { note: [cite("DDDD1111", "RZEFGH2345")] }, "."]);
  const r = await session.refresh();
  assert.deepEqual(word.fields.map(shown), ["1", "3", "2", "4", "2"]);       // text, text, footnote, footnote, endnote
  assert.equal(word.text(word.notes.Footnote[0].story), "See 2.\r");
  assert.deepEqual(word.fields.slice(2).map((f) => data(f).properties.noteIndex), [1, 2, 1]);
  assert.equal(r.inNotes, 3);
  assert.match(describe(r)[0].text, /^5 citations of 4 references, 3 in footnotes or endnotes\.$/);
});

test("a document from the Python script: taken over without a change; then another style for all of it", async () => {
  loadDocumentXml(word, read("./fixtures/zotero-word-document.xml"));
  for (const m of read("./fixtures/zotero-word-custom.xml").matchAll(/name="([^"]+)"><vt:lpwstr>([^<]*)</g)) {
    word.properties.set(m[1], m[2].replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&"));
  }
  const before = [word.text(), word.fields.map((f) => f.code)];
  session.connect(null);
  await assert.rejects(session.refresh(), /style \(apa\) isn't stored in it yet. Start Florilegium/);
  session.connect("https://127.0.0.1:23121");
  const r = await session.refresh();
  assert.deepEqual([word.text(), word.fields.map((f) => f.code)], before);
  assert.deepEqual([r.written, r.listsWritten, settings().sessionID], [0, 0, "bNAwzi5b"]);

  await session.changeStyle("nature");
  assert.deepEqual(word.fields.slice(0, 3).map(look), ["<sup>1,2</sup>", "<sup>2</sup>", "<sup>3</sup>"]);
  assert.match(look(word.fields[3]), /^1\.\tSample, A\. .*\r2\.\tExample, C\., Tester, B\. & Müller/);
  assert.equal(settings().style.id, "http://www.zotero.org/styles/nature");
  assert.notEqual(settings().sessionID, "bNAwzi5b");
  await session.changeStyle("apa");
  assert.deepEqual([word.text(), word.fields.map(look).slice(0, 3).join()], [before[0], word.fields.slice(0, 3).map(shown).join()]);   // no superscript left over
});

test("Zotero reads the whole document again after another style or newer details, and only then", async (t) => {
  // It remembers a document by the session ID. With the old one and another style, adding a citation from Zotero's tab failed:
  // "experienced an error updating your document" (0.6.3, Zotero 10.0.11).
  const ids = [];
  const now = () => { ids.push(settings().sessionID); return ids.at(-1); };
  word.paragraph("One. Two.").paragraph("");
  word.cursor("One"); await session.insert(["RA"]);
  word.selection = word.body.range(word.body.nodes.length - 1, word.body.nodes.length - 1);
  await session.addList(); now();
  word.cursor("Two"); await session.insert(["RC"]);
  await session.refresh();
  await session.changeStyle("nature");
  assert.equal(now(), ids[0], "more citations, and the same style once more: Zotero sees those by itself");
  await session.changeStyle("apa");
  assert.notEqual(now(), ids[1], "another style");
  const was = PAPERS.RA;
  t.after(() => { PAPERS.RA = was; });
  PAPERS.RA = { ...was, title: "A better title" };
  assert.equal((await session.refresh()).listsWritten, 1);
  assert.notEqual(now(), ids[2], "newer details of a paper Zotero knows only from the document");
  await session.refresh();
  assert.equal(now(), ids[3]);
  await session.changeStyle("nature"); now();
  useStyle("nature", { locale: "en-GB", bibliographyStyleHasBeenSet: true });        // as 0.6.3 wrote it
  word.properties.set("ZOTERO_PREF_1", word.properties.get("ZOTERO_PREF_1").replace(settings().sessionID, now()));
  await session.refresh();
  assert.notEqual(now(), ids[5], "another language in the settings");
  assert.equal(settings().style.locale, "en-US");
  await session.refresh();
  assert.equal(now(), ids[7]);
});

test("the language: a style's own isn't passed on to the next style, one chosen for the document is", async (t) => {
  PAPERS.RN = { id: "RN", type: "article-journal", title: "Water", "container-title": "Test Journal", issued: { "date-parts": [[2020]] } };
  t.after(() => { delete PAPERS.RN; });
  const begin = (...settingsNow) => {
    word = new FakeWord().install();
    word.paragraph(["A", zotero("AAAA1111", PAPERS.RN, "x"), "."]);
    useStyle(...settingsNow);
  };
  const now = () => [shown(word.fields[0]), settings().style.locale];
  const [US, GB] = [["(“Water,” 2020)", "en-US"], ["(‘Water,’ 2020)", "en-GB"]];
  begin("apa");
  await session.changeStyle("apa");
  assert.deepEqual(now(), US);
  await session.changeStyle("nature");
  assert.equal(settings().style.locale, "en-US", "or Zotero's Document Preferences would offer British English for the next style");
  await session.refresh();
  await session.changeStyle("apa");
  assert.deepEqual(now(), US);

  begin("nature", { locale: "en-GB" });          // from Florilegium's converter: British English, though nobody chose it
  await session.changeStyle("apa");
  assert.deepEqual(now(), US);
  begin("nature", { locale: "" });               // from Zotero
  await session.refresh();
  await session.changeStyle("apa");
  assert.deepEqual(now(), US);

  begin("apa", { locale: "en-GB" });             // chosen in Zotero
  await session.refresh();
  assert.deepEqual(now(), GB);
  await session.changeStyle("nature");
  await session.refresh();
  await session.changeStyle("apa");
  assert.deepEqual(now(), GB);
  word.properties.clear();                             // Word's Document Inspector takes the settings out
  await session.refresh();
  assert.deepEqual(now(), GB);
  useStyle("nature", { locale: "" });                  // another style, chosen in Zotero
  await session.refresh();
  await session.changeStyle("apa");
  assert.deepEqual(now(), GB);

  session.connect(null);                               // Florilegium isn't running, and the language is changed in Zotero
  useStyle("apa", { locale: "de-DE" });
  await session.refresh();
  assert.deepEqual(now(), [GB[0], "de-DE"], "Zotero's choice stays for later");
  useStyle("apa");
  await session.refresh();
  assert.deepEqual(now(), US);
  session.connect("https://127.0.0.1:23121");
  useStyle("nature", { locale: "de-DE" });
  word.xmlParts = [];                                  // the Document Inspector again
  await session.refresh();
  assert.equal(settings().style.locale, "de-DE");
});

test("a footnote style chosen before the first citation, then one for the text: Zotero cites in the text again", async () => {
  await session.changeStyle("test-notes");
  assert.equal(settings().prefs.noteType, "1");
  await session.changeStyle("apa");
  assert.equal(settings().prefs.noteType, undefined);
});

test("citations in footnotes stay there, also when Zotero's settings are gone from the document", async () => {
  useStyle("test-notes");
  word.paragraph(["A", { note: [zotero("AAAA1111", PAPERS.RA, "x")] }, "."]);
  await session.refresh();
  word.properties.clear();
  await assert.rejects(session.changeStyle("apa"), /puts citations in the text, and this document has them in footnotes/);
});

test("the list's indents and spacing follow every choice of a style, and are the person's in between", async () => {
  const LIST = { nature: { leftIndent: 13.2, firstLineIndent: -13.2, lineSpacing: 24, spaceAfter: 0 },
    apa: { leftIndent: 36, firstLineIndent: -36, lineSpacing: 24, spaceAfter: 0 } };
  const { styles } = word;
  await session.changeStyle("apa");
  assert.deepEqual(styles.Bibliography, {}, "no list yet");
  word.paragraph("One. Two.").paragraph("");
  word.cursor("One"); await session.insert(["RA"]);
  word.selection = word.body.range(word.body.nodes.length - 1, word.body.nodes.length - 1);
  await session.addList();
  assert.deepEqual(styles.Bibliography, LIST.apa);
  await session.changeStyle("nature");                 // 0.6.3 left APA's there
  assert.deepEqual(styles.Bibliography, LIST.nature);
  assert.equal(settings().style.bibliographyStyleHasBeenSet, true);

  styles.Bibliography.lineSpacing = 12;
  word.cursor("Two"); await session.insert(["RB"]);
  await session.refresh();
  assert.equal(styles.Bibliography.lineSpacing, 12);
  const text = word.text();
  await session.changeStyle("nature");                 // the same one: only the layout is set again
  assert.deepEqual([styles.Bibliography, word.text()], [LIST.nature, text]);

  word.body.fields().at(-1).story.nodes.splice(word.body.nodes.findIndex((n) => n.t === "begin" && n.f === word.fields.at(-1)));
  word.paragraph("");                                  // the list is gone, and comes back in another style
  await session.changeStyle("apa");
  assert.deepEqual([styles.Bibliography, settings().style.bibliographyStyleHasBeenSet], [LIST.nature, false]);
  word.selection = word.body.range(word.body.nodes.length - 1, word.body.nodes.length - 1);
  await session.addList();
  assert.deepEqual(styles.Bibliography, LIST.apa);
});

test("a new list gets its layout once, also after Zotero has seen the document without one", async () => {
  word.paragraph("One.").paragraph("");
  word.cursor("One"); await session.insert(["RA"]);
  const { sessionID } = settings();
  word.selection = word.body.range(word.body.nodes.length - 1, word.body.nodes.length - 1);
  await session.addList();
  assert.equal(settings().style.bibliographyStyleHasBeenSet, true);
  assert.notEqual(settings().sessionID, sessionID, "Zotero remembers that there was no layout, and would set it again");
});

test("a style change that stops halfway: the list gets its layout with its next text", async () => {
  useStyle("apa", { bibliographyStyleHasBeenSet: true });
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "(Adams, 2020)"), "."]).paragraph([{ code: listCode(), text: "old" }], "Bibliography");
  word.styles.Bibliography = { leftIndent: 36 };
  const layout = () => [word.styles.Bibliography.leftIndent, settings().style.bibliographyStyleHasBeenSet];
  word.changeText = () => "";
  await assert.rejects(session.changeStyle("nature"), /Word didn't take/);
  word.changeText = (x) => x;
  assert.deepEqual(layout(), [36, false]);
  await session.refresh();
  assert.deepEqual(layout(), [13.2, true]);

  word.refuseLayout = true;
  const r = await session.changeStyle("apa");
  assert.match(r.unstyled, /InvalidArgument at Style\.paragraphFormat/);
  assert.deepEqual(layout(), [13.2, false]);
  word.refuseLayout = false;
  word.cursor("A"); await session.insert(["RB"]);
  assert.deepEqual(layout(), [36, true]);
});

test("a list from EndNote keeps its paragraph style, which gets the layout too; one that nothing uses stays as it is", async () => {
  useStyle("nature");
  const { styles } = word;
  styles["EndNote Bibliography"] = {};
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "1"), " B", zotero("BBBB1111", PAPERS.RB, "2"), " C", zotero("CCCC1111", PAPERS.RC, "3"), "."]);
  word.paragraph([{ code: listCode(), text: "1.\tOld\r2.\tList\r3.\tHere" }], "EndNote Bibliography");
  await session.changeStyle("apa");
  assert.equal(styles["EndNote Bibliography"].leftIndent, 36);
  assert.equal(styles.Bibliography.leftIndent, 36);
  word.body.nodes.forEach((n) => { if (n.style === "EndNote Bibliography") n.style = "Bibliography"; });
  await session.changeStyle("nature");
  assert.deepEqual([styles.Bibliography.leftIndent, styles["EndNote Bibliography"].leftIndent], [13.2, 36]);
});

test("EndNote's own indents on the entries of its list: they give way too, and only where they differ", async () => {
  useStyle("nature");
  const { styles } = word;
  styles["EndNote Bibliography"] = {};
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "1"), " B", zotero("BBBB1111", PAPERS.RB, "2"), " C", zotero("CCCC1111", PAPERS.RC, "3"), "."]);
  word.paragraph([{ code: listCode(), text: "1.\tOld\r2.\tList\r3.\tHere\r" }, "Appendix"], "EndNote Bibliography");
  const marks = () => word.body.nodes.filter((n) => n.c === "\r").map((n) => n.own || {});
  word.body.nodes.forEach((n) => { if (n.c === "\r") n.own = { firstLineIndent: 0 }; });
  await session.changeStyle("apa");
  const own = (firstLineIndent) => [{ firstLineIndent: 0 }, ...Array(3).fill({ firstLineIndent }), { firstLineIndent: 0 }];
  assert.deepEqual(marks(), own(-36), "the text before and after the list stays as it is");
  assert.equal(styles["EndNote Bibliography"].firstLineIndent, -36);
  await session.changeStyle("nature");
  assert.deepEqual(marks(), own(-13.2));

  word.body.nodes.forEach((n) => { if (n.c === "\r") delete n.own; });
  await session.changeStyle("apa");
  assert.deepEqual(marks(), Array(5).fill({}), "nothing of its own where the style does it, so changes to the style still work");
});

test("a list from EndNote with one entry, and a paragraph mark at its end", async () => {
  useStyle("nature");
  const { styles } = word;
  styles["EndNote Bibliography"] = {};
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "1"), " B."]);
  word.paragraph("x", "EndNote Bibliography").paragraph("Appendix");
  const { nodes } = word.body;
  const mark = nodes.filter((n) => n.c === "\r")[1];
  mark.own = { firstLineIndent: 0 };
  const f = { code: listCode(), story: word.body };
  nodes.splice(nodes.indexOf(mark) - 1, 0, { t: "begin", f }, { t: "sep", f });
  nodes.splice(nodes.indexOf(mark) + 1, 0, { t: "end", f });
  await session.changeStyle("apa");
  assert.equal(styles["EndNote Bibliography"].leftIndent, 36);
  assert.deepEqual(mark.own, { firstLineIndent: -36 });
  word.cursor("B"); await session.insert(["RB"]);
  assert.deepEqual(word.body.nodes.filter((n) => n.c === "\r").map((n) => n.style), ["Normal", "EndNote Bibliography", "EndNote Bibliography", "Normal"]);
});

test("a citation changed by hand: asked about, then kept or replaced", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "1"), " B", { ...zotero("BBBB1111", PAPERS.RB, "2"), text: "2 (my note)" }, "."]);
  const r = await session.refresh();
  assert.equal(r.questions.length, 1);
  assert.equal(word.text(), "A1 B2 (my note).\r");
  assert.ok(describe(r).some((l) => l.kind === "problem" && /1 citation was changed by hand/.test(l.text)));
  const answer = (a) => session.refresh({ answers: new Map([[r.questions[0].name, a]]) });
  const code = word.fields[1].code;
  await answer("keep");
  assert.equal(word.text(), "A1 B2 (my note).\r");
  assert.equal(data(word.fields[1]).properties.dontUpdate, true);
  assert.equal((await session.refresh()).questions.length, 0);
  word.fields[1].code = code;
  await answer("replace");
  assert.equal(word.text(), "A1 B2.\r");
});

test("a raised number changed by hand: the style's text comes back raised, whatever the citation says about its old look", async () => {
  useStyle("nature");
  const raisedOnes = [zotero("AAAA1111", PAPERS.RA, "1"), zotero("BBBB1111", PAPERS.RB, "2"), zotero("CCCC1111", PAPERS.RC, "3")];
  word.paragraph(["A", raisedOnes[0], " B", raisedOnes[1], " C", raisedOnes[2], "."]);
  await session.refresh();
  assert.deepEqual(word.fields.map(look), ["<sup>1</sup>", "<sup>2</sup>", "<sup>3</sup>"]);
  // By hand: words typed in place of the number, and words behind it that aren't raised.
  const inside = (f) => { const { nodes } = word.body; const from = nodes.findIndex((n) => n.t === "sep" && n.f === f); return [from + 1, nodes.findIndex((n) => n.t === "end" && n.f === f)]; };
  const put = (f, at, count, text) => word.body.nodes.splice(at, count, ...[...text].map((c) => ({ t: "ch", c, fmt: {} })));
  let [from, to] = inside(word.fields[1]);
  put(word.fields[1], from, to - from, "see 2");
  [from, to] = inside(word.fields[2]);
  put(word.fields[2], to, 0, " and others");
  const r = await session.refresh();
  assert.equal(r.questions.length, 2);
  await session.refresh({ answers: new Map(r.questions.map((q) => [q.name, "replace"])) });
  assert.deepEqual(word.fields.map(look), ["<sup>1</sup>", "<sup>2</sup>", "<sup>3</sup>"]);
});

test("from a style in which a part of the citation is in italics to one in which all of it is, and back", async () => {
  const layout = /<layout vertical-align="sup" delimiter=",">\s*<text variable="citation-number"\/>/;
  Object.assign(STYLES, {
    partly: STYLES.nature.replace("/nature<", "/partly<").replace(layout, '<layout prefix="(" suffix=")" delimiter=","><text variable="citation-number" font-style="italic"/>'),
    wholly: STYLES.nature.replace("/nature<", "/wholly<").replace(layout, '<layout prefix="(" suffix=")" delimiter="," font-style="italic"><text variable="citation-number"/>'),
  });
  try {
    useStyle("partly");
    word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "1"), " B", zotero("BBBB1111", PAPERS.RB, "2"), "."]);
    await session.refresh();
    const partly = ["(<i>1</i>)", "(<i>2</i>)"];
    assert.deepEqual(word.fields.map(look), partly);
    await session.changeStyle("wholly");
    const wholly = word.fields.map(look);
    assert.deepEqual(wholly, ["<i>(1)</i>", "<i>(2)</i>"]);
    await session.changeStyle("partly");
    assert.deepEqual(word.fields.map(look), partly);
  } finally { delete STYLES.partly; delete STYLES.wholly; }
});

test("editing: page, order, a paper less; the text follows", async () => {
  useStyle("apa");
  word.paragraph("Text here.");
  word.cursor("Text"); await session.insert(["RA", "RB", "RC"]);
  await assert.rejects((word.cursor("here"), session.openCitation()), /Click in a citation/);
  word.cursorIn(word.fields[0]);
  const model = await session.openCitation();
  assert.deepEqual(model.items.map((i) => i.line), ["Adams 2020", "Brown 2019", "Clark 2021"]);
  model.items = [{ ...model.items[2], locator: "44" }, model.items[0]];
  model.unsorted = true;
  await session.saveCitation(model);
  assert.equal(shown(word.fields[0]), "(Clark, 2021, p. 44; Adams, 2020)");
  await assert.rejects(session.saveCitation(model), /changed or was deleted meanwhile/);
});

test("the citation at the cursor: in it, at its edges and just beside it, but no further", async () => {
  word.paragraph("One. Two. x1 y");
  word.cursor("One"); await session.insert(["RA"]);
  word.cursor("Two"); await session.insert(["RB"]);
  const [one, two] = word.body.fields();
  const title = async () => (await session.openCitation()).items[0].line;
  const first = await (word.cursorIn(one, true), title());
  for (const [f, wanted] of [[one, first], [two, null]]) {
    const all = [];
    for (const put of [() => word.cursorIn(f), () => word.cursorIn(f, true), () => word.cursorIn(f, "end"),
      () => word.cursorBeside(f, true), () => word.cursorBeside(f, false)]) { put(); all.push(await title()); }
    assert.equal(new Set(all).size, 1, all.join(" | "));
    if (wanted) assert.equal(all[0], wanted); else assert.notEqual(all[0], first);
  }
  for (const text of ["On", "x1", "y"]) await assert.rejects((word.cursor(text), session.openCitation()), /Click in a citation/, text);
});

test("the cursor inside a citation, the list or a header: refused, nothing written", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "12"), "."]).paragraph([{ code: listCode(), text: "1.\tOld\r2.\tList" }]);
  word.cursorIn(word.fields[0]);
  await assert.rejects(session.insert(["RB"]), /inside a citation/);
  word.cursorIn(word.fields[1]);
  await assert.rejects(session.insert(["RB"]), /inside the reference list/);
  word.body.type = "Header";
  await assert.rejects(session.insert(["RB"]), /not in a header/);
  assert.equal(word.log.writes, 0);
  word.body.type = "MainDoc";
  const before = word.text();
  for (const f of word.fields) {
    word.cursorIn(f, true);
    await assert.rejects(session.insert(["RB"]), /The cursor is inside/);
  }
  assert.deepEqual([word.text(), word.fields.length], [before, 2]);
});

test("Word for the web: it reads, and refuses to write before touching anything", async () => {
  useStyle("nature");
  start({ platform: "OfficeOnline" });
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "5"), "."]);
  word.cursor("A");
  assert.deepEqual([doc.support().read, doc.support().write], [true, false]);
  assert.match(doc.support().why, /Word on your computer/);
  assert.equal((await session.open()).citations.length, 1);
  for (const work of [() => session.insert(["RB"]), () => session.refresh(), () => session.changeStyle("apa"), () => session.addList()]) {
    await assert.rejects(work(), /can't change citations safely/);
  }
  assert.deepEqual([word.log.writes, word.properties.size, word.xmlParts.length], [0, 0, 0]);
  start({ wordApi: 1.4 });
  assert.deepEqual([doc.support().read, doc.support().write], [false, false]);
  assert.match(doc.support().why, /too old/);
  start({ platform: "iOS" });
  assert.equal(doc.support().write, false);
});

test("Word doesn't take the first change: it stops there and says so", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "8"), " B", zotero("BBBB1111", PAPERS.RB, "9"), "."]);
  word.changeText = () => "";
  await assert.rejects(session.refresh(), /Word didn't take the change of a citation: it shows "" where Florilegium wrote "2"/);
  assert.equal(shown(word.fields[0]), "8");
});

test("text that lands outside its field is noticed at the first citation, and at the first words of the list", async () => {
  useStyle("test-notes");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "x"), " B", zotero("BBBB1111", PAPERS.RB, "y"), "."]);
  word.endsOutside = true;
  await assert.rejects(session.refresh(), /No other citation was changed/);
  assert.equal(shown(word.fields[0]), "x");

  start();
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "x"), "."]).paragraph([{ code: listCode(), text: "old" }], "Bibliography");
  word.endsOutside = true;
  await assert.rejects(session.refresh(), /didn't take the new reference list/);
  assert.equal(shown(word.fields[0]), "1");
  assert.ok(!word.text().includes("(2020)"), "the rest of the list isn't written");
});

test("a new document: the list first, then the first citation fills it, then more", async () => {
  useStyle("nature");
  word.paragraph("PFAS sorb onto carbon.").paragraph("References").paragraph("");
  word.cursor("References\r");
  await session.addList();
  assert.equal(shown(word.fields[0]), "{Bibliography}");
  word.cursor("carbon");
  const r = await session.insert(["RA", "RB"]);
  assert.deepEqual([r.odd.length, r.listsWritten, r.references], [0, 1, 2]);
  const list = word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
  assert.equal(shown(list).split("\r").filter(Boolean).length, 2);
  assert.match(shown(list), /2020/);
  word.cursor("PFAS");
  await session.insert(["RC"]);
  assert.equal(shown(list).split("\r").filter(Boolean).length, 3);
  assert.equal((await session.refresh()).listsWritten, 0, "nothing left to do");
});

test("a new citation Word doesn't store is taken out again", async () => {
  word.paragraph("Text.");
  word.cursor("Text");
  word.changeText = () => "garbage";
  await assert.rejects(session.insert(["RA"]), /taken out again\. .* right behind an equation: press the Right arrow once, type a space, then/);
  assert.equal(word.text(), "Text.\r");
  assert.deepEqual([word.fields.length, word.properties.size], [0, 0]);
});

test("a character Word changes on its way in: Zotero's note of the text follows it", async () => {
  useStyle("apa");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "x"), " B", zotero("BBBB1111", PAPERS.RB, "y"), "."]);
  word.changeText = (t) => t.replaceAll(" ", "\u00a0");
  const r = await session.refresh();
  assert.equal(r.odd.length, 0);
  for (const f of word.fields) assert.equal(data(f).properties.plainCitation, shown(f));
  assert.equal(shown(word.fields[0]), "(Adams,\u00a02020)");
  assert.equal((await session.refresh()).questions.length, 0);
});

test("typing while Refresh works: it stops without writing over it", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "8"), " B", zotero("BBBB1111", PAPERS.RB, "9"), "."]);
  let mine = null;
  word.beforeSync = () => {                                      // the person edits the first citation after the first write
    if (word.log.writes && !mine) mine = word.fields[0].code = zotero("CCCC1111", PAPERS.RC, "8").code;
  };
  await assert.rejects(session.refresh(), /changed while Florilegium was working/);
  assert.equal(word.fields[0].code, mine);
  assert.equal(word.text(), "A8 B2.\r");
});

test("typing in a later citation while a long Refresh runs isn't overwritten either", async () => {
  useStyle("nature");
  for (let i = 0; i < 60; i++) word.paragraph([`S${i}`, zotero("AAAA1111", PAPERS.RA, "8"), "."]);
  const types = (where) => () => {                     // about 40 are written, from the end; the person is at the start
    const f = word.fields[2];
    if (word.fields.filter((x) => shown(x) === "1").length < 30 || shown(f) !== "8") return;
    const { nodes } = f.story;
    const start = nodes.findIndex((n) => n.t === "sep" && n.f === f);
    const i = where === "in it" ? nodes.findIndex((n, k) => k > start && n.t === "ch") : nodes.findIndex((n) => n.t === "end" && n.f === f);
    nodes.splice(i, 0, { t: "ch", c: "!", fmt: {} });
  };
  word.beforeSync = types("in it");
  await assert.rejects(session.refresh(), /changed while Florilegium was working/);
  assert.equal(shown(word.fields[2]), "!8");
  // At its very end it is outside the range that was read, so it is found after the writing.
  start();
  useStyle("nature");
  for (let i = 0; i < 60; i++) word.paragraph([`S${i}`, zotero("AAAA1111", PAPERS.RA, "8"), "."]);
  word.beforeSync = types("at its end");
  const { odd } = await session.refresh();
  assert.deepEqual([odd.length, shown(word.fields[2])], [1, "1!"], "said, not hidden");
  word.beforeSync = null;
  assert.equal((await session.refresh()).questions.length, 1);
  assert.equal(shown(word.fields[59]), "1");
});

test("Track Changes is paused for the writing and comes back, also after a failure", async () => {
  useStyle("nature");
  word.tracking = "TrackAll";
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "8"), "."]);
  await session.refresh();
  assert.deepEqual([word.tracking, word.log.tracked, word.log.modes], ["TrackAll", 0, ["Off", "TrackAll"]]);
  word.changeText = () => "";
  word.cursor("A");
  await assert.rejects(session.insert(["RB"]));
  assert.equal(word.tracking, "TrackAll");
});

test("documents Florilegium must not write in", async () => {
  word.paragraph("Text.");
  word.cursor("Text");
  useStyle("nature");
  word.properties.set("ZOTERO_PREF_1", word.properties.get("ZOTERO_PREF_1").replace('value="Field"', 'value="Bookmark"'));
  await assert.rejects(session.insert(["RA"]), /as bookmarks/);
  word.properties.clear();
  word.properties.set("ZOTERO_PREF_1", '<data data-version="2"><style id="x"/></data>');
  await assert.rejects(session.refresh(), /old Zotero/);
  assert.equal(word.log.writes, 0);
});

test("footnote styles: cited from a footnote; not mixed with citations in the text", async () => {
  useStyle("test-notes");
  word.paragraph(["Text", { note: "A note: " }, "."]);
  word.cursor("Text");
  await assert.rejects(session.insert(["RA"]), /References > Insert Footnote/);
  await assert.rejects(session.addList(), /has no reference list/);
  const { story } = word.notes.Footnote[0];
  word.cursor("A note: ", story);
  await session.insert(["RA"]);
  assert.equal(look(word.fields[0]), "Adams, <i>Paper RA</i>.");
  assert.equal(data(word.fields[0]).properties.noteIndex, 1);
  assert.equal(settings().prefs.noteType, "1");
  await assert.rejects(session.changeStyle("nature"), /in footnotes. Florilegium can't move them yet/);

  start();
  word.paragraph("Text.");
  word.cursor("Text");
  await session.insert(["RA"]);
  await assert.rejects(session.changeStyle("test-notes"), /in the text. Florilegium can't move them yet/);
});

test("a citation that can't be read stops Refresh until the person says to go on", async () => {
  useStyle("nature");
  word.paragraph(["A", { code: ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationItems": ', text: "[4]" }, " B", zotero("BBBB1111", PAPERS.RB, "9"), "."]);
  const r = await session.refresh();
  assert.equal(r.stopped, true);
  assert.equal(word.log.writes, 0);
  assert.match(describe(r)[0].text, /^Nothing was changed: 1 citation can't be read/);
  const went = await session.refresh({ leaveBroken: true });
  assert.equal(word.text(), "A[4] B1.\r");
  assert.ok(describe(went).some((l) => /Left alone, can't be read: "\[4\]"/.test(l.text)));
});

test("other fields are left alone: EndNote, Zotero's leftovers, a table of contents", async () => {
  useStyle("nature");
  const others = [" ADDIN EN.CITE <EndNote></EndNote>", " ADDIN ZOTERO_TEMP ", " PAGEREF _Toc \\h "];
  word.paragraph(["A", ...others.map((code) => ({ code, text: "other" })), zotero("AAAA1111", PAPERS.RA, "8"), "."]);
  const r = await session.refresh();
  assert.equal(word.text(), "Aotherotherother1.\r");
  assert.deepEqual(word.fields.slice(0, 3).map((f) => f.code), others);
  assert.deepEqual(r.other, { endnote: 1, temp: 1 });
  assert.ok(describe(r).some((l) => /1 EndNote citation left alone/.test(l.text)));
});

test("Florilegium is asked for what it may know, also by Zotero's address, and retractions are told", async () => {
  useStyle("nature");
  word.paragraph(["A", zotero("EFGH2345", PAPERS.RA, "1"), zotero("QQQQ1111", PAPERS.RC, "2"), "."]);
  const r = await session.refresh();
  assert.deepEqual(asked, [["RZEFGH2345", "RZQQQQ1111"]]);
  assert.equal(data(word.fields[0]).citationItems[0].itemData.author[0].family, "Zhou");
  assert.deepEqual(r.retracted, []);
  word.cursor("A");
  assert.deepEqual((await session.insert(["RB"])).retracted, ["Paper RB"]);
  await assert.rejects(session.insert(["RNONE"]), /couldn't find/);
});

test("a style chosen before the first citation is kept for it", async () => {
  word.paragraph("Text.");
  assert.equal(await session.styleNow(), null);
  assert.deepEqual(describe(await session.changeStyle("apa")).map((l) => l.text), ["No citations in this document yet."]);
  word.cursor("Text");
  session.connect("https://127.0.0.1:23121");
  await session.insert(["RA"]);
  assert.equal(word.text(), "Text(Adams, 2020).\r");
});

test("citations without a style setting: Florilegium doesn't pick one for the whole document", async () => {
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "(Adams 2020)"), "."]);
  word.cursor("A");
  await assert.rejects(session.refresh(), /Choose one with Style on the Florilegium tab/);
  await assert.rejects(session.insert(["RB"]), /Choose one with Style on the Florilegium tab/);
  assert.equal(word.log.writes, 0);
  await session.changeStyle("nature");
  assert.equal(word.text(), "A1.\r");
});

test("showing a citation selects it in the text", async () => {
  word.paragraph(["A", zotero("AAAA1111", PAPERS.RA, "8"), "."]);
  const { citations } = await session.open();
  await doc.showCitation(citations[0]);
  const { story, a, b } = word.selection;
  assert.equal(story.text(story.at(a), story.at(b)), "8");
  await assert.rejects(doc.showCitation({ raw: "x", text: "8" }), /isn't there anymore/);
});

test("500 citations: numbered in order, a few round trips", async () => {
  useStyle("nature");
  const some = Array.from({ length: 120 }, (_, i) => paper("RP" + i, "Author" + i, 2000 + (i % 20)));
  for (let i = 0; i < 500; i++) {
    const p = some[(i * 7) % 120];
    word.paragraph([`Sentence ${i}`, { code: citationCode(newCitation([{ id: p.id, uris: [ITEM_URI + p.id], itemData: p }], "[?]")), text: "[?]" }, "."]);
  }
  word.paragraph([{ code: listCode(), text: "{Bibliography}" }], "Bibliography");
  session.connect(null);
  await assert.rejects(session.refresh());
  session.connect("x");
  const syncs = word.log.syncs;
  const r = await session.refresh();
  assert.deepEqual([r.total, r.references, r.written, r.odd.length], [500, 120, 500, 0]);
  assert.deepEqual([0, 1, 119, 120].map((i) => shown(word.fields[i])), ["1", "2", "120", "1"]);
  assert.equal(shown(word.fields[500]).split("\r").length, 120);
  assert.ok(word.log.syncs - syncs < 100, `${word.log.syncs - syncs} round trips`);
});

// ------------------------------------------------------------------ citations typed as text
Object.assign(PAPERS, Object.fromEntries([paper("RKMARKER00001", "Kim", 2020), paper("RKMARKER00002", "Lee", 2021)].map((p) => [p.id, p])));

test("text markers become citations at Refresh, numbered with the others; what isn't a marker stays", async () => {
  useStyle("nature");
  word.paragraph(["Old ", zotero("ABCD2345", PAPERS.RA, "1"), " and new [[flor: Kim 2020 #RKMARKER00001]]."]);
  word.paragraph("Both [[Flor: Lee 2021 #RKMARKER00002; whoever #RKMARKER00001]], f = {@a, @b}, x[[1]], [[note]].");
  word.paragraph(["End", { note: ["[[flor: Kim 2020 #RKMARKER00001]]"] }, "."]);
  const r = await session.refresh();
  assert.equal(word.text(), "Old 1 and new 2.\rBoth 2,3, f = {@a, @b}, x[[1]], [[note]].\rEnd.\r");
  assert.equal(shown(word.notes.Footnote[0].story.fields()[0]), "2");
  assert.deepEqual(r.markers, { done: 3, left: [], undone: [], inList: [] });
  assert.equal(describe(r)[0].text, "Turned 3 text markers into citations.");
  assert.deepEqual(data(word.body.fields()[1]).citationItems[0].uris, [ITEM_URI + "RKMARKER00001"]);
  const again = await session.refresh();
  assert.deepEqual([again.written, again.markers.done], [0, 0]);
});

test("a marker in a document without citations: Florilegium's own style is used", async () => {
  word.paragraph("Seen [[flor: see | Kim 2020 #RKMARKER00001, p. 12]].");
  await session.refresh();
  assert.equal(word.text(), "Seen see 1.\r");
  const [item] = data(word.fields[0]).citationItems;
  assert.deepEqual([item.prefix, item.locator, item.label], ["see", "12", "page"]);
  assert.equal(settings().style.id, "http://www.zotero.org/styles/nature");
  await session.changeStyle("apa");
  assert.equal(word.text(), "Seen (see Kim, 2020, p. 12).\r");
});

test("Word refuses to search for markers: the citations are refreshed all the same", async () => {
  useStyle("nature");
  word.paragraph(["Old", zotero("ABCD2345", PAPERS.RA, "9"), " and [[flor: Kim 2020 #RKMARKER00001]]."]);
  word.refuseSearch = true;
  const r = await session.refresh();
  assert.equal(word.text(), "Old1 and [[flor: Kim 2020 #RKMARKER00001]].\r");
  assert.match(describe(r)[0].text, /couldn't look for text markers.*InvalidArgument/);
});

test("markers that can't be converted stay as text, with the reason", async () => {
  const text = "A [[flor: Kim 2020]] B [[flor: Poe 1840 #RNOTINLIBRARY; Kim #RKMARKER00001]] C.";
  word.paragraph(text);
  const r = await session.refresh();
  assert.equal(word.text(), text + "\r");
  assert.deepEqual(r.markers.left.map((m) => m.why), ["a paper in it has no ID", "not in your library: RNOTINLIBRARY"]);
  assert.match(describe(r).map((l) => l.text).join("\n"), /Left as text, not in your library: RNOTINLIBRARY: \[\[flor: Poe/);
  start();
  session.connect(null);                               // Florilegium is closed
  word.paragraph("A [[flor: Kim 2020 #RKMARKER00001]].");
  assert.deepEqual((await session.refresh()).markers.left.map((m) => m.why), ["Florilegium isn't running"]);
  assert.equal(word.text(), "A [[flor: Kim 2020 #RKMARKER00001]].\r");
});

// The letters of `part`, which stands in `text`, deleted with Track Changes (`gone`), or typed with it on (`came`).
const track = (text, part, how) => {
  const { nodes } = word.body;
  const end = word.body.find(text) - (text.length - text.indexOf(part) - part.length);
  nodes.slice(end - part.length + 1, end + 1).forEach((n) => { n[how] = true; });
};

test("letters of a marker deleted with Track Changes: Word goes on, and the marker waits until they are accepted", async () => {
  useStyle("nature");
  const text = "A [[flor: Kim 2020 #RKMARKER00001]] B [[flor: Lee 2021 #RKMARKER00002]] C [[flor: #RKMARKER00001]] D [[flor: Lee #RKMARKER00002]].";
  word.paragraph(text);
  track("[[flor: Kim 2020 #RKMARKER00001]]", "im", "gone");
  track("[[flor: Lee 2021 #RKMARKER00002]]", "2021", "came");
  track("[[flor: #RKMARKER00001]]", "[[flor: #RKMARKER00001]]", "gone");
  const r = await session.refresh();
  assert.equal(word.hung, "");
  assert.equal(word.text(), "A [[flor: Kim 2020 #RKMARKER00001]] B 1 C [[flor: #RKMARKER00001]] D 1.\r");
  assert.deepEqual(r.markers.left.map((m) => m.why), Array(2).fill("it has tracked changes. Accept or reject them first, then update again"));
  word.body.nodes = word.body.nodes.filter((n) => !n.gone);       // accepted
  assert.deepEqual((await session.refresh()).markers, { done: 1, left: [], undone: [], inList: [] });
  assert.equal(word.text(), "A 1 B 2 C  D 2.\r");
});

test("what a marker reaches to: the first ]] behind it in its paragraph, and nothing with a citation in it", async () => {
  useStyle("nature");
  word.paragraph(["A [[flor: Kim #RKMARKER00001] and [[flor: Lee #RKMARKER00002]] B [[flor: Kim ", zotero("ABCD2345", PAPERS.RA, "1"), " #RKMARKER00001]] C [[flor: Kim #RKMARKER00001"]);
  word.paragraph("]] D [[FLOR: Lee #RKMARKER00002]]");
  const r = await session.refresh();
  assert.equal(word.hung, "");
  assert.equal(word.text(), "A [[flor: Kim #RKMARKER00001] and 1 B [[flor: Kim 2 #RKMARKER00001]] C [[flor: Kim #RKMARKER00001\r]] D 1\r");
  assert.deepEqual([r.markers.done, r.markers.left.map((m) => m.why)], [2, ["its ]] is missing", "its ]] is missing", "there is a citation, a link, another field, a note or a picture in it. Move that out of the brackets"]]);
});

test("a link or a cross-reference in a marker, or near one: Word isn't asked about tracked changes there, and the field stays", async () => {
  useStyle("nature");
  const field = (n) => ({ code: ` REF _Ref${n} \\h `, text: `Figure ${n}` });
  word.paragraph(["A [[flor: Kim #RKMARKER00001, see ", field(1), "]] B."]);
  word.paragraph(["C [[flor: Lee #RKMARKER00002] as ", field(2), " shows."]);
  word.paragraph(["D [[flor: Lee #RKMARKER00002]] in ", field(3), "."]);
  const r = await session.refresh();
  assert.equal(word.hung, "");
  assert.equal(word.text(), "A [[flor: Kim #RKMARKER00001, see Figure 1]] B.\rC [[flor: Lee #RKMARKER00002] as Figure 2 shows.\rD 1 in Figure 3.\r");
  assert.deepEqual([r.markers.done, r.markers.left.map((m) => m.why)], [1, ["its ]] is missing", "there is a citation, a link, another field, a note or a picture in it. Move that out of the brackets"]]);
});

test("a marker stays when Word doesn't take its citation", async () => {
  word.paragraph("A [[flor: Kim 2020 #RKMARKER00001]].");
  word.changeText = () => "other";
  const r = await session.refresh();
  assert.match(r.markers.left[0].why, /Word can't put a citation there/);
  assert.deepEqual([r.markers.done, word.text(), word.fields.length], [0, "A [[flor: Kim 2020 #RKMARKER00001]].\r", 0]);
});

test("a style with footnotes: a marker in the text stays, one in a footnote is converted", async () => {
  useStyle("test-notes");
  word.paragraph(["A [[flor: Kim 2020 #RKMARKER00001]]", { note: ["[[flor: Lee 2021 #RKMARKER00002]]"] }, "."]);
  const r = await session.refresh();
  assert.deepEqual([r.markers.done, r.markers.left.map((m) => m.why)], [1, ["this style puts citations in footnotes"]]);
});

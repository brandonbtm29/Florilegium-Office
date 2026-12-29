// Zotero's format (word/zotero.js) and formatted text (word/richtext.js). The fixtures zotero-word-*.xml are parts of a .docx
// written by Florilegium's own script for this format (Python), with made-up references.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as z from "../word/zotero.js";
import { htmlRuns, mergeRuns, plainText, rtfRuns, runsRtf, sameText } from "../word/richtext.js";
import { FakeWord, loadDocumentXml, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const custom = [...read("./fixtures/zotero-word-custom.xml").matchAll(/name="([^"]+)"><vt:lpwstr>([^<]*)</g)]
  .map((m) => ({ key: m[1], value: z.unescapeXml(m[2]) }));
const python = loadDocumentXml(new FakeWord(), read("./fixtures/zotero-word-document.xml")).fields;

test("field codes: Zotero's, with or without the leading space, Mendeley's and EndNote's", () => {
  assert.equal(z.fieldKind(' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"x"} '), "citation");
  assert.equal(z.fieldKind('ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"x"}'), "citation");
  assert.equal(z.fieldKind("ADDIN CSL_CITATION {}"), "citation");
  assert.equal(z.fieldKind(' ADDIN ZOTERO_BIBL {"uncited":[]} CSL_BIBLIOGRAPHY '), "bibliography");
  assert.equal(z.fieldKind("ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY "), "bibliography");
  assert.equal(z.fieldKind(" ADDIN ZOTERO_TEMP "), "temp");
  assert.equal(z.fieldKind(" ADDIN EN.CITE <EndNote><Cite/></EndNote>"), "endnote");
  assert.equal(z.fieldKind(" ADDIN EN.CITE.DATA "), null);
  for (const other of [" PAGEREF _Toc1 \\h ", ' HYPERLINK "https://x.org/CSL_CITATION" ', " ADDIN OTHER {CSL_CITATION} ", "", undefined]) {
    assert.equal(z.fieldKind(other), null, String(other));
  }
});

test("a citation comes back the way it was written: one space at both ends, Zotero's keys in Zotero's order", () => {
  const data = z.newCitation([{ id: "R1", uris: [z.ITEM_URI + "R1"], itemData: { id: "R1", type: "book", title: 'Braces } { and "quotes" \\ ü' } }]);
  data.citationItems[0].locator = "3";
  data.citationItems[0].label = "page";
  data.properties.mine = "dropped";
  const code = z.citationCode(data);
  assert.match(code, /^ ADDIN ZOTERO_ITEM CSL_CITATION \{"citationID":"[A-Za-z0-9]{8}","properties":\{"formattedCitation":"\[\?\]","plainCitation":"\[\?\]","noteIndex":0\},"citationItems":\[\{"id":"R1","uris":/);
  assert.ok(code.endsWith(`"schema":"${z.SCHEMA}"} `));
  assert.ok(!code.includes("mine"));
  const back = z.parseCitation(code).data;
  assert.equal(z.citationCode(back), code);
  assert.equal(back.citationItems[0].itemData.title, 'Braces } { and "quotes" \\ ü');
});

test("codes of the Python writer: read, and written again byte for byte", () => {
  assert.equal(python.length, 4);
  for (const f of python.slice(0, 3)) {
    const { data } = z.parseCitation(f.code);
    assert.equal(z.citationCode(data), f.code);
    assert.equal(data.properties.plainCitation, shown(f));
    assert.ok(data.citationItems.every((it) => it.itemData && it.uris.length));
  }
  assert.equal(z.listCode(z.parseList(python[3].code).data), python[3].code);
  assert.equal(z.listCode(), python[3].code);
});

test("damaged and old citations", () => {
  assert.match(z.parseCitation(" ADDIN ZOTERO_ITEM CSL_CITATION {\"citationID\": ").problem, /can't be read/);
  assert.match(z.parseCitation(' ADDIN ZOTERO_ITEM CSL_CITATION {"CITATIONID":"X","CITATIONITEMS":[{}]} ').problem, /All Caps/);
  assert.match(z.parseCitation(" ADDIN ZOTERO_ITEM CSL_CITATION {} ").problem, /no reference/);
  const old = z.parseCitation('ADDIN CSL_CITATION {"citationItems":[{"id":1,"uri":"http://zotero.org/users/1/items/AAAABBBB","suppressAuthor":true}]}').data;
  assert.deepEqual(old.citationItems[0], { id: 1, uris: ["http://zotero.org/users/1/items/AAAABBBB"], "suppress-author": true });
  assert.deepEqual(old.properties, {});
});

test("document settings: the Python writer's come back the same, in the same 255-character pieces", () => {
  const p = z.parsePrefs(custom);
  assert.equal(p.style.id, "http://www.zotero.org/styles/apa");
  assert.deepEqual([p.style.locale, p.style.hasBibliography, p.style.bibliographyStyleHasBeenSet], ["en-US", true, false]);
  assert.deepEqual(p.prefs, { fieldType: "Field", automaticJournalAbbreviations: true });
  assert.deepEqual(z.prefsProperties(p), custom);
  assert.equal(custom[0].value.length, 255);
});

test("document settings: kept through a change of style, whatever else Zotero put there", () => {
  const value = '<data data-version="3" zotero-version="9.0.6"><session id="a&quot;b"/><style id="http://www.zotero.org/styles/ieee" ' +
    'hasBibliography="1" bibliographyStyleHasBeenSet="1"/><prefs><pref name="fieldType" value="Field"/><pref name="delayCitationUpdates" ' +
    'value="true"/><pref name="noteType" value="1"/><pref name="new &amp; unknown" value="7"/></prefs></data>';
  const pieces = [{ key: "ZOTERO_PREF_2", value: value.slice(255) }, { key: "Zotero_Pref_1", value: value.slice(0, 255) }, { key: "Client", value: "x" }];
  const p = z.parsePrefs(pieces);
  assert.equal(p.sessionID, 'a"b');
  p.style.id = "http://www.zotero.org/styles/apa";
  assert.equal(z.prefsXml(p), value.replace("styles/ieee", "styles/apa"));
  for (let n = 1; n < 12; n++) p.prefs["pref" + n] = "x".repeat(100);
  const many = z.prefsProperties(p);
  assert.ok(many.length > 6 && many.every((x) => x.value.length <= 255));
  assert.deepEqual(z.parsePrefs(many.slice().reverse()), p);         // ten or more pieces join in number order
});

test("document settings Florilegium must not touch", () => {
  const only = (value) => z.parsePrefs([{ key: "ZOTERO_PREF_1", value }]);
  assert.equal(z.parsePrefs([]), null);
  assert.equal(only('<data data-version="2"><style id="x"/></data>').problem, "older");
  assert.equal(only('<data data-version="5"><style id="x"/></data>').problem, "newer");
  assert.equal(only("0:http://x:False").problem, "unreadable");
  assert.equal(only('{"style":{"styleID":"s","locale":"de-DE","hasBibliography":true},"prefs":{"fieldType":"Field"},"sessionID":"q","dataVersion":4}').style.locale, "de-DE");
});

test("what a document carries of a reference: no abstract, no private notes", () => {
  const item = { id: "R1", type: "book", title: "T", abstract: "long", note: "my own remark\nPMID: 123", "citation-key": "k" };
  assert.deepEqual(z.itemForDocument(item), { id: "R1", type: "book", title: "T", note: "PMID: 123" });
  assert.deepEqual(z.itemForDocument({ id: "R1", note: "check this" }), { id: "R1" });
  // Zotero renames it in the document; with the old name here, the details looked newer at every Refresh.
  assert.deepEqual(z.itemForDocument({ id: "R1", shortTitle: "T" }), { id: "R1", "title-short": "T" });
});

test("the same reference under Florilegium's and Zotero's addresses", () => {
  const web = "http://zotero.org/users/123/items/ABCD2345";
  assert.equal(z.florilegiumId([web]), "RZABCD2345");
  assert.equal(z.florilegiumId([web, z.ITEM_URI + "R9"]), "R9");
  assert.equal(z.florilegiumId(["http://www.mendeley.com/documents/?uuid=1"]), null);
  assert.equal(z.florilegiumId(["http://zotero.org/users/local/AbCdEf/items/ABCD2345"]), "RZABCD2345");
  const shared = (a, b) => z.namesOf(a).some((n) => z.namesOf(b).includes(n));
  assert.ok(shared({ uris: [web] }, { uris: [z.ITEM_URI + "RZABCD2345"] }));
  assert.ok(!shared({ uris: [web] }, { uris: ["http://zotero.org/users/123/items/ABCD2346"] }));
  assert.ok(shared({ itemData: { DOI: "10.1/A" } }, { itemData: { DOI: "https://doi.org/10.1/a" } }));
  assert.ok(!shared({ id: 1, itemData: {} }, { id: 2, itemData: {} }));
});

test("the same work in two libraries", () => {
  const a = { type: "article-journal", title: "A <i>made-up</i> title: part 1", author: [{ family: "Kim" }], issued: { "date-parts": [["2020"]] } };
  const same = { ...a, title: "A made-up title - Part 1", DOI: "10.1/x", issued: { "date-parts": [[2020, 3]] } };
  assert.ok(z.sameWork(a, same));
  assert.ok(!z.sameWork(a, { ...same, issued: undefined }));
  assert.ok(!z.sameWork({ ...a, DOI: "10.1/y" }, same));                // two DOIs decide by themselves
  assert.ok(!z.sameWork({ ...a, title: "" }, { ...same, title: "" }));
  assert.ok(!z.sameWork({ ...a, type: "book" }, same));
});

test("Florilegium's own part survives XML", () => {
  const extras = { style: { address: "x", xml: '<style a="1">&amp; <b/></style>' }, locale: null };
  assert.deepEqual(z.parseExtras(z.extrasXml(extras)), extras);
  assert.deepEqual(z.parseExtras('<?xml version="1.0"?>' + z.extrasXml(extras)), extras);
  assert.deepEqual(z.parseExtras("<other/>"), {});
  assert.equal(z.styleName("http://www.zotero.org/styles/apa"), "apa");
  assert.equal(z.styleName("https://example.org/my-style"), null);
});

test("citeproc's HTML as runs", () => {
  const runs = htmlRuns('  <div class="csl-entry">\n    <div class="csl-left-margin">[1]</div><div class="csl-right-inline">Kim &#38; Lee, ' +
    '<i>Water <span style="font-style:normal;">Res.</span> A</i> <b>3</b>, H<sub>2</sub>O.</div>\n  </div>\n');
  assert.equal(plainText(runs), "[1]\tKim & Lee, Water Res. A 3, H2O.");
  assert.deepEqual(runs.filter((r) => r.i).map((r) => r.text), ["Water ", " A"]);
  assert.deepEqual(runs.filter((r) => r.b || r.sub).map((r) => r.text), ["3", "2"]);
  assert.deepEqual(htmlRuns("<sup>1,2</sup>"), mergeRuns([{ text: "1,2", sup: true }]));
  assert.deepEqual(htmlRuns(""), []);
});

test("RTF: what Zotero stores for a citation, both ways", () => {
  const runs = mergeRuns([{ text: "See " }, { text: "Kim", i: true }, { text: " {a} \\ “ü”–" }, { text: "2", sup: true }, { text: "x", b: true, i: true }]);
  assert.deepEqual(rtfRuns(runsRtf(runs)), runs);
  assert.equal(runsRtf(htmlRuns("<sup>1</sup>")), "\\super 1\\nosupersub{}");
  assert.equal(plainText(rtfRuns("{\\rtf {\\fonttbl{\\f0 Times;}}\\uc0\\u8220{}A\\u8221{} \\uldash [1]\\tab B}")), "“A” [1]\tB");
  assert.equal(plainText(rtfRuns("\\u8211 -x \\'e9")), "–x é");
  assert.deepEqual(rtfRuns("(Kim, 2020)"), mergeRuns([{ text: "(Kim, 2020)" }]));
});

test("line breaks: the same text however Word gives them back", () => {
  assert.ok(sameText("a\nb", "a\rb\r"));
  assert.ok(!sameText("a\nb", "a b"));
});

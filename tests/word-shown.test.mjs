// "(Kim et al.)" without the year, and "Kim et al. (2020)" in a sentence.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { cutYears, inSentence, leaveOutYear, leavesOutYear, yearless } from "../word/shown.js";
import { plainText } from "../word/richtext.js";
import { makeDocumentFormatter } from "../word/cite.js";

const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
const styled = (id) => makeDocumentFormatter({ id, xml: read(`fixtures/${id}.csl`) }, { locales: { "en-US": read("../vendor/locales-en-US.xml") } });
const [apa, nature, acs] = ["apa", "nature", "american-chemical-society"].map(styled);
const paper = (names, year, more = {}) => ({ type: "article-journal", title: `Paper ${year}`, author: names.map((family) => ({ family, given: "Q." })),
  "container-title": "Journal", issued: { "date-parts": [[year, 5]] }, ...more });
const data = { a: paper(["Kim", "Lee", "Ng"], 2020), b: paper(["Kim", "Lee", "Ng"], 2020, { title: "Another" }), c: paper(["Olsen"], 2018),
  d: paper(["Ng", "Wu"], 2017, { "original-date": { "date-parts": [[1950]] } }), e: paper([], 2015, { title: "Water <i>rules</i>" }),
  f: paper(["Berg"], 2001, { author: [{ family: "Berg", "non-dropping-particle": "van den" }] }) };
const NO = { "author-only": false };
const one = (...citationItems) => ({ noteIndex: 0, citationItems });
const texts = (citations, formatter, uncited = []) => Object.fromEntries([...yearless(citations, data, uncited, formatter)]
  .map(([i, runs]) => [i, plainText(runs)]));

test("without the year", () => {
  assert.deepEqual(texts([one({ id: "c" }), one({ id: "a", ...NO }), one({ id: "b" }), one({ id: "d", ...NO }),
    one({ id: "a", ...NO, locator: "12", label: "page", prefix: "see ", suffix: " for more" }), one({ id: "c" }, { id: "d", ...NO }),
    one({ id: "c", ...NO }, { id: "a", ...NO }), one({ id: "b" }, { id: "c", ...NO }), one({ id: "e", ...NO })], apa), {
    1: "(Kim et al.)", 3: "(Ng & Wu)", 4: "(see Kim et al., p. 12 for more)", 5: "(Ng & Wu; Olsen, 2018)", 6: "(Kim et al.; Olsen)",
    7: "(Kim et al., 2020a; Olsen)", 8: "(\u201cWater Rules\u201d)" });
});

test("the letters behind the other years stay what they are", () => {
  // "a" is cited without its year only, and still makes "b" the second paper of 2020
  const all = [one({ id: "a", ...NO }), one({ id: "b" }), one({ id: "b" }, { id: "c", ...NO })];
  const plain = apa.format(all.map((c) => ({ ...c, citationItems: c.citationItems.map(({ id }) => ({ id })) })), data).citations;
  assert.match(plain[1], /Kim et al\., 2020[ab]\)/);
  assert.equal(texts(all, apa)[2].replace("; Olsen)", ")"), plain[1]);
});

test("a style with numbers has no year to leave out", () => {
  for (const f of [nature, acs]) assert.deepEqual(texts([one({ id: "a", ...NO }), one({ id: "c" })], f), {});
  assert.equal(yearless([one({ id: "a" })], data, [], { format() { throw new Error("not needed"); } }).size, 0);
});

test("a style that names all authors only the first time", () => {
  const xml = `<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0"><info><title>T</title><id>t</id><updated>
    2020-01-01T00:00:00+00:00</updated></info><citation et-al-min="4" et-al-use-first="1" et-al-subsequent-min="3" et-al-subsequent-use-first="1">
    <layout prefix="(" suffix=")" delimiter="; "><names variable="author"><name form="short" and="text"/></names><date variable="issued"
    prefix=" "><date-part name="year"/></date></layout></citation></style>`;
  const f = makeDocumentFormatter({ id: "t", xml }, { locales: { "en-US": read("../vendor/locales-en-US.xml") } });
  assert.deepEqual(texts([one({ id: "a", ...NO }), one({ id: "c" }), one({ id: "c", ...NO }), one({ id: "a", ...NO }), one({ id: "b" }),
    one({ id: "b", ...NO })], f), { 0: "(Kim, Lee, and Ng)", 2: "(Olsen)", 3: "(Kim et al.)", 5: "(Kim et al.)" });
  assert.equal(yearless([one({ id: "a", ...NO })], data, [], { ...f, notes: true }).size, 0);
});

test("the year is cut out with what tied it to the rest", () => {
  const cut = (t) => { const r = cutYears([{ text: t }]); return r && plainText(r); };
  assert.equal(cut("Kim (9999)"), "Kim");
  assert.equal(cut("(Kim [9999a], 3)"), "(Kim, 3)");
  assert.equal(cut("(9999, Kim)"), "(Kim)");
  assert.equal(cut("(Kim 9999: 12; Lee 9999)"), "(Kim: 12; Lee)");
  assert.equal(cut("(9999)"), null);
  assert.equal(cut("(Kim 2020)"), null);
  assert.deepEqual(cutYears([{ text: "(" }, { text: "Kim", i: true }, { text: ", " }, { text: "9999", b: true }, { text: ")" }]).map((r) => [r.text, Boolean(r.i)]),
    [["(", false], ["Kim", true], [")", false]]);
});

test("the mark on a citation", () => {
  const cited = () => ({ properties: { custom: "(Kim)" }, citationItems: [{ id: 1 }, { id: 2, "author-only": true }] });
  const d = leaveOutYear(cited(), true, [0]);
  assert.ok(leavesOutYear(d));
  assert.deepEqual(d, { properties: { custom: "(Kim)" }, citationItems: [{ id: 1, "author-only": false }, { id: 2, "author-only": true }] });
  leaveOutYear(d, false);
  assert.deepEqual(d, { properties: {}, citationItems: [{ id: 1 }, { id: 2, "author-only": true }] });
});

test("in a sentence", () => {
  const said = (ids, formatter, more = {}) => inSentence(ids, { data, formatter, ...more }).map((p) => p.text ?? `<${p.id}>`).join("");
  assert.equal(said(["a"], apa), "Kim et al. <a>");
  assert.equal(said(["d"], apa), "Ng and Wu <d>");
  assert.equal(said(["d"], apa, { and: "und" }), "Ng und Wu <d>");
  assert.equal(said(["a", "c"], apa), "Kim et al. <a> and Olsen <c>");
  assert.equal(said(["a", "c", "f"], apa), "Kim et al. <a>, Olsen <c>, and van den Berg <f>");
  assert.equal(said(["e"], apa), "Water Rules <e>");
  assert.equal(said(["a", "d", "f"], nature), "Kim et al.<a>, Ng and Wu<d>, and van den Berg<f>");       // Kim et al.¹
  assert.equal(said(["e"], nature), "Water rules<e>");
  // a second Kim in the document, whom APA tells apart by the initials
  const two = { ...data, g: { ...paper(["Olsen"], 2003), author: [{ family: "Olsen", given: "Zoe" }] } };
  assert.equal(inSentence(["c"], { data: two, formatter: apa, citations: [one({ id: "g" })] })[0].text, "Q. Olsen ");
});

test("where a sentence can't have it", () => {
  assert.throws(() => inSentence(["a"], { data, formatter: { notes: true } }), /footnotes/);
  const nothing = { format: (all) => ({ citations: all.map((c) => (c.citationItems[0]["author-only"] ? "Kim" : "[NO_PRINTED_FORM]")) }) };
  assert.throws(() => inSentence(["a"], { data, formatter: nothing }), /nothing but the author/);
});

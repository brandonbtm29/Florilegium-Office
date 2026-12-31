// What a Refresh would write (word/plan.js) and how whole documents are formatted (word/cite.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import CSL from "../vendor/citeproc.js";
import { ITEM_URI, citationCode, listCode, newCitation, parseCitation } from "../word/zotero.js";
import { htmlRuns, plainText, rtfRuns } from "../word/richtext.js";
import { layout, makeDocumentFormatter } from "../word/cite.js";
import { applyEdit, citationOf, editModel, idsToFetch, nameOfCitation, planRefresh, saysTheSame } from "../word/plan.js";
import { FakeWord, loadDocumentXml, shown } from "./word-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const style = (name) => makeDocumentFormatter({ id: `http://www.zotero.org/styles/${name}`, xml: read(`./fixtures/${name}.csl`) }, { locales });
const apa = style("apa");
const nature = style("nature");

const paper = (id, family, year, more = {}) => ({ id, type: "article-journal", title: `Paper ${id}`, author: [{ family, given: "A." }],
  "container-title": "Test Journal", volume: "1", issued: { "date-parts": [[year]] }, ...more });
const A = paper("RA", "Adams", 2020);
const B = paper("RB", "Brown", 2019);
const C = paper("RC", "Clark", 2021);
const flor = (item, more = {}) => ({ id: item.id, uris: [ITEM_URI + item.id], itemData: item, ...more });
const zot = (key, item, more = {}) => ({ id: 17, uris: [`http://zotero.org/users/5/items/${key}`], itemData: { ...item, id: 17 }, ...more });
let n = 0;
function cited(items, text = "[?]", props = {}, noteIndex = 0) {
  const data = newCitation(items);
  Object.assign(data, { citationID: "cite" + (n += 1) });
  data.citationItems = items;
  Object.assign(data.properties, { formattedCitation: text, plainCitation: text, noteIndex }, props);
  return { raw: citationCode(data), text, noteIndex };
}
const list = (text = "", data = undefined) => ({ raw: listCode(data), text, noteIndex: 0 });
const texts = (plan) => plan.citations.map((w) => [w.index, w.text]);
// The document after a plan was written.
const after = (cs, plan) => cs.map((c, i) => { const w = plan.citations.find((x) => x.index === i); return w ? { ...c, raw: w.code || c.raw, text: w.runs ? w.text : c.text } : c; });

test("numbers follow the first use in the document; a second plan has nothing left to write", () => {
  const cs = [cited([flor(B)]), cited([flor(A), flor(B)]), cited([flor(C)]), cited([flor(A)])];
  const plan = planRefresh({ citations: cs, lists: [list("{Bibliography}")], formatter: nature });
  assert.deepEqual(texts(plan), [[0, "1"], [1, "1,2"], [2, "3"], [3, "2"]]);
  assert.ok(plan.citations.every((w) => w.runs.length === 1 && w.runs[0].sup));
  assert.equal(plan.references, 3);
  assert.deepEqual(plan.lists[0].text.split("\n").map((l) => l.slice(0, 8)), ["1.\tBrown", "2.\tAdams", "3.\tClark"]);
  assert.ok(plan.lists[0].runs.some((r) => r.i && r.text === "Test Journal") && plan.lists[0].runs.some((r) => r.b && r.text === "1"));
  for (const w of plan.citations) {
    const { properties } = parseCitation(w.code).data;
    assert.deepEqual([properties.plainCitation, properties.formattedCitation], [undefined, `\\super ${w.text.replace(/\d/g, "#")}\\nosupersub{}`]);     // noted.js
  }
  const again = planRefresh({ citations: after(cs, plan), lists: [list(plan.lists[0].text.replaceAll("\n", "\r"))], formatter: nature });
  assert.deepEqual([again.citations, again.lists, again.questions, again.kept], [[], [], [], []]);
});

// APA, but its reference list stands in the order of the text, with authors, journal and year only: nothing for a web page that has none of them.
const bare = makeDocumentFormatter({ id: "http://www.zotero.org/styles/bare", xml: read("./fixtures/apa.csl").replace(/<bibliography[\s\S]*<\/bibliography>/,
  '<bibliography subsequent-author-substitute="———"><layout><group delimiter=", "><names variable="author"/>' +
  '<text variable="container-title"/><date variable="issued"><date-part name="year"/></date></group></layout></bibliography>') }, { locales });

test("a paper for which the style prints nothing in the list isn't there, and all others keep their own entry", () => {
  const [page, site] = [{ id: "RP", type: "webpage", DOI: "10.1000/xyz" }, { id: "RS", type: "webpage", URL: "https://example.org/a" }];
  const cs = [page, A, { ...A, id: "RD", issued: { "date-parts": [[2022]] } }, B, site, C].map((item) => cited([flor(item)]));
  const plan = planRefresh({ citations: cs, lists: [list("{Bibliography}")], formatter: bare });
  assert.deepEqual(plan.lists[0].text.split("\n"), ["A. Adams, Test Journal, 2020", "———, Test Journal, 2022", "A. Brown, Test Journal, 2019", "A. Clark, Test Journal, 2021"]);
  assert.deepEqual(plan.entries.filter((e) => e.paper).map((e) => e.text), plan.lists[0].text.split("\n"));
  assert.deepEqual([plan.unlisted.sort(), plan.listProblems], [["https://doi.org/10.1000/xyz", "https://example.org/a"], []]);
  const again = planRefresh({ citations: after(cs, plan), lists: [list(plan.lists[0].text.replaceAll("\n", "\r"))], formatter: bare, byHand: "tell" });
  assert.deepEqual([again.citations, again.lists, again.typedOver], [[], [], []]);
  const none = planRefresh({ citations: cs.slice(0, 1), lists: [list("{Bibliography}")], formatter: bare });
  assert.deepEqual([none.lists, none.listProblems.length, none.unlisted], [[], 1, ["https://doi.org/10.1000/xyz"]]);
});

test("what APA cites in the text only isn't taken for a paper without authors and title, and a number with nothing behind it is", () => {
  const letter = { id: "RL", type: "personal_communication", author: [{ family: "Moss", given: "E." }], issued: { "date-parts": [[2021]] } };
  const page = { id: "RP", type: "webpage", DOI: "10.1000/xyz" };
  const inApa = planRefresh({ citations: [letter, A].map((item) => cited([flor(item)])), lists: [list("{Bibliography}")], formatter: apa });
  assert.deepEqual([inApa.unlisted, inApa.listProblems, inApa.lists[0].text], [[], [], "Adams, A. (2020). Paper RA. Test Journal, 1."]);
  const numbers = makeDocumentFormatter({ id: "http://www.zotero.org/styles/bare2", xml: read("./fixtures/nature.csl").replace(/<macro name="access">[\s\S]*?<\/macro>/, '<macro name="access"><text value=""/></macro>') }, { locales });
  const plan = planRefresh({ citations: [A, page, B].map((item) => cited([flor(item)])), lists: [list("{Bibliography}")], formatter: numbers });
  assert.deepEqual([plan.unlisted, plan.lists[0].text.split("\n").map((l) => l.split("\t")[0])], [["https://doi.org/10.1000/xyz"], ["1.", "2.", "3."]]);
});

test("a document written by the Python script needs nothing: same texts, same reference list", () => {
  const fields = loadDocumentXml(new FakeWord(), read("./fixtures/zotero-word-document.xml")).fields.map((f) => ({ raw: f.code, text: shown(f), noteIndex: 0 }));
  const plan = planRefresh({ citations: fields.slice(0, 3), lists: fields.slice(3), formatter: apa });
  assert.deepEqual([plan.citations, plan.lists, plan.broken, plan.listProblems], [[], [], [], []]);
  assert.equal(plan.references, 3);
});

test("citeproc's RTF, which Zotero stores, reads as the same format as its HTML, which Florilegium uses", () => {
  const items = { a: { ...A, id: "a", title: "<i>In situ</i> “tests” of H<sub>2</sub>O – {x}" }, b: { ...B, id: "b" } };
  for (const name of ["apa", "nature", "american-chemical-society"]) {
    const engine = new CSL.Engine({ retrieveLocale: () => locales["en-US"], retrieveItem: (id) => items[id] }, read(`./fixtures/${name}.csl`));
    engine.updateItems(["a", "b"]);
    const both = ["rtf", "html"].map((mode) => {
      engine.setOutputFormat(mode);
      return [engine.makeCitationCluster([{ id: "a", prefix: "see " }, { id: "b" }]), engine.makeBibliography()[1][0]];
    });
    assert.deepEqual(both[0].map(rtfRuns), both[1].map(htmlRuns), name);
  }
});

test("author-year styles: two papers of one year get their letters", () => {
  const cs = [cited([flor(A)]), cited([flor(paper("RD", "Adams", 2020, { title: "Zeta" }))])];
  const plan = planRefresh({ citations: cs, formatter: apa });
  assert.deepEqual(texts(plan), [[0, "(Adams, 2020a)"], [1, "(Adams, 2020b)"]]);
});

test("a citation changed by hand is asked about, never overwritten, and still counts for the numbers", () => {
  const cs = [cited([flor(A)], "1"), cited([flor(B)], "2"), cited([flor(C)], "3")];
  cs[1].text = "2, see also the appendix";
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(plan.questions.map((q) => [q.index, q.now, q.would]), [[1, "2, see also the appendix", "2"]]);
  assert.ok(!plan.citations.some((w) => w.index === 1));
  const { name } = plan.questions[0];
  assert.equal(name, nameOfCitation(cs[1]));

  const keep = planRefresh({ citations: cs, formatter: nature, answers: new Map([[name, "keep"]]) });
  const kept = keep.citations.find((w) => w.index === 1);
  assert.equal(kept.runs, undefined);                          // its text is not written
  const data = parseCitation(kept.code).data;
  assert.equal(data.properties.dontUpdate, true);
  assert.equal(data.properties.plainCitation, "2, see also the appendix");
  const next = planRefresh({ citations: after(cs, keep), formatter: nature });
  assert.deepEqual([next.questions.length, next.kept.length, next.citations.length], [0, 1, 0]);

  const replace = planRefresh({ citations: cs, formatter: nature, answers: new Map([[name, "replace"]]) });
  assert.equal(replace.citations.find((w) => w.index === 1).text, "2");
  assert.equal(replace.questions.length, 0);
});

test("Zotero's own ways to keep a text: dontUpdate and custom", () => {
  const cs = [cited([flor(A)], "my words", { dontUpdate: true }), cited([flor(B)], "custom text", { custom: "custom text" }), cited([flor(A), flor(B)])];
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(texts(plan), [[2, "1,2"]]);
  assert.deepEqual(plan.kept.map((k) => [k.index, k.why]), [[0, "kept"], [1, "custom"]]);
});

test("a citation whose text is kept still gets newer details: Zotero uses those of a paper's first citation", () => {
  const cs = [cited([flor(A)], "my words", { dontUpdate: true }), cited([flor(A)], "(Adams, 2020)"), cited([flor(A)], "custom", { custom: "custom" })];
  const library = { RA: { ...A, title: "Newer" } };
  const plan = planRefresh({ citations: cs, lists: [list("old")], formatter: apa, library });
  assert.deepEqual(plan.citations.map((w) => [w.index, w.runs, w.text]), [[0, undefined, "my words"], [1, undefined, "(Adams, 2020)"], [2, undefined, "custom"]]);
  const now = plan.citations.map((w) => parseCitation(w.code).data);
  assert.deepEqual(now.map((d) => d.citationItems[0].itemData.title), ["Newer", "Newer", "Newer"]);
  assert.deepEqual([now[0].properties, now[2].properties], [cs[0], cs[2]].map((c) => parseCitation(c.raw).data.properties));
  const closed = planRefresh({ citations: after(cs, plan), lists: [list(plan.lists[0].text)], formatter: apa });
  assert.deepEqual([closed.citations, closed.lists], [[], []], "Florilegium closed: the list keeps the newer title");
});

test("a citation Zotero put off updating (dashed underline) is written again, so the underline goes", () => {
  const plan = planRefresh({ citations: [cited([flor(A)], "1", { formattedCitation: "\\uldash 1" })], formatter: nature });
  assert.deepEqual([texts(plan), plan.citations[0].before[0].u], [[[0, "1"]], true]);
});

test("a hand edit that happens to be right needs no question", () => {
  const c = cited([flor(A)], "7");
  c.text = "1";
  const plan = planRefresh({ citations: [c], formatter: nature });
  assert.equal(plan.questions.length, 0);
  const { properties } = parseCitation(plan.citations[0].code).data;
  assert.deepEqual([properties.plainCitation, properties.formattedCitation], [undefined, "\\super #\\nosupersub{}"]);
});

test("one paper cited by Zotero and by Florilegium is one reference, and both get both addresses", () => {
  const mine = { ...A, id: "RZABCD2345" };
  const cs = [cited([zot("ABCD2345", A)]), cited([flor(mine)]), cited([zot("ZZZZ2222", B)])];
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(texts(plan), [[0, "1"], [1, "1"], [2, "2"]]);
  const uris = plan.citations.slice(0, 2).map((w) => parseCitation(w.code).data.citationItems[0].uris);
  assert.deepEqual(uris[0], ["http://zotero.org/users/5/items/ABCD2345", "urn:florilegium:item:RZABCD2345"]);
  assert.deepEqual(uris[1], ["urn:florilegium:item:RZABCD2345", "http://zotero.org/users/5/items/ABCD2345"]);
  assert.equal(parseCitation(plan.citations[0].code).data.citationItems[0].id, 17);          // Zotero's own ID stays
  assert.deepEqual(idsToFetch(cs), ["RZABCD2345", "RZZZZZ2222"]);
  // Zotero reads only citations whose ID is new to it: with the old IDs it made two entries of the paper again (0.6.3).
  const ids = cs.map((c, i) => [c.raw, plan.citations[i].code].map((raw) => parseCitation(raw).data.citationID));
  assert.deepEqual(ids.map(([was, is]) => was === is), [false, false, true]);
  assert.deepEqual([plan.reread, planRefresh({ citations: after(cs, plan), formatter: nature }).reread], [true, false]);
});

test("a later citation can show that two references are one", () => {
  const u = (k) => `http://zotero.org/groups/9/items/${k}`;
  const it = (...uris) => ({ id: 1, uris, itemData: A });
  const cs = [cited([it(u("AAAA1111"))]), cited([it(u("BBBB2222"))]), cited([it(u("AAAA1111"), u("BBBB2222"))]), cited([flor(B)])];
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(texts(plan), [[0, "1"], [1, "1"], [2, "1"], [3, "2"]]);
});

test("the same paper from two libraries stays two references, as in Zotero, and is reported", () => {
  const doi = { DOI: "10.1/x" };
  const cs = [cited([zot("AAAA1111", { ...A, ...doi })]), cited([flor({ ...A, id: "RQ", DOI: "https://doi.org/10.1/X" })])];
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(texts(plan), [[0, "1"], [1, "2"]]);
  assert.deepEqual(plan.twins, ["Paper RA"]);
  // Citing it from Florilegium the usual way joins it to the one that is there.
  const data = citationOf([{ ...A, id: "RQ", DOI: "10.1/X" }], cs.slice(0, 1));
  assert.deepEqual(data.citationItems[0].uris, ["urn:florilegium:item:RQ", "http://zotero.org/users/5/items/AAAA1111"]);
});

test("Florilegium's newer data is used and stored; a difference nobody sees writes nothing", () => {
  const c = after([cited([flor(A)])], planRefresh({ citations: [cited([flor(A)])], formatter: apa }))[0];
  const quiet = planRefresh({ citations: [c], formatter: apa, library: { RA: { ...A, abstract: "new", issued: { "date-parts": [["2020"]] } } } });
  assert.equal(quiet.citations.length, 0);
  const plan = planRefresh({ citations: [c], formatter: apa, library: { RA: { ...A, author: [{ family: "Adamson", given: "A." }] } } });
  assert.deepEqual(texts(plan), [[0, "(Adamson, 2020)"]]);
  assert.equal(parseCitation(plan.citations[0].code).data.citationItems[0].itemData.author[0].family, "Adamson");
  assert.deepEqual([quiet.reread, plan.reread], [false, true]);
  assert.notEqual(parseCitation(plan.citations[0].code).data.citationID, parseCitation(c.raw).data.citationID);
  // Zotero has its own details of its own papers. One from a coauthor's Zotero it knows from the document; its ID tells.
  const theirs = (id) => planRefresh({ citations: [cited([{ ...zot("ABCD2345", A), id }], "(Adams, 2020)")], formatter: apa,
    library: { RZABCD2345: { ...A, title: "Newer" } } });
  assert.deepEqual([17, "KxZF4zDP/t0v8m8p2"].map((id) => [theirs(id).citations.length, theirs(id).reread]), [[1, false], [1, true]]);
});

test("copies of a citation get their own IDs; the first keeps its own", () => {
  const c = cited([flor(A)], "1");
  const plan = planRefresh({ citations: [c, { ...c }, { ...c }], formatter: nature });
  const ids = [0, 1, 2].map((i) => { const w = plan.citations.find((x) => x.index === i); return parseCitation(w ? w.code : c.raw).data.citationID; });
  assert.equal(ids[0], parseCitation(c.raw).data.citationID);
  assert.equal(new Set(ids).size, 3);
});

test("a citation that can't be read, or without its reference, is reported and left out", () => {
  const bare = cited([{ id: 4, uris: ["http://zotero.org/users/5/items/NODATA22"] }], "[9]");
  const cs = [cited([flor(A)]), { raw: " ADDIN ZOTERO_ITEM CSL_CITATION {bad ", text: "[2]", noteIndex: 0 }, bare];
  const plan = planRefresh({ citations: cs, formatter: nature });
  assert.deepEqual(plan.broken.map((b) => [b.index, b.text]), [[1, "[2]"], [2, "[9]"]]);
  assert.deepEqual(texts(plan), [[0, "1"]]);
  const known = planRefresh({ citations: [bare], formatter: nature, library: { RZNODATA22: { ...B, id: "RZNODATA22" } } });
  assert.equal(known.broken.length, 0);
  assert.equal(parseCitation(known.citations[0].code).data.citationItems[0].itemData.id, "RZNODATA22");
  // Another citation of the same paper carries it: Zotero looks there too.
  const twin = planRefresh({ citations: [cited([zot("NODATA22", B)]), bare], formatter: nature });
  assert.deepEqual([twin.broken.length, texts(twin)[1][1]], [0, "1"]);
});

test("the list's settings from Zotero: left out, written by hand, added", () => {
  const uris = (item) => [ITEM_URI + item.id];
  const cs = [cited([flor(A)]), cited([flor(B)])];
  const settings = { uncited: [], omitted: [uris(A)], custom: [[uris(B), "2.\\tab My own {\\i{}entry}"]] };
  const plan = planRefresh({ citations: cs, lists: [list("", settings)], formatter: nature });
  assert.equal(plan.lists[0].text, "2.\tMy own entry");
  assert.equal(plan.lists[0].runs[1].i, true);
  assert.equal(plan.lists[0].code, undefined);
  // Zotero keeps the number the entry had when it was changed by hand. Only a number written like the style's own is one.
  for (const [rtf, is] of [["7.\\tab My {\\i{}entry}", "2.\tMy entry"], ["12.\\tab See 12. too", "2.\tSee 12. too"], ["(7) My entry", "(7) My entry"],
    ["7th entry", "7th entry"], ["My entry, 7.", "My entry, 7."]]) {
    const old = { ...settings, custom: [[uris(B), rtf]] };
    assert.equal(planRefresh({ citations: cs, lists: [list("", old)], formatter: nature }).lists[0].text, is);
  }

  const added = { ...settings, omitted: [], custom: [], uncited: [uris(C)] };
  const without = planRefresh({ citations: cs, lists: [list("old", added)], formatter: nature });
  assert.deepEqual([without.lists.length, without.listProblems.length], [0, 1]);
  assert.match(without.listProblems[0].why, /1 reference/);
  const withIt = planRefresh({ citations: cs, lists: [list("old", added)], formatter: nature, library: { RC: C } });
  assert.match(withIt.lists[0].text, /\n3\.\tClark/);
});

test("foreign list codes become Zotero's; a missing leading space is put back when the settings need it", () => {
  const cs = [cited([flor(A)])];
  const mendeley = planRefresh({ citations: cs, lists: [{ raw: "ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY ", text: "" }], formatter: nature });
  assert.equal(mendeley.lists[0].code, listCode());
  const trimmed = listCode({ uncited: [], omitted: [["x"]], custom: [] }).trim();
  assert.ok(planRefresh({ citations: cs, lists: [{ raw: trimmed, text: "" }], formatter: nature }).lists[0].code.startsWith(" ADDIN"));
});

test("locator, prefix, suffix, left-out author, own order", () => {
  const cs = [cited([flor(A, { locator: "3", label: "table", prefix: "see", suffix: "and others" })]), cited([flor(B, { "suppress-author": true })]),
    cited([flor(B), flor(A)]), cited([flor(B), flor(A)], "[?]", { unsorted: true })];
  assert.deepEqual(planRefresh({ citations: cs, formatter: apa }).citations.map((w) => w.text),
    ["(see Adams, 2020, Table 3 and others)", "(2019)", "(Adams, 2020; Brown, 2019)", "(Brown, 2019; Adams, 2020)"]);
});

test("papers of one author and year stand as their letters do, whichever was picked first, and Zotero has them in that order too", () => {
  const [X, Y, Z] = ["Alpha", "Beta", "Gamma"].map((title, i) => paper("RX" + i, "Kim", 2026, { title }));
  const planned = (items, props, formatter = apa) => {
    const cs = [cited(items, "[?]", props)];
    const [w] = planRefresh({ citations: cs, formatter }).citations;
    const again = planRefresh({ citations: after(cs, { citations: [w] }), formatter });
    assert.deepEqual([again.citations, again.questions], [[], []], "once is enough");
    const { data } = parseCitation(w.code);
    assert.notEqual(data.citationID, parseCitation(cs[0].raw).data.citationID);
    return [w.text, data.citationItems.map((it) => it.itemData.title).join()];
  };
  assert.deepEqual(planned([flor(Y), flor(X)]), ["(Kim, 2026a, 2026b)", "Alpha,Beta"]);
  assert.deepEqual(planned([flor(Z, { locator: "3", label: "page" }), flor(A), flor(X), flor(Y)]), ["(Adams, 2020; Kim, 2026a, 2026b, 2026c, p. 3)", "Alpha,Paper RA,Beta,Gamma"]);
  assert.deepEqual(planned([flor(Y, { "suppress-author": true }), flor(X, { "suppress-author": true })]), ["(2026a, 2026b)", "Alpha,Beta"]);
  assert.deepEqual(planned([flor(X), flor(Z), flor(Y), flor(X, { locator: "7", label: "page" })])[1], "Alpha,Alpha,Beta,Gamma");
  // Two groups that a first name tells apart, each with an a.
  const [S, T] = ["Alpha", "Beta"].map((title, i) => paper("RS" + i, "Kim", 2026, { title, author: [{ family: "Kim", given: "S." }] }));
  assert.deepEqual(planned([flor(T), flor(Y), flor(S), flor(X)]), ["(A. Kim, 2026a, 2026b; S. Kim, 2026a, 2026b)", "Alpha,Alpha,Beta,Beta"]);
  // As the person has put them, words of theirs beside a paper, and styles that don't sort or have no letters: as they are.
  const stays = (items, props, formatter = apa) => {
    const cs = [cited(items, "[?]", props)];
    const [w] = planRefresh({ citations: cs, formatter }).citations;
    assert.deepEqual(parseCitation(w.code).data.citationItems.map((it) => it.itemData.title), items.map((it) => it.itemData.title));
    return w.text;
  };
  assert.equal(stays([flor(Y), flor(X)], { unsorted: true }), "(Kim, 2026b, 2026a)");
  assert.equal(stays([flor(Y, { prefix: "see" }), flor(X)]), "(see Kim, 2026b, 2026a)");
  assert.equal(stays([flor(Y), flor(X, { suffix: "for a review" })]), "(Kim, 2026b, 2026a for a review)");
  const given = makeDocumentFormatter({ id: "given", xml: read("./fixtures/apa.csl").replace(/(<citation\b[^>]*>\s*)<sort>[\s\S]*?<\/sort>/, "$1") }, { locales });
  assert.equal(stays([flor(Y), flor(X)], {}, given), "(Kim, 2026b, 2026a)");
  assert.equal(stays([flor(Y), flor(X)], {}, nature), "1,2");
  // One that keeps the person's own text keeps its papers as well; one whose text the person has put right by hand gets the order for Zotero.
  const own = cited([flor(Y), flor(X)], "(Kim, both papers)", { dontUpdate: true });
  assert.deepEqual(parseCitation((planRefresh({ citations: [own], formatter: apa }).citations[0] || own).code || own.raw).data.citationItems.map((it) => it.itemData.title), ["Beta", "Alpha"]);
  const right = cited([flor(Y), flor(X)], "(Kim, 2026b, 2026a)");
  right.text = "(Kim, 2026a, 2026b)";
  const { citations: [w], questions } = planRefresh({ citations: [right], formatter: apa });
  assert.deepEqual([questions, w.runs, parseCitation(w.code).data.citationItems.map((it) => it.itemData.title)], [[], undefined, ["Alpha", "Beta"]]);
  // Beside one without its year, of other people or of the same.
  const noYear = { "author-only": false };
  assert.deepEqual(planned([flor(Y), flor(X), flor(B, noYear)]), ["(Brown; Kim, 2026a, 2026b)", "Alpha,Beta,Paper RB"]);
  assert.deepEqual(planned([flor(Y), flor(X), flor(Z, noYear)])[1], "Alpha,Beta,Gamma");
  // Nothing of one with the person's own text is printed, so all isn't printed a second time for it.
  const both = { citationItems: [{ id: "RX1" }, { id: "RX0" }] };
  assert.deepEqual([both, { ...both, keepsOrder: true }].map((c) => apa.format([c], { RX0: X, RX1: Y }).orders), [[[1, 0]], [null]]);
});

test("a text marker that Undo brought back beside its citation, whose papers have changed places since: they say the same", () => {
  const [X, Y] = ["RAB12CD34E", "RAB12CD35E"].map((id) => paper(id, "Kim", 2026));
  const says = (marker, items, props) => saysTheSame(`[[flor: ${marker}]]`, cited(items, "(Kim, 2026a, 2026b)", props).raw);
  const marker = `Kim 2026 #${Y.id}, p. 3; Kim 2026 #${X.id}`;
  const page = { locator: "3", label: "page" };
  assert.ok(says(marker, [flor(X), flor(Y, page)]));
  assert.ok(!says(marker, [flor(X, page), flor(Y)]));
  assert.ok(!says(`Kim 2026 #${X.id}; Kim 2026 #${X.id}`, [flor(X), flor(Y)]));
  assert.ok(!says(`in this order: ${marker}`, [flor(X), flor(Y, page)]));
  assert.ok(!says(marker, [flor(X), flor(Y, page)], { unsorted: true }));
  assert.ok(says(`in this order: ${marker}`, [flor(Y, page), flor(X)], { unsorted: true }));
});

test("editing a citation: what the pane shows, and the code it makes", () => {
  const c = cited([flor(A, { prefix: "cf." }), flor(B), flor(C)], "(old)", { dontUpdate: true });
  const model = editModel(c.raw, c.text);
  assert.equal(model.byHand, true);
  assert.deepEqual(model.items.map((i) => [i.title, i.line, i.prefix]), [["Paper RA", "Adams 2020", "cf."], ["Paper RB", "Brown 2019", ""], ["Paper RC", "Clark 2021", ""]]);
  model.items = [model.items[2], { ...model.items[0], prefix: "", locator: " 12 ", label: "chapter", suppressAuthor: true }];
  model.unsorted = true;
  const { data } = parseCitation(applyEdit(model));
  assert.deepEqual(data.citationItems.map((i) => i.id), ["RC", "RA"]);
  assert.deepEqual([data.citationItems[1].locator, data.citationItems[1].label, data.citationItems[1]["suppress-author"], data.citationItems[1].prefix],
    ["12", "chapter", true, undefined]);
  assert.deepEqual([data.properties.unsorted, data.properties.dontUpdate, data.properties.plainCitation], [true, undefined, "(old)"]);
  assert.notEqual(data.citationID, parseCitation(c.raw).data.citationID, "with the old ID, Zotero put the removed paper back (0.6.3)");
  const plan = planRefresh({ citations: [{ raw: applyEdit(model), text: c.text, noteIndex: 0 }], formatter: apa });
  assert.deepEqual(texts(plan), [[0, "(Clark, 2021; 2020, Chapter 12)"]]);
  assert.throws(() => applyEdit({ ...model, items: [] }), /at least one/);
  assert.throws(() => editModel(" ADDIN ZOTERO_ITEM CSL_CITATION {bad ", "x"), /can't be edited/);
});

test("the list's indents are Zotero's", () => {
  assert.deepEqual(layout({ hangingindent: 1, linespacing: 2, entryspacing: 0 }), { indent: 36, firstLine: -36, lineSpacing: 24, spaceAfter: 0 });
  assert.deepEqual(layout({ "second-field-align": "flush", maxoffset: 3, linespacing: 1, entryspacing: 1 }), { indent: 19.2, firstLine: -19.2, lineSpacing: 12, spaceAfter: 12 });
  assert.equal(apa.notes, false);
  assert.equal(apa.hasList, true);
});

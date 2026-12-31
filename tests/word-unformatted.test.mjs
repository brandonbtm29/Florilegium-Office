// Real citations into text markers and back: nothing gets lost, and what can't go that way stays a citation.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { addToList, fromMarker, planMarkers, onlyInList, takeFromList } from "../word/unformatted.js";
import { ITEM_URI, citationCode, listCode, newCitation, parseList } from "../word/zotero.js";
import { planRefresh } from "../word/plan.js";
import { plainText } from "../word/richtext.js";
import { makeDocumentFormatter } from "../word/cite.js";
import { readMarker } from "../word/typed.js";

const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
const styled = (id) => makeDocumentFormatter({ id, xml: read(`fixtures/${id}.csl`) }, { locales: { "en-US": read("../vendor/locales-en-US.xml") } });
const [A, B, C] = ["RAB12CD34E", "RK4QG6M7SERLG", "RZAAAA2222"];
const paper = (id, family, year) => ({ id, type: "article-journal", title: `Paper of ${family}`, author: [{ family, given: "Q." }],
  issued: { "date-parts": [[year]] } });
const library = { [A]: paper(A, "Adams", 2020), [B]: paper(B, "Brown", 2019), [C]: paper(C, "Clark", 2021) };
const known = new Set(Object.keys(library));
const COAUTHORS = "http://zotero.org/users/12345/items/BBBB3333";
const uris = { [A]: [ITEM_URI + A, COAUTHORS], [B]: [ITEM_URI + B], [C]: ["http://zotero.org/users/12345/items/AAAA2222"] };
const cite = (items, text, properties = {}) => {
  const data = newCitation(items.map((it) => ({ id: it.id, uris: uris[it.id] || [], itemData: library[it.id] || it.itemData })), text);
  data.citationItems.forEach((it, k) => { const { id, itemData, ...how } = items[k]; Object.assign(it, how); });
  Object.assign(data.properties, properties);
  return { raw: citationCode(data), text, noteIndex: 0 };
};
// The document after a Refresh, as the program would find it.
function refreshed(citations, formatter) {
  const plan = planRefresh({ citations, formatter, library });
  const out = citations.map((c) => ({ ...c }));
  for (const w of plan.citations) out[w.index] = { ...out[w.index], raw: w.code || out[w.index].raw, text: w.runs ? plainText(w.runs) : out[w.index].text };
  return out;
}

test("there and back, the document is the same", () => {
  for (const style of ["apa", "nature"]) {
    const formatter = styled(style);
    const before = refreshed([cite([{ id: A, prefix: "see ", locator: "12", label: "page", suffix: ", and more" }, { id: B }], "[?]", { unsorted: true }),
      cite([{ id: C, "suppress-author": true }], "[?]"), cite([{ id: B }, { id: A }], "[?]")], formatter);
    const { jobs, left, addresses } = planMarkers(before, known);
    assert.deepEqual([jobs.map((j) => j.index), left], [[0, 1, 2], []]);
    assert.equal(jobs[0].text, `[[flor: in this order: see | Adams 2020 #${A}, p. 12 | , and more; Brown 2019 #${B}]]`);
    assert.deepEqual(addresses, { [A]: [COAUTHORS], [C]: uris[C] });
    const back = [];                                   // one after the other, as Update does
    for (const j of jobs) back.push({ raw: citationCode(fromMarker(readMarker(j.text), library, back, addresses)), text: "[?]", noteIndex: 0 });
    const after = refreshed(back, formatter);
    assert.deepEqual(after.map((c) => c.text), before.map((c) => c.text));
    const addressesOf = (c) => JSON.parse(c.raw.slice(c.raw.indexOf("{"), c.raw.lastIndexOf("}") + 1)).citationItems.map((it) => [...it.uris].sort());
    after.forEach((c, i) => addressesOf(before[i]).forEach((list, k) => {
      for (const u of list) assert.ok(addressesOf(c)[k].includes(u), u);          // Zotero finds its paper again
    }));
  }
});

test("only the citation at the cursor", () => {
  const all = [cite([{ id: A }], "1"), cite([{ id: B }], "2")];
  const { jobs, addresses } = planMarkers(all, known, 1);
  assert.deepEqual([jobs.map((j) => [j.index, j.text, plainText(j.before)]), addresses], [[[1, `[[flor: Brown 2019 #${B}]]`, "2"]], {}]);
});

test("a paper known by one address in one citation and by another in the next", () => {
  const zoteros = { raw: citationCode(newCitation([{ id: 7, uris: [COAUTHORS], itemData: library[A] }], "1")), text: "1" };
  const { jobs, left } = planMarkers([zoteros, cite([{ id: A }], "1")], known);
  assert.deepEqual([jobs.map((j) => j.text), left], [Array(2).fill(`[[flor: Adams 2020 #${A}]]`), []]);
});

test("what stays a citation, and why", () => {
  const stranger = { title: "A <i>paper</i> of a coauthor" };
  const { jobs, left } = planMarkers([
    cite([{ id: A }], "mine", { dontUpdate: true }), cite([{ id: A }], "typed in Zotero", { custom: "typed in Zotero" }),
    { ...cite([{ id: A }], "(1)"), text: "(1, my words)" }, cite([{ id: A }, { id: 5, itemData: stranger }], "3"),
    cite([{ id: A, suffix: " [sic]" }], "4"), { raw: " ADDIN ZOTERO_ITEM CSL_CITATION {broken ", text: "5" },
    cite([{ id: A, "author-only": false }], "(Adams)", { custom: "(Adams)" }),     // Florilegium's own way to leave out the year
  ], known);
  assert.deepEqual(left.map((l) => [l.index, l.why]), [[0, "it keeps your own text"], [1, "it keeps your own text"],
    [2, "its text was changed by hand"], [3, 'not in your library: "A paper of a coauthor"'],
    [4, "a text marker can't say how it is cited"], [5, "its data can't be read"]]);
  assert.deepEqual(jobs.map((j) => [j.index, j.text]), [[6, `[[flor: Adams -2020 #${A}]]`]]);
  assert.equal(planMarkers([cite([{ id: A }], "1")], new Set()).left[0].why, 'not in your library: "Paper of Adams"');
});

// ------------------------------------------------------------------ only in the reference list
test("papers that are only in the reference list, also after Zotero took them out", () => {
  const listed = addToList(undefined, [{ ...library[B], note: "my remark" }]);
  assert.deepEqual(listed, [{ uris: uris[B], itemData: library[B] }]);              // never the person's remarks
  const formatter = styled("apa");
  const citations = [cite([{ id: A }], "[?]")];
  const planned = (raw, more = {}) => planRefresh({ citations, lists: [{ raw, text: "" }], formatter, listed, ...more }).lists[0];
  const first = planned(listCode(), { library: { [A]: library[A] } });              // B's data comes from the document
  assert.match(plainText(first.runs), /Adams.*\nBrown, Q\. \(2019\)/);
  assert.deepEqual(parseList(first.code).data.uncited, [uris[B]]);
  assert.equal(planned(first.code).code, undefined);                                // still there: nothing to write
  const left = listCode({ uncited: [], omitted: [["x"], uris[B]], custom: [] });    // left out once, in Zotero
  assert.deepEqual(parseList(planned(left).code).data, { uncited: [uris[B]], omitted: [["x"]], custom: [] });
  // cited in the text by now: it isn't "only" there, and Zotero may take it out
  const both = planRefresh({ citations: [cite([{ id: B }], "[?]")], lists: [{ raw: listCode(), text: "" }], formatter, listed });
  assert.deepEqual([both.lists[0].code, both.onlyListed, plainText(both.lists[0].runs).match(/Brown, Q/g).length], [undefined, 0, 1]);

  const again = addToList(listed, [library[B], library[C]]);                        // once each
  assert.deepEqual(again.map((k) => k.uris[0]), [ITEM_URI + B, ITEM_URI + C]);
  assert.deepEqual(onlyInList(first.code, again, citations).map((p) => p.id), [B, C]);
  assert.deepEqual(onlyInList(first.code, again, [cite([{ id: B }], "1")]).map((p) => p.id), [C]);
  const rest = takeFromList(first.code, again, [uris[B]]);
  assert.deepEqual([parseList(rest.code).data.uncited, rest.listed.map((k) => k.itemData.id)], [[], [C]]);
  assert.equal(takeFromList(first.code, again, [[ITEM_URI + C]]).code, null);
});

test("a list keeps what Zotero noted in it", () => {
  const theirs = ["http://zotero.org/users/1/items/CCCC4444"];
  const raw = listCode({ uncited: [theirs, uris[B]], omitted: [["x"]], custom: [[["y"], "typed"]] });
  assert.deepEqual(onlyInList(raw, []).map((p) => [p.id, p.itemData]), [["RZCCCC4444", null], [B, null]]);
  assert.deepEqual(parseList(takeFromList(raw, [], [uris[B]]).code).data, { ...parseList(raw).data, uncited: [theirs] });
  assert.throws(() => onlyInList("ADDIN ZOTERO_BIBL {oops", []), /can't be changed: its settings can't be read/);
});

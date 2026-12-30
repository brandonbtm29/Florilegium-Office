// Real citations into text markers and back: nothing gets lost, and what can't go that way stays a citation.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { addToList, fromMarker, planMarkers, restoreToList, takeFromList } from "../word/unformatted.js";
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
  assert.deepEqual([jobs, addresses], [[{ index: 1, text: `[[flor: Brown 2019 #${B}]]` }], {}]);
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
  assert.deepEqual(jobs, [{ index: 6, text: `[[flor: Adams -2020 #${A}]]` }]);
  assert.equal(planMarkers([cite([{ id: A }], "1")], new Set()).left[0].why, 'not in your library: "Paper of Adams"');
});

// ------------------------------------------------------------------ only in the reference list
test("papers that are only in the reference list, also after Zotero took them out", () => {
  const empty = listCode();
  const { settings, kept } = addToList(empty, undefined, [{ ...library[B], note: "my remark" }]);
  assert.deepEqual(settings.uncited, [uris[B]]);
  assert.deepEqual(kept, [{ uris: uris[B], itemData: library[B] }]);               // never the person's remarks
  const formatter = styled("apa");
  const citations = [cite([{ id: A }], "[?]")];
  const { lists } = planRefresh({ citations, lists: [{ raw: listCode(settings), text: "" }], formatter, library: { [B]: kept[0].itemData } });
  assert.match(plainText(lists[0].runs), /Adams.*\nBrown, Q\. \(2019\)/);

  assert.equal(restoreToList(listCode(settings), kept), null);                    // still there
  assert.deepEqual(restoreToList(empty, kept).uncited, [uris[B]]);                // Zotero took it out
  assert.equal(restoreToList(empty, undefined), null);
  assert.equal(restoreToList("ADDIN ZOTERO_BIBL {oops", kept), null);

  const again = addToList(listCode(settings), kept, [library[B], library[C]]);    // once each
  assert.deepEqual(again.settings.uncited, [uris[B], [ITEM_URI + C]]);
  assert.equal(again.kept.length, 2);
  const rest = takeFromList(listCode(again.settings), again.kept, [B]);
  assert.deepEqual([rest.settings.uncited, rest.kept.map((k) => k.itemData.id)], [[[ITEM_URI + C]], [C]]);
});

test("a list keeps what Zotero noted in it", () => {
  const raw = listCode({ uncited: [["http://zotero.org/users/1/items/CCCC4444"]], omitted: [["x"]], custom: [[["y"], "typed"]] });
  const { settings, kept } = addToList(raw, [], [library[B]]);
  assert.deepEqual(settings, { ...parseList(raw).data, uncited: [["http://zotero.org/users/1/items/CCCC4444"], uris[B]] });
  assert.deepEqual(takeFromList(listCode(settings), kept, [B]).settings, parseList(raw).data);
  assert.throws(() => addToList("ADDIN ZOTERO_BIBL {oops", [], [library[B]]), /can't be changed: its settings can't be read/);
});

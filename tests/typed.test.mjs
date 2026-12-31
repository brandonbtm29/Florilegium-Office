// Citations as plain text: what counts as one, and what it says.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { beginningOf, looksRight, markerFor, parseMarker, readMarker, whyNoMarker } from "../word/typed.js";
import { makeDocumentFormatter } from "../word/cite.js";

const A = "RAB12CD34E";
const B = "RK4QG6M7SERLG";

test("papers, pages, words around them", () => {
  assert.deepEqual(parseMarker(`[[flor: Kim et al. 2020 #${A}]]`), [{ id: A }]);
  assert.deepEqual(parseMarker(`[[FLOR:#${A};Lee and Park 2021 #${B}]]`), [{ id: A }, { id: B }]);
  assert.deepEqual(parseMarker(`[[flor: see | -Kim 2020 #${A}, pp. 12-14; Lee #${B} ch. 3]]`), [
    { id: A, locator: "12-14", label: "page", prefix: "see", "suppress-author": true }, { id: B, locator: "3", label: "chapter" }]);
  assert.deepEqual(parseMarker(`[[flor: Kim #${A}, and others]]`), [{ id: A, suffix: " and others" }]);
});

test("everything else is the person's own text", () => {
  for (const text of ["[[flor: Kim 2020]]", "[[flor: Kim 2020 #12]]", `[[flor: Kim #${A}; Lee 2021]]`, "[[note]]", `{Kim, 2020 #${A}}`,
    `\\[ x = {${A}} \\]`, `[[flora: Kim #${A}]]`, `[[flor: Kim #${A}`, `[flor: Kim #${A}]`, "[[flor: ]]", ""]) assert.equal(parseMarker(text), null, text);
});

test("what only starts like a marker: why it can't be one", () => {
  assert.ok(looksRight(`[[Flor: Kim #${A}]]`) && looksRight("[[flor: no paper]]"));
  for (const [text, why] of [[`[[flor: Kim #${A}] and more`, "its ]] is missing"], [`[[flor: Kim #${A} and [[flor: Lee #${B}]]`, "its ]] is missing"],
    [`[[flor: Kim [in press] #${A}]]`, "there is a square bracket in it"], ["[[flor: ]]", "it names no paper"],
    [`[[flor: Kim #${A}] and [[note]]`, "its ]] is missing, or there is a square bracket in it"], ["[[flor: Kim [[2020]]", "its ]] is missing, or there is a square bracket in it"]]) {
    assert.equal(whyNoMarker(text), why, text);
  }
  assert.match(whyNoMarker(`[[flor: Kim #${A}, [1]]`, true), /there is a citation/);
  assert.match(whyNoMarker(`[[flor: \u0013ADDIN {"date-parts":[[2020]]}\u0014[1]\u0015 #${A}]]`, true), /there is a citation/);
});

test("what only starts like a marker is named by its own part", () => {
  for (const [text, own] of [[`[[flor: Kim #${A}] and more`, `[[flor: Kim #${A}]`], [`[[flor: Kim #${A}; Lee #${B}] and more [2]`, `[[flor: Kim #${A}; Lee #${B}]`],
    [`[[flor: Kim #${A} and more [2]`, `[[flor: Kim #${A}`], ["[[flor: Kim and a long sentence behind it that goes on", "[[flor: Kim and a long sentence behin"],
    [`[[flor: Kim [in press] #${A}]]`, "[[flor: Kim"], ["[[flor: ]]", "[[flor: ]]"], ["[[flor:", "[[flor:"]]) assert.equal(beginningOf(text), own);
});

test("Word never searches with wildcards: it can hang for good on them (Word for Mac 16.121)", () => {
  for (const file of ["document", "session", "instant", "host", "panel", "taskpane"]) {
    assert.doesNotMatch(readFileSync(new URL(`../word/${file}.js`, import.meta.url), "utf8"), /matchWildcards/i, file);
  }
});

test("a word that only starts like a page or a chapter is no page", () => {
  const rest = (t) => { const [{ id, ...how }] = parseMarker(`[[flor: Kim #${A}, ${t}]]`); return how; };
  assert.deepEqual(rest("personal communication"), { suffix: " personal communication" });
  assert.deepEqual(rest("passim"), { suffix: " passim" });
  assert.deepEqual(rest("figures 2 and 3"), { locator: "2 and 3", label: "figure" });
  assert.deepEqual(rest("part 3"), { locator: "3", label: "part" });
  assert.deepEqual(rest("note that this is old"), { suffix: " note that this is old" });
  assert.deepEqual(rest("note 12"), { locator: "12", label: "note" });
  assert.deepEqual(rest("sub-verbo: citation"), { locator: "citation", label: "sub-verbo" });
  for (const t of ["p12", "p. 12", "pp 12", "page 12", "page: 12"]) assert.deepEqual(rest(t), { locator: "12", label: "page" }, t);
});

test("words behind a page, no year, and the order kept", () => {
  assert.deepEqual(readMarker(`[[flor: see | Kim 2020 #${A}, p. 12 | emphasis added]]`), { unsorted: false, papers: [
    { id: A, locator: "12", label: "page", suffix: " emphasis added", prefix: "see" }] });
  assert.deepEqual(readMarker(`[[flor: Kim #${A} | , and others]]`).papers, [{ id: A, suffix: ", and others" }]);
  assert.deepEqual(readMarker(`[[flor: Kim et al. -2020 #${A}; Smith -n.d. #${B}]]`).papers, [
    { id: A, "author-only": false }, { id: B, "author-only": false }]);
  assert.deepEqual(readMarker(`[[flor: In this order: Kim 2020 #${A}; Ng 2001 #${B}]]`), { unsorted: true,
    papers: [{ id: A }, { id: B }] });
  assert.deepEqual(parseMarker(`[[flor: Kim-2020 #${A}]]`), [{ id: A }]);         // a name, not "without the year"
  assert.equal(readMarker("[[note]]"), null);
});

const paper = (id, names, year, more = {}) => ({ id, itemData: { type: "article-journal", title: "Water <i>in situ</i>",
  author: names.map((family) => ({ family, given: "Q." })), issued: { "date-parts": [[year]] } }, ...more });

test("a citation as a marker, for people and for the way back", () => {
  assert.equal(markerFor([paper(A, ["Kim"], 2020)]), `[[flor: Kim 2020 #${A}]]`);
  assert.equal(markerFor([paper(A, ["Kim", "Lee", "Ng"], 2020, { prefix: "see", locator: "12-14", label: "page", suffix: " for more" }),
    paper(B, ["Lee", "Ng"], 2021, { "suppress-author": true })]),
  `[[flor: see | Kim et al. 2020 #${A}, p. 12-14 | for more; -Lee and Ng 2021 #${B}]]`);
  assert.equal(markerFor([paper(A, ["Kim"], 2020, { "author-only": false })]), `[[flor: Kim -2020 #${A}]]`);
  assert.equal(markerFor([paper(A, ["Kim"], 2020), paper(B, ["Ng"], 2001)], { unsorted: true }),
    `[[flor: in this order: Kim 2020 #${A}; Ng 2001 #${B}]]`);
  assert.equal(markerFor([{ id: A, itemData: { title: "[A] title; with #1 | {marks}, much too long for a name in the text" } }]),
    `[[flor: A title with 1 marks , much too long fo… #${A}]]`);
  assert.equal(markerFor([{ id: A }]), `[[flor: reference #${A}]]`);
  assert.equal(markerFor([paper(A, ["-Kim-"], 2020)]), `[[flor: Kim- 2020 #${A}]]`);
  assert.equal(markerFor([{ id: A, itemData: { title: "In this order: Kim" } }]), `[[flor: reference #${A}]]`);
});

test("what a marker can't say is no marker", () => {
  for (const how of [{ suffix: " [sic]" }, { prefix: "a; b" }, { locator: "1 | 2" }, { "author-only": true }, { suffix: "\u2013x" },
    { locator: "3", label: "chapters" }, { prefix: "cf. \u2013 " }, { suffix: "a\nb" }]) {
    assert.equal(markerFor([paper(A, ["Kim"], 2020, how)]), null, JSON.stringify(how));
  }
  assert.equal(markerFor([paper("12", ["Kim"], 2020)]), null);                    // no ID of Florilegium's
});

test("every way to cite prints the same after the way back", () => {
  const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
  const formatters = ["nature", "apa", "american-chemical-society"].map((id) => makeDocumentFormatter(
    { id, xml: read(`fixtures/${id}.csl`) }, { locales: { "en-US": read("../vendor/locales-en-US.xml") } }));
  const places = [{}, { locator: "12" }, { locator: "S3\u2013S5", label: "page" }, { locator: "3", label: "chapter" },
    { locator: "4", label: "paragraph" }, { locator: "end", label: "note" }, { locator: "IV", label: "part" }, { locator: "2a", label: "figure" }];
  const words = ["", "see", "see ", "e.g., ", "cf.", "x-", "(", "and 3"].flatMap((prefix) => ["", "and others", " and others", ", and others",
    ". Then", "; x", " (x)", ":", "p. 3", "note 4"].map((suffix) => ({ prefix, suffix })));
  const data = {};
  const [before, after] = [[], []];
  for (const where of places) for (const w of words) for (const more of [{}, { "suppress-author": true }]) {
    const n = 1000 + Object.keys(data).length;
    const [a, b] = [paper(`RAB12C${n}`, ["Kim" + n, "Lee", "Ng"], 2020), paper(`RAB12D${n}`, ["Abbot" + n], 1999)];
    for (const x of [a, b]) data[x.id] = x.itemData;
    const citationItems = [{ id: a.id, ...where, ...w, ...more }, { id: b.id }];
    const unsorted = before.length % 2 > 0;
    const text = markerFor(citationItems.map((it) => ({ ...it, itemData: data[it.id] })), { unsorted });
    if (text === null) { assert.match(w.suffix, /;/, JSON.stringify(citationItems)); continue; }
    const back = readMarker(text);
    assert.equal(back.unsorted, unsorted);
    before.push({ citationItems, unsorted });
    after.push({ citationItems: back.papers, unsorted });
  }
  assert.ok(before.length > 1000);
  // citeproc's rule for the spaces is the same in every style, so one style prints them all. It is slow with thousands at once.
  for (const [k, f] of formatters.entries()) for (let at = 0; at < (k ? 200 : before.length); at += 200) {
    const print = (all) => f.format(all.slice(at, at + 200), data).citations;
    assert.deepEqual(print(after), print(before));
  }
});

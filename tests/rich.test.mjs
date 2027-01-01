// Formatted text (shared/rich.js) and what citeproc makes of it (shared/cite.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { mark, fromMarked, tidy, plain, withoutStart, scriptText, flatten, signature, placeRuns } from "../shared/rich.js";
import { referenceLines, markersOf } from "../shared/citations.js";
import { makeFormatter, withSuffixes, shortName } from "../shared/cite.js";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const style = (name) => makeFormatter(read(name), { locales });

test("marks inside marks: normal text inside italics, bold inside italics", () => {
  assert.deepEqual(fromMarked(`a ${mark("i", `b ${mark("n", "c")} ${mark("b", "d")}`)} e`), [
    { t: "a " }, { t: "b ", italic: true }, { t: "c" }, { t: " ", italic: true }, { t: "d", italic: true, bold: true }, { t: " e" }]);
  assert.deepEqual(fromMarked("plain"), [{ t: "plain" }]);
  assert.deepEqual(fromMarked(""), []);
});

test("one line: spaces and line breaks across pieces", () => {
  assert.deepEqual(tidy([{ t: "\n  (1) " }, { t: " Water ", italic: true }, { t: " 2020" }, { t: "." }, { t: " \n" }]),
    [{ t: "(1) " }, { t: "Water ", italic: true }, { t: "2020." }]);
  assert.equal(plain(withoutStart([{ t: "1. K" }, { t: "im", bold: true }], 3)), "Kim");
  assert.equal(plain(tidy([{ t: "5\u00A0mg" }])), "5\u00A0mg");
});

test("subscripts without the font for it: Unicode where all of it exists", () => {
  assert.deepEqual([scriptText("2", "sub"), scriptText("3−", "sup"), scriptText("2.5", "sub")], ["₂", "³⁻", "2.5"]);
  const line = [[{ t: "CO" }, { t: "2", sub: true }, { t: " and SO" }, { t: "4", sub: true }, { t: "2−", sup: true }]];
  assert.equal(flatten(line, { scripts: false }).text, "CO₂ and SO₄²⁻");
  assert.deepEqual(flatten(line, { scripts: false }).runs.length, 1);
  assert.deepEqual(flatten(line).runs.filter((r) => r.sub).map((r) => [r.start, r.length]), [[2, 1], [10, 1]]);
});

test("runs cover the text and never cross a line; two-letter line breaks move them", () => {
  const { text, runs } = flatten([[{ t: "ab" }, { t: "c", italic: true }], [{ t: "de", italic: true }]]);
  assert.equal(text, "abc\nde");
  assert.deepEqual(runs.map((r) => [r.start, r.length, r.italic]), [[0, 2, false], [2, 1, true], [4, 2, true]]);
  assert.deepEqual(placeRuns("abc\r\nde", runs).map((r) => r.start), [0, 2, 5]);
  assert.equal(placeRuns("abc\rde", runs), runs);
  assert.notEqual(signature(runs), signature(runs.slice(0, 2)));
  assert.equal(signature(runs), signature(flatten([[{ t: "ab" }, { t: "c", italic: true }], [{ t: "de", italic: true }]]).runs));
});

const ITEMS = {
  K1: { type: "article-journal", title: "PFAS on <i>E. coli</i> and CO<sub>2</sub> for $1 & <b>5</b>", "container-title": "Water Research",
        "container-title-short": "Water Res.", volume: "175", page: "1", issued: { "date-parts": [[2020]] },
        author: [{ family: "Kim", given: "J." }, { family: "Lee", given: "M." }, { family: "Park", given: "S." }] },
  K2: { type: "article-journal", title: "Alpha", "container-title": "Water Research", "container-title-short": "Water Res.",
        volume: "9", page: "2", issued: { "date-parts": [[2020]] },
        author: [{ family: "Kim", given: "J." }, { family: "Lee", given: "M." }, { family: "Park", given: "S." }] },
  B: { type: "book", title: "Principles of Polymerization", issued: { "date-parts": [[2004]] }, author: [{ family: "Odian", given: "G." }] },
};
const looks = (pieces, f) => tidy(pieces).filter((p) => p[f]).map((p) => p.t);

test("a run that goes over a two-letter line break gets longer", () => {
  assert.deepEqual(placeRuns("ab\r\ncd\r\nef", [{ start: 1, length: 3, italic: true }, { start: 6, length: 2 }]),
    [{ start: 1, length: 4, italic: true }, { start: 8, length: 2 }]);
});

test("a style's own formatting comes through, and the words are the plain ones", () => {
  const acs = style("./fixtures/american-chemical-society.csl");
  const rich = acs.rich(["K1", "B"], ITEMS);
  const text = acs.entries(["K1", "B"], ITEMS);
  for (const id of ["K1", "B"]) assert.equal(plain(tidy(rich[id])), text[id].replace(/\s+/g, " "));
  assert.deepEqual(looks(rich.K1, "italic"), ["E. Coli", "Water Res.", "175"]);
  assert.deepEqual(looks(rich.K1, "bold"), ["5", "2020"]);
  assert.deepEqual(looks(rich.K1, "sub"), ["2"]);
  assert.match(text.K1, /for \$1 & 5/i);
});

test("the short line on a slide: journal and volume in italics, a paper's year in bold", () => {
  const short = style("../styles/slide-short.csl");
  const e = short.rich(["K1", "B"], ITEMS);
  assert.equal(plain(tidy(e.K1)), "Kim et al., Water Res. 2020, 175, 1");
  assert.deepEqual([looks(e.K1, "italic"), looks(e.K1, "bold")], [["Water Res.", "175"], ["2020"]]);
  assert.equal(plain(tidy(e.B)), "Odian, Principles of Polymerization 2004");
  assert.deepEqual([looks(e.B, "italic"), looks(e.B, "bold")], [["Principles of Polymerization"], []]);
});

test("author-year citations: letters, two papers, missing data, and data that changed", () => {
  const apa = style("./fixtures/apa.csl");
  const ids = ["K1", "B", "K2"];
  assert.deepEqual(apa.cite([["K1"], ["B", "K1"], ["K1", "K2", "K1"], ["GONE", "B"], []], ids, ITEMS),
    ["(Kim et al., 2020b)", "(Kim et al., 2020b; Odian, 2004)", "(Kim et al., 2020a, 2020b)", null, null]);
  assert.deepEqual(apa.suffixes(ids, ITEMS), { K1: "b", K2: "a" });
  assert.deepEqual(apa.order(ids, ITEMS), ["K2", "K1", "B"]);
  assert.deepEqual(apa.cite([["K1"]], ["K1", "B"], ITEMS), ["(Kim et al., 2020)"]);
  assert.deepEqual(apa.cite([["K1"]], ["K1"], { K1: { ...ITEMS.K1, issued: { "date-parts": [[2021]] } } }), ["(Kim et al., 2021)"]);
  const short = style("../styles/slide-short.csl");
  const e = short.entries(ids, withSuffixes(ids, ITEMS, { K1: "b", K2: "a" }));
  assert.deepEqual([e.K1, e.K2, e.B], ["Kim et al., Water Res. 2020b, 175, 1", "Kim et al., Water Res. 2020a, 9, 2",
    "Odian, Principles of Polymerization 2004"]);
});

test("reference lines: the deck's number for the style's, or the style's own order", () => {
  const text = (lines) => lines.map(plain);
  const number = { A: 12, B: 1, C: 3 };
  const entries = { A: [{ t: "12 " }, { t: "3M", italic: true }, { t: " report" }], B: "(1) Lee", C: "3. 2020 guide" };
  assert.deepEqual(text(referenceLines(["A", "B", "C"], entries, { number, numeric: true })), ["[1] Lee", "[3] 2020 guide", "[12] 3M report"]);
  assert.deepEqual(text(referenceLines(["B"], { B: "2020 guide" }, { number })), ["[1] 2020 guide"]);
  assert.deepEqual(text(referenceLines(["A", "X", "B"], entries, { order: ["B", "A"] })),
    ["(1) Lee", "12 3M report", "(not in this file: insert it again from Florilegium)"]);
});

test("which styles cite by author and year", () => {
  assert.equal(markersOf(read("./fixtures/apa.csl")), "author-year");
  assert.equal(markersOf(read("./fixtures/american-chemical-society.csl")), "numbers");
  assert.equal(markersOf(read("./fixtures/nature.csl")), "numbers");
  const made = (cls, info, cites) => `<style class="${cls}"><info>${info}</info><citation><layout>${cites}</layout></citation></style>`;
  assert.equal(markersOf(made("note", '<category citation-format="note"/>', '<text variable="title"/>')), "numbers");
  assert.equal(markersOf(made("in-text", "", '<text variable="citation-number"/>')), "numbers");
  assert.equal(markersOf(made("in-text", "", '<names variable="author"/>')), "author-year");
  assert.equal(markersOf(""), "numbers");
});

test("how messages name a reference", () => {
  assert.deepEqual([shortName(ITEMS.K1), shortName(ITEMS.B), shortName({ title: "A <i>web</i> page" }), shortName(undefined)],
    ["Kim et al. 2020", "Odian 2004", "“A web page”", "a reference that isn't stored in this file"]);
});

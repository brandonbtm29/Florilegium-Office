// Run with: node --test tests/
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
  findMarkers, parseClusters, insertCluster, markerText, numberDeck, linkFor, idsFromLink, numberedLines, styleInfo,
} from "../shared/citations.js";
import { makeFormatter } from "../shared/cite.js";
import { library, describe } from "../shared/library.js";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");

test("markers: what counts and what doesn't", () => {
  const t = "PFAS [?] sorb [12] onto [1, 3] and [2–4] but not [a] or [ref] or [1-3,5].";
  assert.deepEqual(findMarkers(t).map((m) => m.text), ["[?]", "[12]", "[1, 3]", "[2–4]", "[1-3,5]"]);
  assert.equal(findMarkers(t)[0].index, 5);
});

test("stored citations: clusters, and the check's one-ID lists", () => {
  assert.deepEqual(parseClusters('[["A","B"],["C"]]'), [["A", "B"], ["C"]]);
  assert.deepEqual(parseClusters('["S1","S2"]'), [["S1"], ["S2"]]);
  assert.deepEqual(parseClusters("not json"), []);
  assert.deepEqual(parseClusters(""), []);
});

test("a new citation goes after the markers before it", () => {
  assert.deepEqual(insertCluster([["A"], ["B"]], 1, ["C", "C", "D"]), [["A"], ["C", "D"], ["B"]]);
  assert.deepEqual(insertCluster([], 5, ["A"]), [["A"]]);
});

test("marker text: ranges of three or more", () => {
  assert.equal(markerText([3]), "[3]");
  assert.equal(markerText([3, 1]), "[1, 3]");
  assert.equal(markerText([2, 3, 4]), "[2–4]");
  assert.equal(markerText([1, 3, 4, 5, 9, 10]), "[1, 3–5, 9, 10]");
  assert.equal(markerText([]), "[?]");
});

test("numbering follows slides, then position, then reading order", () => {
  const boxes = [
    { slide: 1, top: 100, left: 0, text: "Later [?] and [?]", clusters: [["C"], ["A"]] },
    { slide: 0, top: 300, left: 0, text: "Lower box [?]", clusters: [["B"]] },
    { slide: 0, top: 50, left: 0, text: "Top [?] then [?]", clusters: [["A"], ["A", "B"]] },
  ];
  const r = numberDeck(boxes);
  assert.deepEqual(r.order, ["A", "B", "C"]);
  assert.deepEqual(r.perSlide, { 0: ["A", "B"], 1: ["C", "A"] });
  const byBox = (i) => r.edits.filter((e) => e.box === i).map((e) => e.text);
  assert.deepEqual(byBox(2), ["[1, 2]", "[1]"]);           // last marker first
  assert.deepEqual(byBox(1), ["[2]"]);
  assert.deepEqual(byBox(0), ["[1]", "[3]"]);
  const e = r.edits.find((x) => x.box === 2 && x.text === "[1]");
  assert.equal(boxes[2].text.substr(e.index, e.length), "[?]");
  assert.deepEqual(r.mismatches, []);
});

test("a marker deleted by hand is noticed", () => {
  const r = numberDeck([{ slide: 0, top: 0, left: 0, text: "Only one [?] left", clusters: [["A"], ["B"]] }]);
  assert.deepEqual(r.mismatches, [{ box: 0, slide: 0, markers: 1, stored: 2 }]);
  assert.deepEqual(r.order, ["A"]);
});

test("links open the paper and carry the IDs", () => {
  const items = { A: { DOI: "10.1021/acs.est.0c1" }, B: { URL: "https://example.org/x#y" }, C: {} };
  assert.equal(linkFor(["A", "B"], items), "https://doi.org/10.1021/acs.est.0c1#florilegium=A,B");
  assert.equal(linkFor(["C", "B"], items), "https://example.org/x#florilegium=C,B");
  assert.ok(linkFor(["C"], items).endsWith("/Florilegium-Office/#florilegium=C"));
  assert.deepEqual(idsFromLink(linkFor(["A", "B"], items)), ["A", "B"]);
  assert.deepEqual(idsFromLink("https://doi.org/10.1/x"), []);
});

test("numbered lines keep the deck's numbers", () => {
  const number = { A: 2, B: 1 };
  assert.deepEqual(numberedLines(["A", "B"], number, { A: "(1) Kim, J. Title.", B: "Lee 2020" }, { numeric: true }),
    ["[1] Lee 2020", "[2] Kim, J. Title."]);
  assert.deepEqual(numberedLines(["A"], number, {}), ["[2] (not in this file: insert it again from Florilegium)"]);
});

test("style info from the XML", () => {
  const acs = styleInfo(read("./fixtures/american-chemical-society.csl"));
  assert.equal(acs.numeric, true);
  const nature = styleInfo(read("./fixtures/nature.csl"));
  assert.equal(nature.default_locale, "en-GB");
  assert.equal(styleInfo(read("../styles/slide-short.csl")).title, "Florilegium slide footer (short)");
});

const ITEMS = {
  R1: { type: "article-journal", title: "Adsorption of PFAS on activated carbon", "container-title": "Water Research",
        "container-title-short": "Water Res.", volume: "175", page: "115678", issued: { "date-parts": [[2020]] },
        author: [{ family: "Kim", given: "Ji-woo" }, { family: "Lee", given: "Min" }, { family: "Park", given: "S." }] },
  R2: { type: "article-journal", title: "Polymer gels", "container-title": "Macromolecules",
        issued: { "date-parts": [[2022]] }, author: [{ family: "Smith", given: "A." }, { family: "Jones", given: "B." }] },
  R3: { type: "report", title: "Guidelines for PFAS remediation", publisher: "LIFE SOuRCE",
        issued: { "date-parts": [[2026]] }, author: [{ family: "Enell", given: "Anja" }] },
};
const locales = { "en-US": read("../vendor/locales-en-US.xml") };

test("slide footers in the short style", () => {
  const f = makeFormatter(read("../styles/slide-short.csl"), { locales });
  const e = f.entries(["R1", "R2", "R3", "MISSING"], ITEMS);
  assert.equal(e.R1, "Kim et al., Water Res. 2020, 175, 115678");
  assert.equal(e.R2, "Smith and Jones, Macromolecules 2022");
  assert.equal(e.R3, "Enell, Guidelines for PFAS remediation 2026");
  assert.equal(e.MISSING, undefined);
});

test("a reference for which the short style prints nothing shows its address, and all others keep their own text", () => {
  const f = makeFormatter(read("../styles/slide-short.csl"), { locales });
  const items = { R1: ITEMS.R1, DOI: { type: "webpage", DOI: "10.1000/xyz" }, R2: ITEMS.R2, URL: { type: "webpage", URL: "https://example.org/a_b" }, R3: ITEMS.R3, NONE: { type: "webpage" } };
  const ids = Object.keys(items);
  const e = f.entries(ids, items);
  assert.deepEqual(e, { R1: "Kim et al., Water Res. 2020, 175, 115678", DOI: "https://doi.org/10.1000/xyz", R2: "Smith and Jones, Macromolecules 2022",
    URL: "https://example.org/a_b", R3: "Enell, Guidelines for PFAS remediation 2026", NONE: "(a reference without authors, title or address)" });
  assert.deepEqual(f.order(ids, items), ids);
  assert.deepEqual(Object.values(f.rich(ids, items)).map((pieces) => pieces.map((p) => p.t).join("").trim()), Object.values(e));
});

test("an article with nothing but a year and an address shows the address too: at the foot of a slide the year is bold there", () => {
  const f = makeFormatter(read("../styles/slide-short.csl"), { locales });
  const items = { Y: { type: "article-journal", issued: { "date-parts": [[2020]] }, DOI: "10.1000/xyz" }, R1: ITEMS.R1 };
  assert.equal(f.entries(["Y"], items).Y, "2020 https://doi.org/10.1000/xyz");
  assert.deepEqual(f.rich(["Y"], items).Y, [{ t: "2020", bold: true }, { t: " https://doi.org/10.1000/xyz" }]);
});

test("a paper whose title or author is just a number: the short style says it once, and with it the address", () => {
  const f = makeFormatter(read("../styles/slide-short.csl"), { locales });
  const items = { T: { type: "report", title: "19940012069" }, D: { type: "article-journal", title: "<i>1984</i>", DOI: "10.1000/xyz" }, A: { type: "webpage", author: [{ literal: "007" }], title: "007" },
    Y: { type: "report", title: "1984", issued: { "date-parts": [[2020]] }, URL: "https://example.org" }, Q: { type: "webpage", title: "???" }, P: { type: "webpage", title: "???", page: "12" } };
  const texts = { T: "19940012069", D: "1984 https://doi.org/10.1000/xyz", A: "007, 007", Y: "1984 2020", Q: "???", P: "???, 12" };
  assert.deepEqual(f.entries(Object.keys(items), items), texts);
  assert.deepEqual(Object.values(f.rich(Object.keys(items), items)).map((pieces) => pieces.map((p) => p.t).join("").trim()), Object.values(texts));
  assert.deepEqual(f.rich(["T"], items).T, [{ t: "19940012069", italic: true }]);
});

test("a letter that APA cites in the text only has a name in the list, and a number with nothing behind it gets what the reference has", () => {
  const items = { A: { ...ITEMS.R1 }, L: { type: "personal_communication", author: [{ family: "Moss", given: "E." }], issued: { "date-parts": [[2021]] } },
    K: { type: "personal_communication", title: "Letter about <i>gels</i>", author: ["Kim", "Lee", "Roy"].map((family) => ({ family })), issued: { literal: "2020a" } }, P: { type: "webpage", DOI: "10.1000/xyz" } };
  const apa = makeFormatter(read("./fixtures/apa.csl"), { locales }).entries(Object.keys(items), items);
  assert.deepEqual([apa.L, apa.K], ["Moss 2021", "Kim et al. 2020a. Letter about gels"]);
  const nature = makeFormatter(read("./fixtures/nature.csl").replace(/<macro name="access">[\s\S]*?<\/macro>/, '<macro name="access"><text value=""/></macro>'), { locales });
  assert.equal(nature.entries(["P"], items).P, "1. https://doi.org/10.1000/xyz");
  assert.equal(nature.rich(["P"], items).P.map((p) => p.t).join("").trim(), "1. https://doi.org/10.1000/xyz");
});

test("a numbered style formats in the deck's order, without needing Florilegium", () => {
  const f = makeFormatter(read("./fixtures/american-chemical-society.csl"), { locales });
  const e = f.entries(["R2", "R1"], ITEMS);
  assert.match(e.R2, /Smith, A\.; Jones, B\. Polymer Gels\. Macromolecules 2022/);
  const lines = numberedLines(["R1", "R2"], { R2: 1, R1: 2 }, e, { numeric: true });
  assert.match(lines[0], /^\[1\] Smith/);
  assert.match(lines[1], /^\[2\] Kim, J\.; Lee, M\.; Park, S\./);
});

test("a style in British English falls back to US English when only that locale is there", () => {
  const f = makeFormatter(read("./fixtures/nature.csl"), { locales });
  assert.match(f.entries(["R1"], ITEMS).R1, /^1\. Kim, J\., Lee, M\. & Park, S\. .* \(2020\)\.$/);
});

// ------------------------------------------------------------------ talking to Florilegium
const json = (body, status = 200) => Promise.resolve({ ok: status < 400, status, json: async () => body });

test("library calls go to the right paths", async () => {
  const seen = [];
  const fetchImpl = (url) => {
    seen.push(url);
    if (url.includes("/api/search")) return json({ results: [{ id: "R1", title: "T", creator: "Kim", year: 2020 }] });
    if (url.includes("/api/items")) return json({ items: [{ id: "R1" }], missing: [], in_trash: [] });
    return json({ error: "nope" }, 403);
  };
  const base = "https://127.0.0.1:23121";
  assert.equal((await library.search(base, "pfas gac", 10, { fetchImpl }))[0].id, "R1");
  assert.equal((await library.items(base, ["R1", "R 2"], { fetchImpl })).items.length, 1);
  assert.deepEqual(seen, [`${base}/api/search?q=pfas%20gac&limit=10`, `${base}/api/items?ids=R1,R%202`]);
  await assert.rejects(library.styles(base, { fetchImpl }), /Florilegium: nope/);
  assert.deepEqual(describe({ title: "T", creator: "Kim", year: 2020, container: "Water Research" }),
    { title: "T", line: "Kim (2020) · Water Research" });
});

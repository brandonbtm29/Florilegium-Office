// The slide style "Paper titles at the foot": its two CSL files, titles cut to one line, and the References slide
// (powerpoint/slide-styles.js, shared/fit.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { makeFormatter } from "../shared/cite.js";
import { plain, tidy } from "../shared/rich.js";
import { widthOf, lineCount, slicePieces, titlePlace, withoutTitles, cutTitle } from "../shared/fit.js";
import { SLIDE_STYLES, slideStyle, footEntries, footPlace, addressOf, listPapers, listHeight, listPages, listText } from "../powerpoint/slide-styles.js";
import { readFoot, writeFoot } from "../shared/foot.js";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const TITLES = slideStyle("slide-titles");
const csl = (part) => new URL(part.csl, new URL("../powerpoint/", import.meta.url));
const FOOT = makeFormatter(readFileSync(csl(TITLES.foot), "utf8"), { locales });
const LIST = makeFormatter(readFileSync(csl(TITLES.list), "utf8"), { locales });

const people = (...names) => names.map((n) => { const [family, given] = n.split(", "); return given ? { family, given } : { literal: family }; });
const year = (y) => ({ "date-parts": [[y]] });
const ITEMS = {
  journal: { type: "article-journal", title: "Sorption of CO<sub>2</sub> on carbon", author: people("Kim, Jae H.", "Lee, M.", "Park, S."),
    "container-title": "Water Research", "container-title-short": "Water Res.", volume: "175", issue: "3", page: "1739-58", issued: year(2020), DOI: "10.1000/a1" },
  four: { type: "article-journal", title: "Four people.", author: people("Aa, A.", "Bb, B.", "Cc, C.", "Dd, D."), "container-title": "Matter", volume: "1", page: "1", issued: year(2015) },
  question: { type: "article-journal", title: "Is it a pore?", author: people("Foo, K.", "Ham, B."), "container-title": "Matter", volume: "1", number: "115678", issued: year(2010) },
  book: { type: "book", title: "Principles of Sorption", author: people("Odin, G."), edition: "4", publisher: "Example Press", issued: year(2004), URL: "https://example.org/book" },
  edited: { type: "book", title: "Handbook of Pores", editor: people("Smith, J.", "Doe, K."), publisher: "Example Press", issued: year(2001) },
  chapter: { type: "chapter", title: "Zeolites", author: people("van der Berg, Jan"), "container-title": "Handbook of Pores", publisher: "Example Press", page: "1-20", issued: year(2001) },
  thesis: { type: "thesis", title: "Porous networks", author: people("Smith, Anna"), genre: "Ph.D. Thesis", publisher: "University of Examples", issued: year(2019), URL: "https://example.org/thesis/" },
  report: { type: "report", title: "Salt in water", author: people("Example Agency"), number: "EA-1", genre: "Technical Report", publisher: "Example Agency", issued: year(2024) },
  page: { type: "webpage", title: "A page without a name", URL: "https://example.org/x" },
  patent: { type: "patent", title: "Sorbent", author: people("Doe, K."), number: "US 1234567", issued: year(1999) },
  preprint: { type: "article", title: "A preprint", author: people("Doe, K."), publisher: "ExampleRxiv", issued: year(2023) },
};
const IDS = Object.keys(ITEMS);
const text = (formatter, id) => plain(tidy(formatter.rich([id], ITEMS)[id]));

test("every slide style's files are there, and say author and year", () => {
  assert.equal(new Set(SLIDE_STYLES.map((s) => s.id)).size, SLIDE_STYLES.length);
  for (const s of SLIDE_STYLES) for (const part of [s.foot, s.list]) assert.ok(existsSync(csl(part)), part.csl);
  assert.equal(slideStyle("nothing"), null);
});

test("the line at the foot, for every kind of paper", () => {
  const want = {
    journal: "Kim, J. H. et al. Sorption of CO2 on carbon. Water Res. 2020, 175, 1739–1758",
    four: "Aa, A. et al. Four people. Matter 2015, 1, 1",
    question: "Foo, K.; Ham, B. Is it a pore? Matter 2010, 1, 115678",
    book: "Odin, G. Principles of Sorption, 4th ed.; Example Press, 2004",
    edited: "Smith, J.; Doe, K., Eds. Handbook of Pores; Example Press, 2001",
    chapter: "van der Berg, J. Zeolites. In Handbook of Pores; Example Press, 2001; pp 1–20",
    thesis: "Smith, A. Porous networks. Ph.D. Thesis, University of Examples, 2019",
    report: "Example Agency. Salt in water; Technical Report EA-1; Example Agency, 2024",
    page: "A page without a name.",
    patent: "Doe, K. Sorbent. US 1234567, 1999",
    preprint: "Doe, K. A preprint. ExampleRxiv, 2023",
  };
  for (const id of IDS) assert.equal(text(FOOT, id), want[id]);
  const looks = tidy(FOOT.rich(["journal"], ITEMS).journal);
  assert.deepEqual(looks.filter((p) => p.italic).map((p) => p.t), ["Water Res.", "175"]);
  assert.deepEqual(looks.filter((p) => p.bold).map((p) => p.t), ["2020"]);
  assert.deepEqual(looks.filter((p) => p.sub).map((p) => p.t), ["2"]);
});

test("what tells two works apart is there: a book's volume, a meeting, a version, an issue without a volume", () => {
  const items = {
    a: { type: "book", title: "Principles", author: people("Odin, G."), publisher: "Example Press", volume: "2", issued: year(2004) },
    b: { type: "speech", title: "Sorption of dyes", author: people("Kim, J."), "event-title": "259th Example Meeting", genre: "Oral presentation", issued: year(2020) },
    c: { type: "software", title: "PoreCalc", author: people("Kim, J."), version: "3.1", publisher: "Example Labs", issued: year(2020) },
    d: { type: "article-journal", title: "Sorption", author: people("Kim, J."), "container-title": "Matter", issue: "4", page: "12-15", issued: year(2020) },
  };
  for (const f of [FOOT, LIST]) {
    const got = f.rich(Object.keys(items), items);
    assert.deepEqual(Object.keys(items).map((id) => plain(tidy(got[id]))), [
      "Odin, G. Principles; Example Press, 2004; Vol. 2",
      "Kim, J. Sorption of dyes. 259th Example Meeting, Oral presentation, 2020",
      "Kim, J. PoreCalc. version 3.1, Example Labs, 2020",
      "Kim, J. Sorption. Matter 2020, No. 4, 12–15",
    ]);
  }
});

test("a reference with nothing to print shows its address, or says so", () => {
  const items = { u: { type: "webpage", URL: "https://example.org/tool" }, n: { type: "book" } };
  const empty = { rich: (ids) => Object.fromEntries(ids.map((id) => [id, []])) };
  const entry = footEntries(["u", "n"], items, empty, { width: 800, size: 12 });
  assert.deepEqual([plain(entry("u")), plain(entry("n"))], ["example.org/tool", "Reference without a title"]);
  const papers = listPapers(["u", "n"], { u: [], n: [] }, items, TITLES.list);
  assert.deepEqual(papers.map((p) => p.lines.map((l) => plain(l.pieces))), [["example.org/tool"], ["Reference without a title"]]);
});

test("the list: up to three authors, by name, a paper without a name by its title", () => {
  assert.match(text(LIST, "journal"), /^Kim, J\. H\.; Lee, M\.; Park, S\. Sorption/);
  assert.match(text(LIST, "four"), /^Aa, A\. et al\. Four/);
  for (const id of IDS.filter((x) => x !== "journal")) assert.equal(text(LIST, id), text(FOOT, id), id);
  assert.deepEqual(LIST.order(IDS, ITEMS), ["page", "four", "chapter", "patent", "preprint", "report", "question", "journal", "book", "thesis", "edited"]);
});

test("the two files are alike but for the number of authors and the order", () => {
  const body = (part) => readFileSync(csl(part), "utf8").replace(/<!--[\s\S]*?-->|<info>[\s\S]*?<\/info>|\s*<sort>[\s\S]*?<\/sort>|\s*<macro name="first">[\s\S]*?<\/macro>/g, "")
    .replace(/(<name name-as-sort-order="all"[^>]*et-al-min=)"\d"/, "$1");
  assert.equal(body(TITLES.foot), body(TITLES.list));
});

test("widths: about what the fonts measure", () => {
  const line = "Kim, J. et al. Sorption of organic dyes on activated carbon. Water Res. 2020";
  const at = (font) => widthOf(line, { size: 12, font });
  // Measured with the fonts Carlito and Liberation Sans at 12 pt.
  assert.ok(Math.abs(at("Calibri") - 362.9) < 362.9 * 0.012, String(at("Calibri")));
  assert.ok(Math.abs(at("Arial") - 403.1) < 403.1 * 0.012, String(at("Arial")));
  assert.ok(at("Aptos") > at("Arial") && at("") === at("Aptos") && at("Verdana") > at("Aptos"));
  assert.equal(widthOf("é", { size: 10, font: "Arial" }), widthOf("e", { size: 10, font: "Arial" }));
  assert.equal(widthOf("\u200B", { size: 10 }), 0);
  assert.ok(widthOf([{ t: "2", sub: true }], { size: 10 }) < widthOf("2", { size: 10 }));
});

test("lines in a box", () => {
  const look = { size: 10, font: "Arial" };
  const word = widthOf("water", look);
  const space = widthOf(" ", look);
  assert.equal(lineCount("water water water", 3 * word + 2 * space + 0.1, look), 1);
  assert.equal(lineCount("water water water", 3 * word + 2 * space - 0.1, look), 2);
  assert.equal(lineCount("water water water", word + 0.1, look), 3);
  assert.equal(lineCount([{ t: "wat" }, { t: "er", bold: true }, { t: " water" }], 2 * word + space + 1, look), 1, "a word in two looks");
  assert.equal(lineCount("", 10, look), 1);
});

test("a word longer than the line goes on to the next", () => {
  const look = { size: 12, font: "Calibri" };
  const w = widthOf("x".repeat(100), look);
  assert.equal(lineCount("x".repeat(100), w / 2.5, look), 3);
  assert.equal(lineCount(`see ${"x".repeat(100)} there`, w / 2.5, look), 4);
  assert.equal(lineCount("x".repeat(100), 0, look), 1);
});

test("arrows are wide, and small digits that are characters of their own are narrow", () => {
  const look = { size: 1000, font: "Arial" };
  assert.equal(Math.round(widthOf("→", look)), 1000);
  assert.ok(Math.abs(widthOf("CO₂", look) - widthOf([{ t: "CO" }, { t: "2", sub: true }], look)) < 1);
});

test("where the title is, also when it ends the sentence itself", () => {
  const held = FOOT.rich(IDS, withoutTitles(ITEMS));
  const titles = Object.fromEntries(IDS.map((id) => {
    const line = tidy(FOOT.rich(IDS, ITEMS)[id]);
    const place = titlePlace(line, tidy(held[id]));
    return [id, place && plain(line).slice(...place)];
  }));
  for (const id of IDS) assert.equal(titles[id].replace(/\.$/, ""), ITEMS[id].title.replace(/<[^>]*>/g, "").replace(/\.$/, ""), id);
  assert.equal(titlePlace([{ t: "Kim. Alpha. Water" }], [{ t: "Lee. \uE012. Water" }]), null);
  assert.equal(titlePlace([{ t: "Kim" }], [{ t: "Kim" }]), null);
});

test("a long title is cut at a word, and the looks stay where they were", () => {
  const items = { L: { ...ITEMS.journal, title: "Sorption of H<sub>2</sub>O and other small molecules (a review) on activated carbon from wood" } };
  const look = { size: 12, font: "Calibri" };
  const entry = footEntries(["L"], items, FOOT, { width: 500, ...look });
  const line = entry("L");
  assert.equal(plain(line), "Kim, J. H. et al. Sorption of H2O and other small molecules… Water Res. 2020, 175, 1739–1758");
  assert.deepEqual(line.filter((p) => p.sub || p.bold || p.italic).map((p) => p.t), ["2", "Water Res.", "2020", "175"]);
  assert.ok(widthOf(line, look) <= 500 - 14.4);
  const whole = plain(tidy(FOOT.rich(["L"], items).L));
  assert.equal(plain(footEntries(["L"], items, FOOT, { width: 900, ...look })("L")), whole, "there is room");
  assert.equal(plain(entry("L", null)), whole, "it shares its line with another paper");
  assert.equal(plain(footEntries(["L"], items, FOOT, { width: 200, ...look })("L")), whole, "too narrow for one line anyway");
  assert.ok(plain(entry("L", "Figure from: ")).length < plain(line).length, "the person's words take their room");
  assert.equal(entry("X"), null);
  // A bracket or a comma never stands before the dots.
  for (let width = 300; width < 640; width += 7) assert.doesNotMatch(plain(footEntries(["L"], items, FOOT, { width, ...look })("L")), /[\s(,.–-]…| (and|on|from)…/);
});

test("cutting leaves a book's edition and publisher", () => {
  const items = { B: { ...ITEMS.book, title: "Principles of Sorption for Engineers, Chemists and Everyone Else" } };
  const line = footEntries(["B"], items, FOOT, { width: 380, size: 12, font: "Calibri" })("B");
  assert.match(plain(line), /^Odin, G\. Principles of Sorption…, 4th ed\.; Example Press, 2004$/);
});

test("cutTitle leaves a line that fits as it is", () => {
  const line = [{ t: "Kim. Alpha beta. Water" }];
  assert.equal(cutTitle(line, [5, 15], 1000, { size: 12 }), line);
  assert.deepEqual(slicePieces([{ t: "ab" }, { t: "cd", bold: true }], 1, 3), [{ t: "b" }, { t: "c", bold: true }]);
});

test("the box at the foot is on the slide, and more lines grow it upward", () => {
  for (const slide of [{ width: 960, height: 540 }, { width: 720, height: 540 }]) {
    const [one, four] = [1, 4].map((n) => footPlace(TITLES, slide, n));
    assert.equal(one.top + one.height, four.top + four.height);
    assert.ok(four.top + four.height <= slide.height && four.left + four.width <= slide.width && four.top < one.top);
  }
});

test("where a paper is found", () => {
  assert.equal(addressOf({ type: "article-journal", DOI: "https://doi.org/10.1000/A1" }), "doi.org/10.1000/A1");
  assert.equal(addressOf({ type: "article-journal", DOI: " doi: 10.1000/a1" }), "doi.org/10.1000/a1");
  for (const typed of ["doi.org/10.1000/a1", "www.doi.org/10.1000/a1", "DOI 10.1000/a1"]) assert.equal(addressOf({ type: "book", DOI: typed }), "doi.org/10.1000/a1");
  assert.equal(addressOf(ITEMS.thesis), "example.org/thesis");
  for (const it of [ITEMS.book, ITEMS.four, {}, null]) assert.equal(addressOf(it), "");
});

test("the References slide: a line for the address, a small line between papers", () => {
  const papers = listPapers(["journal", "book", "thesis"], LIST.rich(IDS, ITEMS), ITEMS, TITLES.list);
  const { text: all, runs, sizes } = listText(papers, TITLES.list);
  assert.deepEqual(all.split("\n").map((l) => l.slice(0, 20)), ["Kim, J. H.; Lee, M.;", "doi.org/10.1000/a1", "\u00A0", "Odin, G. Principles ", "\u00A0", "Smith, A. Porous net", "example.org/thesis"]);
  assert.deepEqual(sizes.map((x) => [all.substr(x.start, x.length), x.size, x.color]), [
    ["doi.org/10.1000/a1\n", 12, "#767676"], ["\u00A0\n", 6, undefined], ["\u00A0\n", 6, undefined], ["example.org/thesis", 12, "#767676"]]);
  assert.deepEqual(runs.filter((r) => r.bold).map((r) => all.substr(r.start, r.length)), ["2020"]);
  assert.deepEqual(listText([], TITLES.list), { text: "", runs: [], sizes: [] });
});

test("papers whose data is missing stand at the end of the list, with the line they have on their slide", () => {
  const papers = listPapers(["gone", "book", "lost"], LIST.rich(IDS, ITEMS), ITEMS, TITLES.list, { gone: "Kim, J. A line. Matter 2020" });
  assert.deepEqual(papers.map((p) => p.id), ["book", "gone", "lost"]);
  assert.deepEqual(papers.slice(1).map((p) => plain(p.lines[0].pieces)), ["Kim, J. A line. Matter 2020", "(not in this file: insert it again from Florilegium)"]);
});

test("a long list goes on to a second slide, whole papers only", () => {
  const items = Object.fromEntries(Array.from({ length: 73 }, (_x, i) => [`N${i}`, { ...ITEMS.journal, title: `Sorption of dye ${i} on carbon and on other things, some of them quite long to write`, DOI: `10.1000/n${i}` }]));
  const ids = Object.keys(items);
  const papers = listPapers(ids, LIST.rich(ids, items), items, TITLES.list);
  const box = { width: 876, height: 380, font: "Calibri" };
  const pages = listPages(papers, box, TITLES.list);
  assert.deepEqual(pages.flat().map((p) => p.id), ids);
  assert.ok(pages.length > 1 && pages.every((p) => p.length && listHeight(p, box, TITLES.list) <= box.height));
  assert.ok(pages.slice(0, -1).every((p, k) => listHeight([...p, pages[k + 1][0]], box, TITLES.list) > box.height), "no slide is left half empty");
  // A paper too long for a slide still gets one, and nothing gives one empty page: the heading alone.
  assert.deepEqual(listPages(papers.slice(0, 2), { width: 60, height: 40 }, TITLES.list).map((p) => p.length), [1, 1]);
  assert.deepEqual(listPages([], box, TITLES.list), [[]]);
  // The list of a citation style, one line for each paper and no gaps, is split the same way.
  const plainList = { size: 12 };
  const acs = makeFormatter(read("./fixtures/american-chemical-society.csl"), { locales });
  const all = listPages(listPapers(ids, acs.rich(ids, items), items, plainList), box, plainList);
  assert.equal(all.flat().length, 73);
  assert.ok(all.every((p) => listHeight(p, box, plainList) <= box.height));
  assert.deepEqual(listText(all[0], plainList).sizes, []);
});

test("from the library to the box at the foot, and back", () => {
  const entry = footEntries(IDS, ITEMS, FOOT, { width: footPlace(TITLES, { width: 960, height: 540 }, 3).width, size: 12, font: "Calibri" });
  const first = writeFoot("", readFoot("", []), { add: ["journal", "book", "page"], entry });
  assert.equal(first.text.split("\n").length, 3);
  const again = writeFoot(first.text.replaceAll("\n", "\r"), readFoot(first.text.replaceAll("\n", "\r"), first.lines), { entry });
  assert.deepEqual([again.edits, again.repairs], [[], []]);
});

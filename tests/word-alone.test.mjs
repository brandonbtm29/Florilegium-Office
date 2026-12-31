// The text of a citation that is written by itself while the others wait for Update (word/alone.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { writeAlone } from "../word/alone.js";
import { makeDocumentFormatter } from "../word/cite.js";
import { planRefresh } from "../word/plan.js";
import { plainText, rtfRuns } from "../word/richtext.js";
import { leaveOutYear } from "../word/shown.js";
import { ITEM_URI, citationCode, newCitation, parseCitation } from "../word/zotero.js";

const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const styled = (id, xml = read(`fixtures/${id}.csl`)) => makeDocumentFormatter({ id, xml }, { locales });
const [apa, nature, acs] = ["apa", "nature", "american-chemical-society"].map((id) => styled(id));
// Numbered by the names of the authors, as some styles do.
const byName = styled("by-name", read("fixtures/nature.csl").replace(/<bibliography([^>]*)>/, '<bibliography$1><sort><key variable="author"/></sort>'));
const withPages = styled("pages", `<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0"><info><title>T</title><id>t</id><updated>
  2020-01-01T00:00:00+00:00</updated></info><citation><sort><key variable="citation-number"/></sort><layout prefix="[" suffix="]" delimiter="; ">
  <text variable="citation-number"/><group prefix=", "><label variable="locator" form="short" suffix=" "/><text variable="locator"/></group></layout></citation>
  <bibliography><layout><text variable="citation-number" suffix=". "/><text variable="title"/></layout></bibliography></style>`);
// The papers are named by their first author: Z(orn), M(ann), A(bel), K(im), B(eck).
const NAMES = { Z: "Zorn", M: "Mann", A: "Abel", K: "Kim", B: "Beck", C: "Cole" };
const ids = Object.fromEntries(Object.keys(NAMES).map((k) => [k, `R${k}ABCD2222`]));
const papers = Object.fromEntries(Object.entries(NAMES).map(([k, family]) => [k, { id: ids[k], type: "article-journal", title: `Paper ${k}`,
  author: [{ family, given: "Q." }], "container-title": "Journal", issued: { "date-parts": [[2004]] } }]));
const cite = (keys, more = {}) => {
  const data = newCitation([...keys].map((k) => ({ id: ids[k], uris: [ITEM_URI + ids[k]], itemData: papers[k] })));
  Object.assign(data.citationItems[0], more);
  return data;
};

const numberOf = (runs) => (/\d+/.exec(plainText(runs)) || [])[0];

// A citation with the text it shows.
const as = (keys, text, more) => {
  const data = cite(keys, more);
  data.properties.plainCitation = text;
  return { raw: citationCode(data), text, noteIndex: 0 };
};

// A document: its citations and the text of its list, as Word shows them.
function document(formatter, ...all) {
  const doc = {
    citations: [], lists: [],
    update() {
      const plan = planRefresh({ citations: doc.citations, lists: doc.lists, formatter });
      plan.citations.forEach((w) => { doc.citations[w.index] = { raw: w.code || doc.citations[w.index].raw, text: w.text, noteIndex: 0 }; });
      plan.lists.forEach((w) => { doc.lists[w.index].text = w.text; });
    },
    put(at, data) {
      const runs = writeAlone(data, { ...doc, formatter });
      doc.citations.splice(at, 0, { raw: citationCode(data), text: plainText(runs), noteIndex: 0 });
      return doc.shows();
    },
    shows: () => doc.citations.map((c) => c.text).join(" | "),
  };
  doc.citations = all.map((data) => ({ raw: citationCode(data), text: "[?]", noteIndex: 0 }));
  doc.update();
  return doc;
}

for (const [name, formatter] of [["Nature", nature], ["ACS", acs]]) test(`${name}: a new paper gets the next free number, one that is cited keeps its own`, () => {
  const doc = document(formatter, cite("Z"), cite("M"), cite("A"));
  assert.equal(doc.shows(), "1 | 2 | 3");
  assert.equal(doc.put(0, cite("K")), "4 | 1 | 2 | 3");
  assert.equal(doc.put(2, cite("M")), "4 | 1 | 2 | 2 | 3");
  assert.equal(doc.put(5, cite("ZAB")), "4 | 1 | 2 | 2 | 3 | 1,3,5");
  doc.update();
  assert.equal(doc.shows(), "1 | 2 | 3 | 3 | 4 | 2,4,5");
  assert.equal(doc.put(0, cite("C")), "6 | 1 | 2 | 3 | 3 | 4 | 2,4,5");
});

test("a style that numbers papers by name: the same until Update", () => {
  const doc = document(byName, cite("Z"), cite("M"), cite("A"));
  assert.equal(doc.shows(), "3 | 2 | 1");
  assert.equal(doc.put(0, cite("K")), "4 | 3 | 2 | 1");
  assert.equal(doc.put(4, cite("MB")), "4 | 3 | 2 | 1 | 2,5");
  doc.update();
  assert.equal(doc.shows(), "3 | 5 | 4 | 1 | 2,4");
});

test("a citation was deleted or moved, or Undo took one away: no number is given twice, and all papers keep theirs", () => {
  const doc = document(nature, cite("Z"), cite("M"), cite("A"), cite("K"));
  doc.citations.splice(1, 1);                          // M is gone, and with it the 2
  assert.equal(doc.put(0, cite("B")), "5 | 1 | 3 | 4");
  assert.equal(doc.put(1, cite("A")), "5 | 3 | 1 | 3 | 4");
  doc.citations.reverse();
  assert.equal(doc.put(5, cite("K")), "4 | 3 | 1 | 3 | 5 | 4");
  doc.citations = doc.citations.filter((c) => c.text !== "5");     // the last one, as after an Undo: its number is free again
  assert.equal(doc.put(0, cite("C")), "5 | 4 | 3 | 1 | 3 | 4");
});

test("a paper that was deleted from the text still has its number in the list", () => {
  const doc = document(nature, cite("Z"), cite("M"), cite("A"));
  doc.lists = [{ raw: " ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY ", text: "", noteIndex: 0 }];
  doc.update();
  assert.match(doc.lists[0].text, /^1\.\s.*\n2\.\s.*\n3\./s);
  doc.citations.pop();
  assert.equal(doc.put(0, cite("K")), "4 | 1 | 2");
  assert.equal(doc.put(0, cite("A")), "3 | 4 | 1 | 2");              // and gets it back
});

test("papers that are only cited together: their numbers are told apart", () => {
  const doc = document(nature, cite("ZMA"), cite("MK"), cite("AB"));
  assert.equal(doc.shows(), "1\u20133 | 2,4 | 3,5");
  for (const [k, n] of [["Z", 1], ["M", 2], ["A", 3], ["K", 4], ["B", 5], ["C", 6]]) {
    assert.equal(plainText(writeAlone(cite(k), { ...doc, formatter: nature })), String(n), k);
  }
});

test("several citations together tell which number is whose, where none does alone", () => {
  const doc = document(nature, cite("Z"));
  // As they can be left by adding, moving and deleting: A and M are 5 and 6 in some order, so Z is 4, K is 8.
  doc.citations = [as("KAM", "5,6,8"), as("ZAM", "4\u20136")];
  assert.equal(plainText(writeAlone(cite("K"), { ...doc, formatter: nature })), "8");
  assert.equal(plainText(writeAlone(cite("Z"), { ...doc, formatter: nature })), "4");
  // The list knows, and it goes before the order in the citation.
  doc.citations = [as("MA", "1,2")];
  doc.lists = [{ raw: " ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY ", text: "", noteIndex: 0 }];
  doc.lists[0].text = planRefresh({ citations: [as("A", "1"), as("M", "2")], lists: doc.lists, formatter: nature }).lists[0].text;
  assert.equal(plainText(writeAlone(cite("M"), { ...doc, formatter: nature })), "2");
  // Texts that contradict each other, as after an Update that stopped halfway: the first one counts.
  doc.lists = [];
  doc.citations = [as("MA", "1,2"), as("M", "2"), as("AK", "3,4"), as("KB", "4,5")];
  assert.equal(plainText(writeAlone(cite("A"), { ...doc, formatter: nature })), "1");
  assert.equal(plainText(writeAlone(cite("K"), { ...doc, formatter: nature })), "4");
  assert.equal(plainText(writeAlone(cite("C"), { ...doc, formatter: nature })), "6");
});

for (const [name, acs] of [["ACS", styled("american-chemical-society")], ["a style that prints pages", withPages]]) test(`pages, words in front and behind, and a text the person changed: ${name}`, () => {
  const doc = document(acs, cite("Z", { locator: "12", label: "page" }), cite("M", { prefix: "see also 3 of ", suffix: " (2nd ed.)" }), cite("AK", { locator: "7" }));
  for (const [k, n] of [["Z", 1], ["M", 2], ["A", 3], ["K", 4], ["B", 5]]) {
    assert.equal(numberOf(writeAlone(cite(k), { ...doc, formatter: acs })), String(n), `${k} in ${doc.shows()}`);
  }
  const before = doc.citations;
  doc.citations = [as("MAKB", "[2, p. 4; 3\u20135]", { locator: "4", label: "page" }), as("K", "4"), as("B", "5")];     // page 4
  assert.equal(numberOf(writeAlone(cite("A"), { ...doc, formatter: acs })), "3");
  doc.citations = before;
  doc.citations[0].text = "my own 77";
  assert.equal(numberOf(writeAlone(cite("M"), { ...doc, formatter: acs })), "2");
  assert.equal(numberOf(writeAlone(cite("B"), { ...doc, formatter: acs })), "5");
});

test("an edited citation keeps the numbers of its papers", () => {
  const doc = document(acs, cite("Z"), cite("MA"), cite("K"));
  const data = cite("MA", { locator: "5", label: "page" });
  assert.equal(plainText(writeAlone(data, { ...doc, at: 1, formatter: acs })), "2,3");      // it prints no pages
  assert.equal(plainText(writeAlone(cite("A"), { ...doc, at: 1, formatter: acs })), "3");
});

test("a style with names: as an Update would write it, but no letter for two papers", () => {
  const twin = { ...papers.K, id: "RXABCD2222", title: "Another" };
  const doc = document(apa, cite("K"), cite("Z"));
  const second = newCitation([{ id: twin.id, uris: [ITEM_URI + twin.id], itemData: twin }]);
  assert.equal(doc.put(0, second), "(Kim, 2004b) | (Kim, 2004) | (Zorn, 2004)");
  doc.update();
  assert.equal(doc.shows(), "(Kim, 2004a) | (Kim, 2004b) | (Zorn, 2004)");
  const noYear = leaveOutYear(cite("M"));
  assert.equal(plainText(writeAlone(noYear, { ...doc, formatter: apa })), "(Mann)");
  assert.equal(plainText(rtfRuns(noYear.properties.custom)), "(Mann)");
  assert.equal(plainText(writeAlone(cite("Z", { locator: "3", label: "page" }), { ...doc, at: 2, formatter: apa })), "(Zorn, 2004, p. 3)");
});

test("what it writes is what Update finds right", () => {
  for (const formatter of [apa, nature, acs, byName]) {
    const doc = document(formatter, cite("A"), cite("B"));
    doc.put(2, cite("Z"));                             // behind all others, also by its name
    const { citations } = planRefresh({ citations: doc.citations, formatter });
    assert.deepEqual(citations, []);
  }
});

test("the first citation, and a paper cited twice in one", () => {
  const doc = document(nature);
  assert.equal(plainText(writeAlone(cite("Z"), { ...doc, formatter: nature })), "1");
  assert.equal(plainText(writeAlone(cite("ZMA"), { ...doc, formatter: nature })), "1\u20133");
  assert.equal(plainText(writeAlone(cite("ZZ"), { ...doc, formatter: nature })), "1,1");     // as in an Update
});

// ------------------------------------------------------------------ found by a second look at it
const HEAD = `<info><title>T</title><id>t</id><updated>2020-01-01T00:00:00+00:00</updated></info>`;
const own = (citation, bibliography, more = "") => styled("own", `<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0"${more}>${HEAD}
  ${citation}<bibliography>${bibliography}</bibliography></style>`);
const PAGES = '<group prefix=", "><label variable="locator" form="short" suffix=" "/><text variable="locator"/></group>';
const NUMBERED = '<layout><text variable="citation-number" suffix=". "/><text variable="title"/></layout>';
const numbered = (number, layout = 'delimiter=", "', list = NUMBERED, more = "", attributes = "") => own(`<citation collapse="citation-number"${attributes}>
  <sort><key variable="citation-number"/></sort><layout ${layout}>${number}</layout></citation>`, list, more);
const LIST = { raw: " ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY ", text: "", noteIndex: 0 };
const withList = (doc) => { doc.lists = [{ ...LIST }]; doc.update(); return doc; };
const textOf = (doc, formatter, keys, more) => plainText(writeAlone(cite(keys, more), { ...doc, formatter }));

test("a range of numbers that have brackets or a letter of their own", () => {
  const brackets = numbered(`<group prefix="[" suffix="]"><text variable="citation-number"/>${PAGES}</group>`);
  const doc = document(brackets, cite("ZMA"), cite("K"));
  assert.equal(doc.shows(), "[1]\u2013[3] | [4]");
  assert.deepEqual([..."ZMAKB"].map((k) => textOf(doc, brackets, k)), ["[1]", "[2]", "[3]", "[4]", "[5]"]);
  assert.equal(plainText(writeAlone(cite("ZMA", { locator: "5", label: "page" }), { ...doc, at: 0, formatter: brackets })), "[1, p. 5], [2], [3]");
  const letter = numbered('<text variable="citation-number" prefix="S"/>', "", '<layout><text variable="citation-number" prefix="[S" suffix="] "/><text variable="title"/></layout>');
  const si = withList(document(letter, cite("ZMA"), cite("K")));
  assert.equal(si.shows(), "S1\u2013S3 | S4");
  assert.equal(textOf(si, letter, "M"), "S2");
  si.citations.pop();                                  // K is only in the list now
  assert.deepEqual([textOf(si, letter, "B"), textOf(si, letter, "K")], ["S5", "S4"]);
});

test("a page or a year among digits is no number of a paper", () => {
  const doc = document(nature, cite("Z", { suffix: " (245)" }), cite("M"));
  assert.equal(doc.shows(), "1 (245) | 2");
  assert.equal(textOf(doc, nature, "A"), "3");
  doc.citations[1] = { ...doc.citations[1], text: "(2020)" };          // typed over it
  assert.equal(textOf(doc, nature, "A"), "3");
  doc.citations[0] = { ...doc.citations[0], text: "(20200101123)" };
  assert.equal(textOf(doc, nature, "A"), "3");
  const bare = numbered('<text variable="citation-number"/><text variable="locator" prefix=", "/>', 'prefix="[" suffix="]" delimiter=", "');
  const pages = document(bare, cite("Z", { locator: "245", label: "page" }), cite("M"));
  assert.equal(pages.shows(), "[1, 245] | [2]");
  assert.equal(textOf(pages, bare, "A"), "[3]");
});

test("pages that a style shortens or completes", () => {
  for (const [format, typed, shown] of [["minimal", "123-127", "123\u20137"], ["chicago", "1123-1127", "1123\u201327"], ["expanded", "123-7", "123\u2013127"]]) {
    const formatter = numbered(`<text variable="citation-number"/>${PAGES}`, 'prefix="[" suffix="]" delimiter="; "', NUMBERED, ` page-range-format="${format}"`);
    const doc = document(formatter, cite("Z"), cite("M", { locator: typed, label: "page" }));
    assert.equal(doc.shows(), `[1] | [2, pp. ${shown}]`);
    assert.deepEqual([textOf(doc, formatter, "M"), textOf(doc, formatter, "A")], ["[2]", "[3]"], format);
  }
});

test("a sentence pasted from another document: a number stands for one paper only", () => {
  const doc = withList(document(nature, cite("Z"), cite("M"), cite("A")));
  doc.citations.unshift(as("K", "1"));                 // it was 1 there; here Z is 1, and the list says so
  assert.equal(textOf(doc, nature, "Z"), "1");
  assert.equal(textOf(doc, nature, "K"), "5");         // four papers are cited
  assert.equal(textOf(doc, nature, "ZK"), "1,5");
  doc.citations.push(as("K", "4"));                    // it is cited here too
  assert.equal(textOf(doc, nature, "ZK"), "1,4");
  doc.lists = [];
  assert.equal(textOf(doc, nature, "ZK"), "1,4");
});

test("a citation that contradicts hundreds of others takes no longer", () => {
  const name = (k) => `R${"ABCDEFGHJKLMNPQRSTUVWXYZ"[k % 24]}${"ABCDEFGHJKLMNPQRSTUVWXYZ"[Math.floor(k / 24)]}CD2222`;
  const group = (ks, text) => {
    const data = newCitation(ks.map((k) => ({ id: name(k), uris: [ITEM_URI + name(k)], itemData: { ...papers.K, id: name(k), title: `Paper ${k}` } })));
    data.properties.plainCitation = text;
    return { raw: citationCode(data), text, noteIndex: 0 };
  };
  const citations = Array.from({ length: 500 }, (_, i) => [i, (i + 1) % 500, (i + 7) % 500].sort((a, b) => a - b)).map((ks) => group(ks, ks.map((k) => k + 1).join()));
  citations.splice(250, 0, group([3, 4], "1,2"));
  const start = performance.now();
  assert.equal(plainText(writeAlone(parseCitation(group([3, 40], "").raw).data, { citations, formatter: nature })), "4,41");
  const took = performance.now() - start;
  assert.ok(took < 6000, `${Math.round(took)} ms`);        // about half a second; it was 20 to 30 seconds
});

test("a style with numbers that also looks at where a citation stands", () => {
  const formatter = numbered('<text variable="citation-number"/><names variable="author" prefix=" "><name et-al-min="4" et-al-use-first="1"/></names>',
    'prefix="[" suffix="]"', NUMBERED, "", ' et-al-subsequent-min="3" et-al-subsequent-use-first="1"');
  assert.ok(formatter.isNumbered && !apa.isNumbered && nature.isNumbered);
  const doc = document(formatter, cite("Z"), cite("M"));
  assert.match(doc.put(0, cite("A")), /^\[3 /);
  assert.match(textOf(doc, formatter, "Z"), /^\[1 /);
});

// Three papers of one author and year; the list puts them in the order of their titles.
const kim = (k) => ({ ...papers.K, id: `R${k}ABCD2222`, title: { B: "Membranes", C: "Zeolites", A: "Adsorption", Z: "Graphite" }[k] });
const kims = (keys, more = {}) => {
  const data = newCitation([...keys].map((k) => ({ id: kim(k).id, uris: [ITEM_URI + kim(k).id], itemData: kim(k) })));
  Object.assign(data.citationItems[0], more);
  return data;
};
test("the letters of 2020a: a paper cited already keeps its own, and a new one gets the next one", () => {
  const doc = withList(document(apa, kims("B"), kims("C")));
  assert.equal(doc.shows(), "(Kim, 2004a) | (Kim, 2004b)");
  const text = (keys, more, at = -1) => plainText(writeAlone(kims(keys, more), { ...doc, at, formatter: apa }));
  assert.equal(doc.put(0, kims("A")), "(Kim, 2004c) | (Kim, 2004a) | (Kim, 2004b)");       // an Update makes it a
  assert.deepEqual([..."ABCZ"].map((k) => text(k)), ["(Kim, 2004c)", "(Kim, 2004a)", "(Kim, 2004b)", "(Kim, 2004d)"]);
  assert.equal(text("BZ"), "(Kim, 2004a, 2004d)");
  assert.equal(text("A", { locator: "20", label: "page" }, 0), "(Kim, 2004c, p. 20)");
  doc.citations[0] = { ...doc.citations[0], raw: citationCode(parseCitation(doc.citations[0].raw).data) };
  const page = kims("A", { locator: "20", label: "page" });
  writeAlone(page, { ...doc, at: 0, formatter: apa });
  doc.citations[0] = { raw: citationCode(page), text: page.properties.plainCitation, noteIndex: 0 };
  assert.equal(text("A"), "(Kim, 2004c)");             // read beside page 20
  doc.citations.splice(1, 1);                          // B is only in the list now
  assert.deepEqual([text("B"), text("Z")], ["(Kim, 2004a)", "(Kim, 2004d)"]);
  doc.lists = [];                                      // and nowhere: its letter is free, but not the others'
  assert.equal(text("Z"), "(Kim, 2004d)");
  doc.citations = [];
  doc.put(0, kims("AC"));                              // together, for the first time
  assert.equal(doc.shows(), "(Kim, 2004a, 2004b)");
  assert.deepEqual([text("C"), text("A")], ["(Kim, 2004b)", "(Kim, 2004a)"]);
});

// Papers by their names, "Kim, Lee, Park 2020 Alpha": the authors, the year or what stands for it, and the title. "S. Kim" has a first name.
const paperOf = (says) => {
  const [, names, year, title] = /^(.*?) (\d{4}|n\.d\.|in press) (.*)$/.exec(says);
  const author = names.split(", ").map((n) => { const [family, given = "Q."] = n.split(" ").reverse(); return names === "EPA" ? { literal: "EPA" } : { family, given }; });
  const id = "R" + [...says].reduce((n, c) => (n * 31 + c.charCodeAt(0)) % 100000000, 7).toString().padStart(8, "2");
  return { id, type: names === "EPA" ? "webpage" : "article-journal", title, author, ...(/^\d/.test(year) ? { issued: { "date-parts": [[Number(year)]] } } : year === "in press" ? { status: year } : {}) };
};
const citing = (says, more = {}) => {
  const data = newCitation(says.split("; ").map((s) => { const itemData = paperOf(s); return { id: itemData.id, uris: [ITEM_URI + itemData.id], itemData }; }));
  Object.assign(data.citationItems[0], more);
  return data;
};
const PAGE_5 = { locator: "5", label: "page" };
// What the citation shows when it is put at the end, and what the one at `at` shows after an edit.
const added = (doc, says) => { doc.put(doc.citations.length, citing(says)); return doc.citations[doc.citations.length - 1].text; };
const edited = (doc, formatter, at, says) => plainText(writeAlone(citing(says, PAGE_5), { ...doc, at, formatter }));

test("two groups of papers that other names tell apart have a letter a each, and keep it", () => {
  for (const [[one, other], shows] of [
    [["Kim, Lee, Park", "Kim, Ng, Wu"], ["(Kim, Lee, et al., 2020a)", "(Kim, Lee, et al., 2020b)", "(Kim, Ng, et al., 2020a)", "(Kim, Ng, et al., 2020b)"]],
    [["S. Kim", "J. Kim"], ["(S. Kim, 2020a)", "(S. Kim, 2020b)", "(J. Kim, 2020a)", "(J. Kim, 2020b)"]]]) {
    const all = [one, one, other, other].map((names, k) => `${names} 2020 ${k % 2 ? "Beta" : "Alpha"}`);
    const doc = withList(document(apa, ...all.map((says) => citing(says))));
    assert.deepEqual(doc.citations.map((c) => c.text), shows);
    assert.deepEqual(all.map((says) => added(doc, says)), shows);
    assert.equal(edited(doc, apa, 2, all[2]), shows[2].replace(")", ", p. 5)"));
    assert.equal(added(doc, `${other} 2020 Gamma`), shows[2].replace("0a", "0c"));
  }
  const doc = withList(document(apa, citing("Kim, Lee, Park 2020 Alpha"), citing("Kim, Lee, Park 2020 Beta"), citing("Kim, Ng, Wu 2020 Alpha")));
  assert.equal(added(doc, "Kim, Ng, Wu 2020 Beta"), "(Kim, Ng, et al., 2020b)");         // the other one has none yet
});

test("no letter is one too, also behind n.d. and in press, and in a citation of several papers", () => {
  for (const [names, year] of [["EPA", "n.d."], ["Roe", "in press"]]) {
    const doc = document(apa);
    const all = ["Alpha", "Beta", "Alpha", "Beta", "Gamma"].map((title) => added(doc, `${names} ${year} ${title}`));
    assert.deepEqual(all, ["", "-b", "", "-b", "-c"].map((letter) => `(${names}, ${year}${letter})`));
    assert.equal(edited(doc, apa, 0, `${names} ${year} Alpha`), `(${names}, ${year}, p. 5)`);
    assert.equal(edited(doc, apa, 1, `${names} ${year} Beta`), `(${names}, ${year}-b, p. 5)`);
  }
  const doc = document(apa);
  assert.deepEqual(["Choi 2010 Alpha; Kim 2020 Alpha", "Choi 2010 Beta", "Kim 2020 Beta", "Kim 2020 Alpha", "Choi 2010 Alpha; Kim 2020 Beta", "Choi 2010 Alpha"].map((says) => added(doc, says)),
    ["(Choi, 2010; Kim, 2020)", "(Choi, 2010b)", "(Kim, 2020b)", "(Kim, 2020)", "(Choi, 2010; Kim, 2020b)", "(Choi, 2010)"]);
  assert.equal(edited(doc, apa, 0, "Choi 2010 Alpha; Kim 2020 Alpha"), "(Choi, 2010, p. 5; Kim, 2020)");
});

test("a list with a full stop right behind the letter tells whose it is", () => {
  const named = '<names variable="author"><name form="short" and="text"/></names><date variable="issued" prefix=", "><date-part name="year"/></date>';
  const harvard = own(`<citation disambiguate-add-year-suffix="true"><layout prefix="(" suffix=")" delimiter="; ">${named}</layout></citation>`,
    `<sort><key variable="title"/></sort><layout suffix=".">${named}<text variable="title" prefix=". "/></layout>`);
  const [a, b, c] = ["Alpha", "Beta", "Gamma"].map((title) => `Kim, Lee 2020 ${title}`);
  const doc = withList(document(harvard, citing(a), citing(b)));
  assert.equal(doc.lists[0].text, "Kim and Lee, 2020a. Alpha.\nKim and Lee, 2020b. Beta.");
  doc.citations.pop();                                 // b is only in the list now
  assert.equal(added(doc, c), "(Kim and Lee, 2020c)");
  doc.citations.shift();                               // and so is a
  assert.deepEqual([added(doc, a), added(doc, b)], ["(Kim and Lee, 2020a)", "(Kim and Lee, 2020b)"]);
});

test("a style with labels: [KiLe20a]", () => {
  const labels = own(`<citation disambiguate-add-year-suffix="true"><layout prefix="[" suffix="]" delimiter="; "><text variable="citation-label"/><text variable="locator" prefix=", p. "/></layout></citation>`,
    '<sort><key variable="title"/></sort><layout><text variable="citation-label" prefix="[" suffix="] "/><text variable="title"/></layout>');
  const [a, b, c] = ["Alpha", "Beta", "Gamma"].map((title) => `Kim, Lee 2020 ${title}`);
  const doc = withList(document(labels, citing(a), citing(b)));
  assert.equal(doc.shows(), "[KiLe20a] | [KiLe20b]");
  assert.deepEqual([a, b, c, a].map((says) => added(doc, says)), ["[KiLe20a]", "[KiLe20b]", "[KiLe20c]", "[KiLe20a]"]);
  assert.equal(edited(doc, labels, 1, b), "[KiLe20b, p. 5]");
  doc.citations.splice(1, 1);
  doc.citations = doc.citations.filter((x) => !x.text.includes("b"));
  assert.equal(added(doc, b), "[KiLe20b]");            // from the list
});

// Papers of one name and year, and what the citation at `at` becomes with `says` in it. `more`: for each of its papers.
const [LA, LB, LC, BA, BB, TA, TB] = ["Lo 2020 Alpha", "Lo 2020 Beta", "Lo 2020 Gamma", "Berg 2020 Alpha", "Berg 2020 Beta", "Tan 2020 Alpha", "Tan 2020 Beta"];
const change = (doc, formatter, at, says, ...more) => {
  const data = citing(says);
  more.forEach((x, k) => Object.assign(data.citationItems[k], x));
  const text = plainText(writeAlone(data, { ...doc, at, formatter }));
  doc.citations[at] = { raw: citationCode(data), text, noteIndex: 0 };
  return text;
};
const type = (doc, at, from, to) => { const c = doc.citations[at]; doc.citations[at] = { ...c, text: c.text.replace(from, to) }; };
const collapsing = (how, delimiter = ",") => own(`<citation disambiguate-add-year-suffix="true" collapse="${how}" year-suffix-delimiter="${delimiter}"><layout prefix="(" suffix=")" delimiter="; ">
  <group delimiter=", "><group delimiter=" "><names variable="author"><name form="short" and="text"/></names><date variable="issued"><date-part name="year"/></date></group>
  <group delimiter=" "><label variable="locator" form="short" strip-periods="true"/><text variable="locator"/></group></group></layout></citation>`,
  `<sort><key variable="title"/></sort><layout><names variable="author"/><date variable="issued" prefix=" "><date-part name="year"/></date><text variable="title" prefix=" "/></layout>`);

test("an edit takes no paper's letter away: papers that change places, one that is taken out, one that leaves out its year", () => {
  let doc = document(apa, citing(`${LA}; ${LB}`));
  assert.equal(change(doc, apa, 0, `${LB}; ${LA}`, PAGE_5), "(Lo, 2020a, 2020b, p. 5)");
  assert.equal(added(doc, `${LB}; ${LA}`), "(Lo, 2020a, 2020b)");
  assert.deepEqual(parseCitation(doc.citations[1].raw).data.citationItems.map((it) => it.itemData.title), ["Alpha", "Beta"]);       // and Zotero prints it so
  assert.equal(added(doc, LB), "(Lo, 2020b)");
  // Beside one without its year, by other people or the same: the letters are read as the citation has them.
  for (const [last, text] of [[TA, "(Lo, 2020a, 2020b; Tan)"], [LC, null]]) {
    const two = citing(`${LB}; ${LA}; ${last}`);
    two.citationItems[2]["author-only"] = false;
    doc = document(apa, two);
    if (text) assert.equal(doc.shows(), text);
    assert.deepEqual([added(doc, LB), added(doc, LA)], ["(Lo, 2020b)", "(Lo, 2020a)"]);
    doc = document(apa, citing(`${LA}; ${LB}`));
    assert.equal(change(doc, apa, 0, `${LB}; ${LA}; ${last}`, {}, {}, { "author-only": false }).includes("2020a, 2020b"), true);
    assert.deepEqual(parseCitation(doc.citations[0].raw).data.citationItems.map((it) => it.itemData.title).slice(0, 2), ["Alpha", "Beta"]);
  }

  doc = document(apa, citing(LA));
  assert.deepEqual([`${BA}; ${LB}`, BB].map((says) => added(doc, says)), ["(Berg, 2020; Lo, 2020b)", "(Berg, 2020b)"]);
  assert.equal(change(doc, apa, 1, BA), "(Berg, 2020)");
  doc = document(apa, citing(`${LA}; ${LB}; ${LC}`));
  assert.equal(change(doc, apa, 0, `${LA}; ${LC}`), "(Lo, 2020a, 2020c)");

  doc = document(apa, citing(LB));
  assert.deepEqual([LA, `${LB}; ${TA}`].map((says) => added(doc, says)), ["(Lo, 2020b)", "(Lo, 2020; Tan, 2020)"]);
  assert.equal(change(doc, apa, 2, `${LB}; ${TA}`, {}, { "author-only": false }), "(Lo, 2020; Tan)");
  assert.equal(added(doc, LB), "(Lo, 2020)");
  assert.equal(change(doc, apa, 2, `${TA}; ${LA}`, { "author-only": false }, PAGE_5), "(Lo, 2020b, p. 5; Tan)");
  assert.deepEqual([LA, TA].map((says) => added(doc, says)), ["(Lo, 2020b)", "(Tan, 2020)"]);
});

test("the last paper of its author and year keeps its letter, and a letter that still stands there is given to no other", () => {
  const doc = withList(document(apa, citing(LA), citing(LB)));
  doc.citations.shift();
  assert.deepEqual([LB, LC].map((says) => added(doc, says)), ["(Lo, 2020b)", "(Lo, 2020c)"]);
  doc.citations.splice(1);
  doc.lists = [];
  doc.put(0, citing(LB));
  assert.equal(added(doc, LC), "(Lo, 2020c)");
  assert.equal(doc.shows(), "(Lo, 2020b) | (Lo, 2020b) | (Lo, 2020c)");
  // Only in the list, without a letter: that is one too.
  const other = withList(document(apa, citing(LA)));
  other.citations = [];
  assert.deepEqual([LB, LA].map((says) => added(other, says)), ["(Lo, 2020b)", "(Lo, 2020)"]);
});

test("in a citation of several papers each letter is read as its own paper's", () => {
  let doc = document(apa, citing(TA));
  assert.deepEqual([`${BA}; ${LA}; ${TB}`, LB, TB].map((says) => added(doc, says)), ["(Berg, 2020; Lo, 2020; Tan, 2020b)", "(Lo, 2020b)", "(Tan, 2020b)"]);
  doc = document(apa, citing(LA));
  added(doc, `${BA}; ${LB}`);
  doc.citations.shift();
  assert.deepEqual([BB, BA].map((says) => added(doc, says)), ["(Berg, 2020b)", "(Berg, 2020)"]);
});

test("2020a,b and 2020a\u2013c: every paper is there, also one without a letter, and all letters are read", () => {
  for (const [how, all] of [["year-suffix", "(Lo 2020a,b,c)"], ["year-suffix-ranged", "(Lo 2020a\u2013c)"]]) {
    const style = collapsing(how);
    let doc = document(style, citing(LA));
    assert.deepEqual([LB, `${LB}; ${LA}`, `${LA}; ${LB}`, LA].map((says) => added(doc, says)), ["(Lo 2020b)", "(Lo 2020b, 2020)", "(Lo 2020, 2020b)", "(Lo 2020)"]);
    doc = document(style, citing(`${LA}; ${LB}; ${LC}`));
    assert.equal(doc.shows(), all);
    assert.deepEqual([LC, LB, LA, "Lo 2020 Delta"].map((says) => added(doc, says)), ["(Lo 2020c)", "(Lo 2020b)", "(Lo 2020a)", "(Lo 2020d)"]);
    // "p 5" is a page and no letter p.
    doc = document(style, citing(LA));
    added(doc, `${LB}; ${BA}`);
    assert.equal(change(doc, style, 1, `${LB}; ${BA}`, PAGE_5), "(Lo 2020b, p 5; Berg 2020)");
    assert.deepEqual([BB, BA, LB].map((says) => added(doc, says)), ["(Berg 2020b)", "(Berg 2020)", "(Lo 2020b)"]);
  }
});

test("pages and words of the person's own hide no letter: page 2020, figure b, something typed into the citation", () => {
  for (const [more, shows] of [[{ locator: "b", label: "figure" }, "(Lo, 2020b, Figure b)"], [{ locator: "2020", label: "page" }, "(Lo, 2020b, p. 2020)"],
    [{ prefix: "in 2020c or" }, "(in 2020c or Lo, 2020b)"], [{ suffix: ", 2020a too" }, "(Lo, 2020b, 2020a too)"]]) {
    const doc = document(apa, citing(LA));
    added(doc, LB);
    assert.equal(change(doc, apa, 1, LB, more), shows);
    assert.deepEqual([LB, LC].map((says) => added(doc, says)), ["(Lo, 2020b)", "(Lo, 2020c)"], shows);
    type(doc, 1, "Lo", "Lo and others");
    doc.citations.splice(2);
    assert.deepEqual([LB, LC].map((says) => added(doc, says)), ["(Lo, 2020b)", "(Lo, 2020c)"], `${shows}, changed`);
  }
  const doc = document(apa, citing(LA));
  added(doc, LB);
  type(doc, 1, "2020b", "2020c");                      // the letter itself: that isn't Beta's, but no other paper gets it
  assert.deepEqual([LB, LC].map((says) => added(doc, says)), ["(Lo, 2020d)", "(Lo, 2020e)"]);
});

test("a number in a citation that the person typed something into still counts", () => {
  for (const [formatter, first, typed, same, next] of [[nature, "2", "see 2", "2", "3"], [withPages, "[2", "[see 2", "[2]", "[3]"]]) {
    const doc = document(formatter, citing(LA), citing(BA));
    type(doc, 1, first, typed);
    assert.deepEqual([BA, TA].map((says) => added(doc, says)), [same, next]);
    doc.citations.shift();                             // and where it is the only one left of the two
    doc.citations.splice(1);
    assert.deepEqual([TA, BA].map((says) => added(doc, says)), [next, same]);
  }
});

test("more than 26 papers of one name and year: 2020z, 2020aa, 2020ab", () => {
  const all = Array.from({ length: 28 }, (_, k) => `EPA 2020 Report ${String(k + 1).padStart(2, "0")}`);
  const doc = document(apa, ...all.map((says) => citing(says)));
  assert.equal(doc.citations[27].text, "(EPA, 2020ab)");
  assert.deepEqual([all[27], all[25], "EPA 2020 Report 99"].map((says) => added(doc, says)), ["(EPA, 2020ab)", "(EPA, 2020z)", "(EPA, 2020ac)"]);
});

test("a page that isn't printed, and is the paper's own number", () => {
  for (const [formatter, suffix] of [nature, acs].flatMap((f) => [", Table 12", " (2019 edition)", ", Tables 3 and 12", " 12\u201314"].map((s) => [f, s]))) {
    const doc = document(formatter, cite("Z"), cite("M"), cite("A", { locator: "3", label: "chapter", suffix }), cite("K"));
    assert.ok(doc.citations[2].text.startsWith("3") && doc.citations[2].text.endsWith(suffix.slice(-3)), doc.citations[2].text);
    assert.deepEqual([textOf(doc, formatter, "A"), textOf(doc, formatter, "B")], ["3", "5"], suffix);
  }
});

test("ibid. is only for a paper cited right before, and that isn't known", () => {
  const ibid = own(`<citation><layout prefix="(" suffix=")" delimiter="; "><choose><if position="ibid"><text value="ibid."/></if><else><names variable="author"><name form="short"/></names>
    </else></choose></layout></citation>`, '<layout><text variable="title"/></layout>');
  const doc = document(ibid, cite("Z"), cite("M"), cite("M"));
  assert.equal(doc.shows(), "(Zorn) | (Mann) | (ibid.)");
  assert.equal(textOf(doc, ibid, "M"), "(Mann)");
  assert.equal(plainText(writeAlone(cite("M", { suffix: " and others" }), { ...doc, at: 2, formatter: ibid })), "(ibid. and others)");     // an edited one has its place
  // Footnotes: short, if the paper was cited before.
  const notes = styled("notes", `<style xmlns="http://purl.org/net/xbiblio/csl" class="note" version="1.0">${HEAD}<citation><layout suffix="."><choose>
    <if position="ibid"><text value="Ibid"/></if><else-if position="subsequent"><names variable="author"><name form="short"/></names></else-if>
    <else><names variable="author"/><text variable="title" prefix=", "/></else></choose></layout></citation></style>`);
  const inNotes = document(notes, cite("Z"));
  inNotes.citations[0].noteIndex = 1;
  assert.deepEqual([textOf(inNotes, notes, "Z"), textOf(inNotes, notes, "M")], ["Zorn.", "Q. Mann, Paper M."]);
});

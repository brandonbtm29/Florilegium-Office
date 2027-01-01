// The PowerPoint side (powerpoint/deck.js) against a stand-in for PowerPoint (fake-powerpoint.mjs), on the desktop
// and on the web.
import { test, afterEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { Doc, Shape } from "./fake-powerpoint.mjs";
import { makeFormatter, withSuffixes } from "../shared/cite.js";

const deck = await import("../powerpoint/deck.js");
Object.assign(deck.timing, { settle: 0, wait: 0 });

const TEXTS = ["PFAS sorb onto carbon.", "Gels work too.", "A third slide."];
let doc;
const setup = (options, texts = TEXTS) => { doc = new Doc(texts, options).install(); if (doc.web) doc.open = doc.slides[0].id; return doc; };
const box = (i) => doc.slides[i].shapes[0];
const tag = (shape, key) => shape.tags.get(key);
const footers = (i) => doc.slides[i].shapes.filter((s) => s.tags.has("FLOR_FOOTER"));
const footer = (i) => footers(i).map((f) => f.string);

const ITEMS = { A: { DOI: "10.1/a" }, B: { DOI: "10.1/b" }, C: {} };
const opts = { items: ITEMS, numeric: true,
  footerEntries: (ids) => Object.fromEntries(ids.map((id) => [id, "short " + id])),
  listEntries: (ids) => Object.fromEntries(ids.map((id, k) => [id, `${k + 1}. full ${id}`])) };
const cite = async (i, after, ids, options = { items: ITEMS, links: true }) => {
  if (doc.web) doc.open = doc.slides[i].id;
  doc.at(box(i), after);
  await deck.insertCitation(ids, options);
};
const kinds = (r) => r.repairs.map((x) => [x.slide, x.kind, x.was, x.ids.join("+")]);

// Nothing may ever be written to a slide that isn't open on the web.
afterEach(() => assert.deepEqual(doc.stray, []));

// Runs a test on the desktop and on the web.
function both(name, fn) {
  test(name, async () => { setup({}); await fn(); });
  test(`${name} (web)`, async () => { setup({ web: true }); await fn(); });
}

both("citations go in at the cursor, with spaces, and Refresh numbers them by first use", async () => {
  await cite(1, "Gels", ["B", "A"]);
  assert.equal(box(1).string, "Gels [?] work too.");
  await cite(0, "carbon", ["A"]);
  await cite(0, "PFAS", ["C"]);
  assert.equal(box(0).string, "PFAS [?] sorb onto carbon [?].");
  assert.equal(tag(box(0), "FLOR_CITES"), '[["C"],["A"]]');

  const r = await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS [1] sorb onto carbon [2].");
  assert.equal(box(1).string, "Gels [2, 3] work too.");
  assert.deepEqual([r.references, r.slides, r.repairs, r.missing, r.gone], [3, 2, [], [], []]);
  assert.deepEqual(footer(0), ["[1] short C\n[2] short A"]);
  assert.deepEqual(footer(1), ["[2] short A\n[3] short B"]);
  assert.equal(footers(2).length, 0);
  assert.ok(footers(0)[0].box.top > 450, "footer at the bottom of a 16:9 slide");
  assert.deepEqual(box(1).text.links.map((l) => [l.text, l.address]), [["[2, 3]", "https://doi.org/10.1/b#florilegium=B,A"]]);
});

both("a second Refresh replaces the footers instead of adding more, and follows moved slides", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(2, "third", ["B"]);
  await deck.refresh(opts);
  doc.slides.reverse();                                          // the slide with B now comes first
  await deck.refresh(opts);
  assert.equal(box(0).string, "A third [1] slide.");
  assert.equal(box(2).string, "PFAS [2] sorb onto carbon.");
  assert.equal(footers(0).length, 1);
});

both("the References slide lists everything with the deck's numbers", async () => {
  await cite(0, "carbon", ["B"]);
  await cite(1, "Gels", ["A"]);
  await deck.addReferencesSlide();
  const r = await deck.refresh(opts);
  const last = doc.slides[doc.slides.length - 1];
  assert.equal(last.tags.get("FLOR_REFSLIDE"), "1");
  assert.equal(last.shapes[0].string, "References\n[1] full B\n[2] full A");
  assert.equal(r.hasList, true);
  doc.open = last.id;                                            // behind any other slide it makes a list for one talk
  await assert.rejects(deck.addReferencesSlide(), /already has a References slide/);
});

test("deck data round-trips through the presentation's tags", async () => {
  setup({});
  await deck.writeDeckData({ items: ITEMS, style: { id: "apa", xml: "<style/>" }, locale: null });
  let d = await deck.readDeckData();
  assert.deepEqual(d.items, ITEMS);
  assert.equal(d.style.id, "apa");
  assert.equal(d.locale, null);
  assert.equal(d.markers, null);                                 // a deck from 0.2: numbers
  await deck.writeDeckData({ markers: "author-year" });
  d = await deck.readDeckData();
  assert.equal(d.markers, "author-year");
  assert.deepEqual(await deck.citedIds(), []);
});

test("a pane that opens before PowerPoint is ready asks again", async () => {
  setup({});
  await deck.writeDeckData({ items: ITEMS, markers: "author-year" });
  const { run } = globalThis.PowerPoint;
  const { warn } = console;
  let refused = 0;
  globalThis.PowerPoint.run = (fn) => (refused < 2 ? (refused++, Promise.reject(new Error("GeneralException"))) : run(fn));
  console.warn = () => {};
  try {
    assert.equal((await deck.firstDeckData([1, 1, 1])).markers, "author-year");
    assert.equal(refused, 2);
    globalThis.PowerPoint.run = () => Promise.reject(new Error("GeneralException"));
    await assert.rejects(deck.firstDeckData([1]), /GeneralException/);
  } finally {
    globalThis.PowerPoint.run = run;
    console.warn = warn;
  }
});

test("PowerPoint for the web: citing on one slide leaves the text of the others alone, and comes back to it", async () => {
  setup({ web: true });
  await cite(0, "carbon", ["A"]); await deck.refresh(opts);
  await cite(2, "third", ["B"]); await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
  assert.equal(box(2).string, "A third [2] slide.");
  assert.deepEqual(doc.opened, []);                              // only the open slide had something new

  doc.slides.unshift(doc.slides.pop());                          // the third slide goes first: both renumber
  doc.open = box(2).slide.id;                                    // "Gels work too.", which cites nothing
  await deck.refresh(opts);
  assert.equal(box(0).string, "A third [1] slide.");
  assert.equal(box(1).string, "PFAS sorb onto carbon [2].");
  assert.equal(box(2).string, "Gels work too.");
  assert.equal(doc.open, box(2).slide.id);
  assert.deepEqual(doc.opened, [box(0).slide.id, box(1).slide.id, box(2).slide.id]);
});

both("a Refresh with nothing new writes nothing: no text, no links, no looks, the same footers", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B", "A"]);
  await deck.addReferencesSlide();
  await deck.refresh(rich);
  const foot = footers(0)[0];
  const tags = JSON.stringify(doc.slides.map((s) => s.shapes.map((x) => [...x.tags])));
  doc.writes.length = doc.tagWrites.length = 0;
  doc.opened.length = 0;
  const r = await deck.refresh(rich);
  assert.deepEqual([doc.writes, doc.tagWrites], [[], []]);
  assert.deepEqual(doc.opened, []);
  assert.equal(footers(0)[0], foot);
  assert.equal(JSON.stringify(doc.slides.map((s) => s.shapes.map((x) => [...x.tags]))), tags);
  assert.deepEqual([r.references, r.linked, r.changedMeanwhile, r.repairs], [2, 0, [], []]);
});

both("links stay on their markers when an earlier number gets longer", async () => {
  await cite(0, "PFAS", ["A", "C"]);
  await cite(0, "carbon", ["B"]);
  await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS [1, 2] sorb onto carbon [3].");
  assert.deepEqual(box(0).text.links.map((l) => l.text), ["[1, 2]", "[3]"]);
});

test("a text box that changes while Refresh runs is left alone and reported", async () => {
  setup({ web: true });
  await cite(1, "Gels", ["A"]);
  await cite(0, "PFAS", ["B"]);
  doc.open = doc.slides[1].id;
  doc.onOpen = (id) => { if (id === doc.slides[0].id) box(0).edit("PFAS", "PFOS"); };
  const r = await deck.refresh(opts);
  assert.deepEqual(r.changedMeanwhile, [1]);
  assert.equal(box(0).string, "PFOS [?] sorb onto carbon.");
  assert.equal(box(1).string, "Gels [2] work too.");
});

// ------------------------------------------------------------------ italics and bold
const PIECES = (id) => [{ t: `Kim ${id}, ` }, { t: "Water Res.", italic: true }, { t: " " }, { t: "2020", bold: true },
  { t: ", CO" }, { t: "2", sub: true }, { t: "." }];
const rich = { ...opts,
  footerEntries: (ids) => Object.fromEntries(ids.map((id) => [id, PIECES(id)])),
  listEntries: (ids) => Object.fromEntries(ids.map((id, k) => [id, [{ t: `${k + 1}. ` }, ...PIECES(id)]])) };

both("footers and the References list get italics, bold and subscripts", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B", "A"]);
  await deck.addReferencesSlide();
  await deck.refresh(rich);
  const list = doc.slides[3].shapes[0];
  assert.equal(list.string, "References\n[1] Kim A, Water Res. 2020, CO2.\n[2] Kim B, Water Res. 2020, CO2.");
  assert.deepEqual([list.text.with("italic"), list.text.with("bold"), list.text.with("subscript")],
    [["Water Res.", "Water Res."], ["References", "2020", "2020"], ["2", "2"]]);
  const f = footers(1)[0];
  assert.equal(f.string, "[1] Kim A, Water Res. 2020, CO2.\n[2] Kim B, Water Res. 2020, CO2.");
  assert.deepEqual([f.text.with("italic"), f.text.with("bold")], [["Water Res.", "Water Res."], ["2020", "2020"]]);
});

both("lost italics come back, and a name someone made bold in the list stays bold", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B"]);
  await deck.addReferencesSlide();
  await deck.refresh(rich);
  const list = doc.slides[3].shapes[0];
  const at = list.string.indexOf("Kim A");
  list.text.chars.slice(at, at + 5).forEach((c) => { c.bold = true; });
  footers(1)[0].text.chars.forEach((c) => { c.italic = false; });
  doc.writes.length = 0;
  await deck.refresh(rich);
  assert.deepEqual(list.text.with("bold"), ["References", "Kim A", "2020", "2020"]);
  assert.deepEqual(footers(1)[0].text.with("italic"), ["Water Res."]);
  assert.deepEqual(doc.writes, ["italic"]);                      // nothing else was touched
});

both("the list's heading is bold and larger, its entries aren't, and what someone makes of it later stays", async () => {
  await deck.addReferencesSlide();
  await deck.refresh(rich);                                      // before anything is cited
  const list = doc.slides[3].shapes[0];
  const sizes = () => [list.text.look("size", 0, 10), list.text.look("size", 11, list.text.chars.length - 11)];
  assert.deepEqual([list.string, list.text.look("bold"), list.text.look("size")], ["References", true, 18]);
  await cite(0, "PFAS", ["A"]);
  await deck.refresh(rich);
  assert.deepEqual(sizes(), [18, 12]);
  await cite(1, "Gels", ["B"]);
  await deck.refresh(rich);
  assert.deepEqual(sizes(), [18, 12]);
  assert.deepEqual(list.text.with("bold"), ["References", "2020", "2020"]);

  list.text.chars.forEach((c, i) => { c.size = i < 10 ? 30 : 14; if (i < 10) c.bold = false; });
  await cite(1, "too", ["C"]);
  await deck.refresh(rich);
  assert.deepEqual(sizes(), [30, 14]);
  assert.deepEqual(list.text.with("bold"), ["2020", "2020", "2020"]);
});

test("a deck from 0.2 with plain footers and list gets its looks at the first Refresh, then no more writes", async () => {
  setup({ web: true });
  await cite(0, "PFAS", ["A"], {});
  await deck.addReferencesSlide();
  const plain = (e) => (ids) => Object.fromEntries(Object.entries(e(ids)).map(([id, p]) => [id, p.map((x) => x.t).join("")]));
  await deck.refresh({ ...rich, footerEntries: plain(rich.footerEntries), listEntries: plain(rich.listEntries) });
  for (const s of doc.slides) for (const x of s.shapes) x.tags.delete("FLOR_FORMAT");
  const list = doc.slides[3].shapes[0];
  list.tags.set("FLOR_REFLIST", "1");
  list.text.chars.forEach((c) => { c.bold = false; c.size = 16; });
  const foot = footers(0)[0];
  await deck.refresh(rich);
  assert.equal(footers(0)[0], foot);                             // the same box, now with its looks
  assert.deepEqual(foot.text.with("italic"), ["Water Res."]);
  assert.deepEqual(list.text.with("bold"), ["References", "2020"]);
  assert.deepEqual([list.text.look("size", 0, 10), list.text.look("size", 11, 5)], [24, 16]);
  doc.writes.length = 0;
  await deck.refresh(rich);
  assert.deepEqual(doc.writes, []);
});

for (const [name, newline] of [["a line feed", "\n"], ["a vertical tab", "\v"], ["two characters", "\r\n"]]) {
  test(`line breaks that read back as ${name}: the right letters are formatted, once`, async () => {
    setup({ newline });
    await cite(0, "PFAS", ["A"]);
    await cite(1, "Gels", ["B", "A"]);
    await deck.addReferencesSlide();
    await deck.refresh(rich);
    await cite(0, "carbon", ["C"]);
    await deck.refresh(rich);
    for (const t of [doc.slides[3].shapes[0].text, footers(0)[0].text]) {
      assert.deepEqual([...new Set(t.with("italic"))], ["Water Res."]);
      assert.deepEqual([...new Set(t.with("subscript"))], ["2"]);
    }
    assert.equal(doc.slides[3].shapes[0].string.split("\n").length, 4);
    doc.writes.length = 0;
    await deck.refresh(rich);
    assert.deepEqual(doc.writes, []);
  });
}

test("an older PowerPoint gets italics and bold, and Unicode subscripts", async () => {
  setup({ version: 5 });
  await cite(0, "PFAS", ["A"]);
  const r = await deck.refresh(rich);
  assert.equal(box(0).string, "PFAS [1] sorb onto carbon.");
  assert.deepEqual(footer(0), ["[1] Kim A, Water Res. 2020, CO₂."]);
  assert.deepEqual(footers(0)[0].text.with("italic"), ["Water Res."]);
  assert.equal(r.linked, 0);
  doc.writes.length = 0;
  await deck.refresh(rich);
  assert.deepEqual(doc.writes, []);
});

test("a PowerPoint that can't lower text isn't asked for ever", async () => {
  setup({ web: true });
  doc.ignoresLook = "subscript";
  await cite(0, "PFAS", ["A"]);
  await deck.refresh(rich);
  await deck.refresh(rich);
  doc.writes.length = 0;
  await deck.refresh(rich);
  assert.deepEqual(doc.writes, []);
  assert.deepEqual(footers(0)[0].text.with("italic"), ["Water Res."]);
});

// ------------------------------------------------------------------ author and year, with the real engine
const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const locales = { "en-US": read("../vendor/locales-en-US.xml") };
const apa = makeFormatter(read("./fixtures/apa.csl"), { locales });
const acs = makeFormatter(read("./fixtures/american-chemical-society.csl"), { locales });
const short = makeFormatter(read("../styles/slide-short.csl"), { locales });
const paper = (family, year, title, journal = "Water Research") => ({ type: "article-journal", title, "container-title": journal,
  volume: "7", page: "1", DOI: `10.1/${title}`, issued: { "date-parts": [[year]] },
  author: [family, "Lee", "Park"].map((f) => ({ family: f, given: "J." })) });
const PAPERS = { K1: paper("Kim", 2020, "Zeta"), K2: paper("Kim", 2020, "Alpha"), S: paper("Smith", 2019, "Gels") };
const authorYear = (items = PAPERS) => ({ items, numeric: false,
  footerEntries: (ids) => short.rich(ids, withSuffixes(ids, items, apa.suffixes(ids, items))),
  listEntries: (ids) => apa.rich(ids, items),
  authorYear: { cite: (clusters, ids) => apa.cite(clusters, ids, items), order: (ids) => apa.order(ids, items) } });
const numbered = { items: PAPERS, numeric: true, footerEntries: (ids) => short.rich(ids, PAPERS), listEntries: (ids) => acs.rich(ids, PAPERS) };
const linked = { items: PAPERS, links: true };

both("author-year markers: the style's own, with a and b, and two papers in one", async () => {
  await cite(0, "PFAS", ["K1"], linked);
  await cite(1, "Gels", ["S", "K1"], linked);
  await deck.addReferencesSlide();
  await deck.refresh(authorYear());
  assert.equal(box(0).string, "PFAS (Kim et al., 2020) sorb onto carbon.");
  assert.equal(box(1).string, "Gels (Kim et al., 2020; Smith et al., 2019) work too.");

  await cite(2, "third", ["K2", "K1"], linked);                  // a second Kim 2020: every marker says which
  await deck.refresh(authorYear());
  assert.equal(box(0).string, "PFAS (Kim et al., 2020b) sorb onto carbon.");
  assert.equal(box(1).string, "Gels (Kim et al., 2020b; Smith et al., 2019) work too.");
  assert.equal(box(2).string, "A third (Kim et al., 2020a, 2020b) slide.");
  assert.deepEqual(footer(2), ["Kim et al., Water Research 2020a, 7, 1\nKim et al., Water Research 2020b, 7, 1"]);
  assert.deepEqual(footers(2)[0].text.with("bold"), ["2020a", "2020b"]);
  const list = doc.slides[3].shapes[0];
  assert.deepEqual(list.string.split("\n").map((l) => l.slice(0, 48)), ["References",
    "Kim, J., Lee, J., & Park, J. (2020a). Alpha. Wat", "Kim, J., Lee, J., & Park, J. (2020b). Zeta. Wate",
    "Smith, J., Lee, J., & Park, J. (2019). Gels. Wat"]);
  assert.deepEqual(list.text.with("italic").slice(0, 2), ["Water Research", "7"]);
  assert.deepEqual(box(2).text.links.map((l) => l.text), ["(Kim et al., 2020a, 2020b)"]);
  doc.writes.length = 0;
  await deck.refresh(authorYear());
  assert.deepEqual(doc.writes, []);
});

for (const links of [true, false]) {
  both(`a whole deck goes from numbers to author-year and back, links ${links ? "on" : "off"}`, async () => {
    const o = { items: PAPERS, links };
    await cite(0, "PFAS", ["K1"], o); await deck.refresh({ ...numbered, links });
    await cite(0, "carbon", ["S"], o); await deck.refresh({ ...numbered, links });
    await cite(1, "Gels", ["S", "K1"], o); await deck.refresh({ ...numbered, links });
    await deck.addReferencesSlide();
    await deck.refresh({ ...numbered, links });
    const was = doc.slides.map((s) => s.shapes.map((x) => x.string));
    assert.equal(was[1][0], "Gels [1, 2] work too.");
    let r = await deck.refresh({ ...authorYear(), links });
    assert.equal(box(0).string, "PFAS (Kim et al., 2020) sorb onto carbon (Smith et al., 2019).");
    assert.equal(box(1).string, "Gels (Kim et al., 2020; Smith et al., 2019) work too.");
    assert.deepEqual([r.repairs, r.gone], [[], []]);
    r = await deck.refresh({ ...numbered, links });
    assert.deepEqual(r.repairs, []);
    assert.deepEqual(doc.slides.map((s) => s.shapes.map((x) => x.string)), was);
    assert.equal(box(0).text.links.length, links ? 2 : 0);
  });
}

test("author-year: a reference the file doesn't carry keeps its marker and is reported", async () => {
  setup({});
  await cite(0, "PFAS", ["S"], linked);
  await cite(1, "Gels", ["LOST"], linked);
  let r = await deck.refresh(authorYear());
  assert.deepEqual(r.missing, ["LOST"]);
  assert.equal(box(1).string, "Gels [?] work too.");
  assert.match(footer(1)[0], /not in this file/);
  const items = { ...PAPERS };
  r = await deck.refresh({ ...authorYear(items), fill: async (ids) => ids.map((id) => ({ ...paper("Odian", 2004, "Book"), id })) });
  assert.deepEqual(r.missing, []);
  assert.equal(box(1).string, "Gels (Odian et al., 2004) work too.");
  assert.equal(JSON.parse(doc.tags.get("FLOR_ITEMS")).LOST.author[0].family, "Odian");
});

// ------------------------------------------------------------------ what a shared presentation may carry
const REMARK = "ask the reviewer, weak controls";
const withRemarks = (it) => ({ ...it, abstract: `Abstract. ${REMARK}`, annote: REMARK, keyword: REMARK, "citation-key": REMARK,
  "call-number": REMARK, note: `${REMARK}\nPMID: 123\n  PMCID: PMC9 \nPMID: 5 ${REMARK}` });
const everyTag = () => JSON.stringify([[...doc.tags], doc.slides.map((s) => [[...s.tags], s.shapes.map((x) => [...x.tags])])]);

both("no remark ever reaches the presentation, and PMID lines do", async () => {
  const items = { K1: withRemarks(PAPERS.K1) };
  await deck.writeDeckData({ items });
  assert.ok(!everyTag().includes("reviewer"));
  await cite(0, "PFAS", ["K1"], { items, links: true });
  await cite(1, "Gels", ["S"], { items, links: true });
  await deck.refresh({ ...authorYear(items), fill: async (ids) => ids.map((id) => ({ ...withRemarks(PAPERS[id]), id })) });
  assert.ok(!everyTag().includes("reviewer"));
  const kept = JSON.parse(doc.tags.get("FLOR_ITEMS"));
  assert.deepEqual([kept.K1.note, kept.S.note, kept.S.title], ["PMID: 123\nPMCID: PMC9", "PMID: 123\nPMCID: PMC9", "Gels"]);
  assert.ok(items.K1.note.includes(REMARK), "the caller's own copy isn't touched");
});

both("one Refresh cleans a presentation from 0.2 that carries remarks, without Florilegium, and changes no text", async () => {
  await cite(0, "PFAS", ["K1"], linked);
  await cite(1, "Gels", ["S", "K1"], linked);
  await deck.addReferencesSlide();
  await deck.refresh(numbered);
  const words = doc.slides.map((s) => s.shapes.map((x) => x.string));
  doc.tags.set("FLOR_ITEMS", JSON.stringify(Object.fromEntries(Object.entries(PAPERS).map(([id, it]) => [id, withRemarks({ ...it, id })]))));
  assert.ok(everyTag().includes("reviewer"));
  assert.ok(!JSON.stringify(await deck.readDeckData()).includes("reviewer"));

  doc.writes.length = doc.tagWrites.length = doc.opened.length = 0;
  const { items } = await deck.readDeckData();
  await deck.refresh({ ...numbered, items });
  assert.ok(!everyTag().includes("reviewer"));
  assert.equal(JSON.parse(doc.tags.get("FLOR_ITEMS")).K1.note, "PMID: 123\nPMCID: PMC9");
  assert.deepEqual([doc.writes, doc.opened, doc.tagWrites], [[], [], ["FLOR_ITEMS"]]);
  assert.deepEqual(doc.slides.map((s) => s.shapes.map((x) => x.string)), words);

  doc.tagWrites.length = 0;
  await deck.refresh({ ...numbered, items });
  assert.deepEqual([doc.writes, doc.opened, doc.tagWrites], [[], [], []]);
});

test("remarks go first: they are out even when a slide won't open, or nothing is cited any more", async () => {
  setup({ web: true });
  await cite(0, "PFAS", ["K1"], linked);
  doc.open = doc.slides[1].id;
  doc.stuck = true;
  doc.tags.set("FLOR_ITEMS", JSON.stringify({ K1: withRemarks(PAPERS.K1) }));
  await assert.rejects(deck.refresh(numbered), /didn't open the slide/);
  assert.ok(!everyTag().includes("reviewer"));
  setup({});
  doc.tags.set("FLOR_ITEMS", JSON.stringify({ K1: withRemarks(PAPERS.K1) }));
  await deck.refresh(numbered);
  assert.ok(!everyTag().includes("reviewer"));
});

// ------------------------------------------------------------------ changes made by hand
for (const [name, mode, m] of [["numbers", () => numbered, { K1: "[1]", S: "[2]", K2: "[3]" }],
  ["author-year", authorYear, { K1: "(Kim et al., 2020b)", S: "(Smith et al., 2019)", K2: "(Kim et al., 2020a)" }]]) {
  const start = async (links = true) => {
    for (const [i, after, id] of [[0, "PFAS", "K1"], [0, "carbon", "S"], [1, "Gels", "K2"]]) {
      await cite(i, after, [id], { items: PAPERS, links });
    }
    await deck.refresh({ ...mode(), links });
    assert.equal(box(0).string, `PFAS ${m.K1} sorb onto carbon ${m.S}.`);
  };

  for (const links of [true, false]) {
    both(`${name}: a deleted marker takes its citation out, and says so (links ${links ? "on" : "off"})`, async () => {
      await start(links);
      box(0).edit(` ${m.K1}`, "");
      const r = await deck.refresh({ ...mode(), links });
      assert.deepEqual(kinds(r), [[1, "dropped", m.K1, "K1"]]);
      assert.deepEqual([r.references, r.gone], [2, []]);
      assert.equal(tag(box(0), "FLOR_CITES"), '[["S"]]');
      assert.match(box(0).string, name === "numbers" ? /carbon \[1\]/ : /carbon \(Smith et al., 2019\)/);
      assert.deepEqual((await deck.refresh({ ...mode(), links })).repairs, []);   // told once
    });
  }

  both(`${name}: a marker edited by hand gets its text back, and the change is told`, async () => {
    await start();
    const inside = m.S.slice(1, -1);
    box(0).edit(inside, `${inside}, p. 5`);
    const r = await deck.refresh(mode());
    assert.equal(box(0).string, `PFAS ${m.K1} sorb onto carbon ${m.S}.`);
    assert.deepEqual(kinds(r), [[1, "restored", `${m.S.slice(0, -1)}, p. 5${m.S.slice(-1)}`, "S"]]);
    assert.deepEqual(box(0).text.links.map((l) => l.text), [m.K1, m.S]);
  });

  both(`${name}: half a marker deleted is put right`, async () => {
    await start();
    box(0).edit(m.S.slice(1), "");
    const r = await deck.refresh(mode());
    assert.equal(box(0).string, `PFAS ${m.K1} sorb onto carbon ${m.S}.`);
    assert.deepEqual(kinds(r), [[1, "restored", m.S[0], "S"]]);
  });

  both(`${name}: a copied slide and a duplicated text box cite the same papers`, async () => {
    await start();
    doc.duplicate(0);
    box(2).copy(doc.slides[3]).edit("Gels", "Copied");
    const r = await deck.refresh(mode());
    assert.deepEqual([r.repairs, r.references, r.slides], [[], 3, 4]);
    assert.equal(box(1).string, box(0).string);
    assert.deepEqual(footer(1), footer(0));
    assert.equal(doc.slides[3].shapes[1].string, `Copied ${m.K2} work too.`);
    assert.equal(footers(3).length, 1);
    box(1).edit(` ${m.K1}`, "");                                 // the copy is its own: the first one stays
    const s = await deck.refresh(mode());
    assert.deepEqual(kinds(s), [[2, "dropped", m.K1, "K1"]]);
    assert.equal(box(0).string, `PFAS ${m.K1} sorb onto carbon ${m.S}.`);
  });

  both(`${name}: a sentence moved to another text box brings its citation`, async () => {
    await start();
    box(2).paste(box(0).cut(`carbon ${m.S}`), "A third ");
    const r = await deck.refresh(mode());
    assert.equal(box(2).string, `A third carbon ${name === "numbers" ? "[3]" : m.S} slide.`.replace(" slide", "slide"));
    assert.deepEqual([tag(box(2), "FLOR_CITES"), tag(box(0), "FLOR_CITES")], ['[["S"]]', '[["K1"]]']);
    assert.deepEqual(kinds(r), [[1, "dropped", m.S, "S"]]);
    assert.equal(r.references, 3);
  });

  both(`${name}: a marker that lost its link gets it back`, async () => {
    await start();
    box(0).text.chars.forEach((c) => { delete c.link; });
    const r = await deck.refresh(mode());
    assert.deepEqual([r.repairs, box(0).text.links.map((l) => l.text)], [[], [m.K1, m.S]]);
  });

  both(`${name}: words typed over a marker stay, and the marker goes after them`, async () => {
    await start();
    box(0).edit(m.S, "in every column we tried here");
    const r = await deck.refresh(mode());
    assert.equal(box(0).string, `PFAS ${m.K1} sorb onto carbon in every column we tried here ${m.S}.`);
    assert.deepEqual(kinds(r), [[1, "words", "in every column we tried here", "S"]]);
    assert.deepEqual(box(0).text.links.map((l) => l.text), [m.K1, m.S]);
    assert.deepEqual((await deck.refresh(mode())).repairs, []);
  });
}

both("text typed onto the end of a linked marker stays as it is", async () => {
  await cite(0, "carbon", ["A"]);
  await deck.refresh(opts);
  box(0).edit("[1]", "[1] and gels");
  const r = await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1] and gels.");
  assert.deepEqual([r.repairs, box(0).text.links.map((l) => l.text)], [[], ["[1]"]]);
});

both("a number typed by hand is left alone and told once", async () => {
  await cite(0, "carbon", ["A"]);
  await deck.refresh(opts);
  box(0).edit("PFAS", "[18]F PFAS");
  let r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "extra", "[18]", ""]]);
  assert.equal(box(0).string, "[18]F PFAS sorb onto carbon [1].");
  r = await deck.refresh(opts);
  assert.deepEqual(r.repairs, []);
  box(0).edit(" [1]", "");                                       // and it never becomes a citation
  r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "dropped", "[1]", "A"]]);
  assert.equal(box(0).string, "[18]F PFAS sorb onto carbon.");
});

both("author and year typed by hand, just as a marker says it: left alone and told once", async () => {
  box(0).edit("carbon", "carbon (Kim et al., 2020)");
  await cite(0, "PFAS", ["K1"], linked);
  let r = await deck.refresh(authorYear());
  assert.equal(box(0).string, "PFAS (Kim et al., 2020) sorb onto carbon (Kim et al., 2020).");
  assert.deepEqual([kinds(r), tag(box(0), "FLOR_CITES")], [[[1, "extra", "(Kim et al., 2020)", ""]], '[["K1"]]']);
  doc.writes.length = doc.tagWrites.length = 0;
  r = await deck.refresh(authorYear());
  assert.deepEqual([r.repairs, doc.writes, doc.tagWrites], [[], [], []]);
  box(1).paste(box(0).text.chars.slice(5, 23), "Gels", { link: false });      // but a copy of the marker counts
  box(0).paste(box(0).text.chars.slice(5, 23), "sorb ", { link: false });
  r = await deck.refresh(authorYear());
  assert.deepEqual([r.repairs, tag(box(0), "FLOR_CITES")], [[], '[["K1"],["K1"]]']);
});

both("a number typed by hand that a marker also has: they aren't mixed up, links on or off", async () => {
  for (const links of [true, false]) {
    setup({ web: doc.web });
    box(0).edit("PFAS", "PFAS [1]");
    await cite(0, "carbon", ["A"], { items: ITEMS, links });
    let r = await deck.refresh({ ...opts, links });
    assert.deepEqual([box(0).string, kinds(r)], ["PFAS [1] sorb onto carbon [1].", [[1, "extra", "[1]", ""]]]);
    doc.slides.unshift(doc.slides.pop());                        // B comes first now, so A becomes 2
    await cite(0, "third", ["B"], { items: ITEMS, links });
    r = await deck.refresh({ ...opts, links });
    assert.deepEqual([box(1).string, r.repairs], ["PFAS [1] sorb onto carbon [2].", []]);
  }
});

both("two citations typed next to each other before any Refresh keep their own papers", async () => {
  await cite(0, "carbon", ["A"]);
  await cite(0, "carbon ", ["B"]);                               // right before the first one
  await cite(0, "carbon [?] [?]", ["C"]);
  await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1] [2] [3].");
  assert.deepEqual(box(0).text.links.map((l) => l.address.split("=")[1]), ["B", "A", "C"]);
});

both("a deleted text box or slide: the references that left the deck are named", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B"]);
  await cite(2, "third", ["A"]);
  await deck.refresh(opts);
  doc.slides[1].shapes.splice(0, 1);                             // the text box, its footer stays
  if (doc.web) doc.open = doc.slides[0].id;
  let r = await deck.refresh(opts);
  assert.deepEqual([r.gone, r.repairs, footers(1).length], [["B"], [], 0]);
  doc.slides.shift();                                            // A is still cited on another slide
  if (doc.web) doc.open = doc.slides[0].id;
  r = await deck.refresh(opts);
  assert.deepEqual([r.gone, r.references], [[], 1]);
});

both("a text box put in a group keeps its citations", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B"]);
  await deck.refresh(opts);
  const group = new Shape(doc, doc.slides[0], null, { type: "Group" });
  group.inside = doc.slides[0].shapes.splice(0, 1);
  doc.slides[0].shapes.unshift(group);
  doc.slides.push(doc.slides.shift());                           // now last, so it renumbers
  await deck.refresh(opts);
  assert.equal(group.inside[0].string, "PFAS [2] sorb onto carbon.");
});

both("citations never refreshed: which one was deleted is known from the links, and left open without them", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(0, "carbon", ["B"]);
  box(0).edit(" [?]", "");
  let r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "dropped", "[?]", "A"]]);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");

  await cite(1, "Gels", ["A"], {});
  await cite(1, "too", ["C"], {});
  box(1).edit(" [?]", "");
  r = await deck.refresh({ ...opts, links: false });
  assert.deepEqual(kinds(r), [[2, "unsure", "[?]", "A+C"]]);
  assert.equal(box(1).string, "Gels work too [?].");             // not guessed, however often
  assert.deepEqual(kinds(await deck.refresh({ ...opts, links: false })), kinds(r));
  assert.deepEqual([r.references, tag(box(1), "FLOR_CITES")], [3, '[["A"],["C"]]']);
});

both("a deck from 0.2: links without stored texts, a marker deleted", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(0, "carbon", ["B"]);
  await cite(1, "Gels", ["C"]);
  await deck.refresh(opts);
  for (const s of doc.slides) for (const x of s.shapes) x.tags.delete("FLOR_TEXTS");   // as 0.2.1 left it
  doc.tags.delete("FLOR_CITED");
  let r = await deck.refresh(opts);
  assert.deepEqual([r.repairs, box(0).string], [[], "PFAS [1] sorb onto carbon [2]."]);
  for (const s of doc.slides) for (const x of s.shapes) x.tags.delete("FLOR_TEXTS");
  box(0).edit(" [1]", "");
  r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "dropped", null, "A"]]);
  assert.deepEqual([box(0).string, box(1).string], ["PFAS sorb onto carbon [1].", "Gels [2] work too."]);
});

both("a deck from 0.2 without links: matched by place, and a deleted marker isn't guessed", async () => {
  await cite(0, "PFAS", ["A"], {});
  await cite(0, "carbon", ["B"], {});
  await deck.refresh({ ...opts, links: false });
  box(0).tags.delete("FLOR_TEXTS");
  let r = await deck.refresh({ ...opts, links: false });
  assert.deepEqual([r.repairs, box(0).string], [[], "PFAS [1] sorb onto carbon [2]."]);
  box(0).tags.delete("FLOR_TEXTS");
  box(0).edit(" [1]", "");
  r = await deck.refresh({ ...opts, links: false });
  assert.deepEqual(kinds(r), [[1, "unsure", "[2]", "A+B"]]);
  assert.equal(box(0).string, "PFAS sorb onto carbon [2].");
});

both("links that can't be read: the stored texts do the work", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(0, "carbon", ["B"]);
  await deck.refresh(opts);
  doc.fail = "links";
  box(0).edit(" [1]", "");
  const r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "dropped", "[1]", "A"]]);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1].");
});

both("links that come back without the IDs after # are told apart by their paper", async () => {
  await cite(0, "PFAS", ["A"]);
  await cite(0, "carbon", ["B"]);
  await deck.refresh(opts);
  doc.shortLinks = true;
  box(0).edit("[2]", "[2, p. 4]");
  const r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "restored", "[2, p. 4]", "B"]]);
  assert.equal(box(0).string, "PFAS [1] sorb onto carbon [2].");
  doc.writes.length = 0;
  await deck.refresh(opts);
  assert.deepEqual(doc.writes, []);
});

both("a citation typed right after another one, or in a box where one was deleted", async () => {
  await cite(0, "carbon", ["A"]);
  await deck.refresh(opts);
  await cite(0, "[1]", ["B"]);                                   // takes over the link of the marker before it
  await deck.refresh(opts);
  assert.equal(box(0).string, "PFAS sorb onto carbon [1] [2].");
  assert.deepEqual(box(0).text.links.map((l) => [l.text, l.address.split("=")[1]]), [["[1]", "A"], ["[2]", "B"]]);
  box(0).edit(" [1]", "");
  await cite(0, "PFAS", ["C"]);
  const r = await deck.refresh(opts);
  assert.deepEqual(kinds(r), [[1, "dropped", "[1]", "A"]]);      // still told, though something was inserted since
  assert.equal(box(0).string, "PFAS [1] sorb onto carbon [2].");
});

test("the web: a slide that won't open stops Refresh, and what was already done is told", async () => {
  setup({ web: true });
  await cite(0, "PFAS", ["A"]);
  await cite(1, "Gels", ["B"]);
  await deck.refresh(opts);
  doc.open = doc.slides[0].id;
  box(0).edit(" [1]", "");
  doc.stuck = true;
  await assert.rejects(deck.refresh(opts), (err) => /didn't open the slide/.test(err.message)
    && err.repairs.length === 1 && err.repairs[0].ids[0] === "A");
  assert.equal(box(1).string, "Gels [2] work too.");
  doc.stuck = false;
  await deck.refresh(opts);
  assert.equal(box(1).string, "Gels [1] work too.");
});

both("a marker that PowerPoint keeps in several runs, each with the link, is one marker", async () => {
  const items = { G: paper("Müller-β", 2020, "Beta") };
  await cite(0, "PFAS", ["G"], { items, links: true });
  await deck.refresh(authorYear(items));
  const marker = "(Müller-β et al., 2020)";
  assert.equal(box(0).string, `PFAS ${marker} sorb onto carbon.`);
  const { chars } = box(0).text;
  for (const [a, b] of [[5, 13], [13, 14], [14, 28]]) {
    const link = { ...chars[a].link };
    chars.slice(a, b).forEach((c) => { c.link = link; });
  }
  assert.equal(box(0).text.links.length, 3);
  doc.writes.length = 0;
  let r = await deck.refresh(authorYear(items));
  assert.deepEqual([doc.writes, r.repairs, r.references], [[], [], 1]);
  box(0).edit("β", "beta");
  r = await deck.refresh(authorYear(items));
  assert.equal(box(0).string, `PFAS ${marker} sorb onto carbon.`);
  assert.deepEqual(kinds(r), [[1, "restored", "(Müller-beta et al., 2020)", "G"]]);
});

both("after citing, the cursor stands right behind the marker", async () => {
  await cite(0, "carbon", ["B"]);
  await deck.refresh(opts);
  const put = async (i, after, ids) => {
    if (doc.web) doc.open = doc.slides[i].id;
    doc.at(box(i), after);
    const place = await deck.insertCitation(ids, { items: ITEMS, links: true });
    await deck.refresh(opts);
    await deck.cursorAfter(place);
  };
  await put(0, "PFAS", ["A", "C"]);
  assert.equal(box(0).string, "PFAS [1, 2] sorb onto carbon [3].");
  assert.deepEqual([doc.selected.shape, doc.selected.start, doc.selected.length], [box(0), "PFAS [1, 2]".length, 0]);
  await put(0, "carbon [3]", ["A"]);
  assert.equal(box(0).string.slice(0, doc.selected.start), "PFAS [1, 2] sorb onto carbon [3] [1]");
  // Another slide was opened since: the cursor isn't touched.
  doc.selected = null;
  doc.at(box(0), "PFAS");
  const place = await deck.insertCitation(["B"], { items: ITEMS, links: true });
  doc.open = doc.slides[1].id;
  await deck.cursorAfter(place);
  assert.equal(doc.selected, null);
  await deck.cursorAfter(undefined);
});

both("pictures and other shapes without text don't get in the way", async () => {
  doc.slides[0].shapes.push(new Shape(doc, doc.slides[0], null, { type: "Image" }));
  await cite(0, "PFAS", ["A"]);
  const r = await deck.refresh(opts);
  assert.deepEqual([r.references, r.linked], [1, 1]);
});

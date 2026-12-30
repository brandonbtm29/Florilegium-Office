// Finding citations again after hand edits (shared/markers.js) and what the pane says (powerpoint/messages.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { matchBox, planDeck, boxWork, placeForNew, parseTexts, sameAddress } from "../shared/markers.js";
import { repairLines, statusLine } from "../powerpoint/messages.js";

const link = (text, what, ids, from = 0) => { const start = text.indexOf(what, from);
  return { start, length: what.length, text: what, address: `https://doi.org/10.1/x#florilegium=${ids}`, at: 0 }; };
const found = (box) => { const m = matchBox(box); return m.marks.map((x) => [box.text.substr(x.index, x.length), x.ids.join("+"), x.state]); };

test("the link decides, whatever the number says", () => {
  const text = "One [2] and two [1].";
  assert.deepEqual(found({ text, clusters: [["A"], ["B"]], texts: ["[1]", "[2]"], links: [link(text, "[2]", "B"), link(text, "[1]", "A")] }),
    [["[2]", "B", "ok"], ["[1]", "A", "ok"]]);
});

test("without links, the texts find markers that were moved around", () => {
  const box = { text: "Two [2], then one [1].", clusters: [["A"], ["B"]], texts: ["[1]", "[2]"] };
  assert.deepEqual(found(box), [["[2]", "B", "ok"], ["[1]", "A", "ok"]]);
});

test("a copy of a marker without its link cites the same paper", () => {
  assert.deepEqual(found({ text: "Here (Kim, 2020) and here (Kim, 2020).", clusters: [["A"]], texts: ["(Kim, 2020)"] }),
    [["(Kim, 2020)", "A", "ok"], ["(Kim, 2020)", "A", "ok"]]);
});

test("a shorter marker inside a longer one isn't taken for it", () => {
  assert.deepEqual(found({ text: "See Kim 2020; Lee 2021 and Kim 2020.", clusters: [["A", "B"], ["A"]], texts: ["Kim 2020; Lee 2021", "Kim 2020"] }),
    [["Kim 2020; Lee 2021", "A+B", "ok"], ["Kim 2020", "A", "ok"]]);
});

test("an edited marker without links is found by its place", () => {
  const box = { text: "A [7], b [2].", clusters: [["A"], ["B"], ["C"]], texts: ["[1]", "[2]", "[3]"] };
  const m = matchBox(box);
  assert.deepEqual(found(box), [["[7]", "A", "edited"], ["[2]", "B", "ok"]]);
  assert.deepEqual(m.dropped.map((d) => d.ids), [["C"]]);
});

test("link places that don't fit the text are looked up by their words, or not trusted at all", () => {
  const text = "One [1] and two [2].";
  const off = { ...link(text, "[2]", "B"), start: 14 };
  assert.deepEqual(found({ text, clusters: [["B"]], texts: [null], links: [off] }), [["[2]", "B", "ok"]]);
  const wrong = { ...link(text, "[2]", "B"), text: "[9]" };
  assert.deepEqual(found({ text: "One [2].", clusters: [["B"]], texts: ["[2]"], links: [wrong] }), [["[2]", "B", "ok"]]);
});

test("a broken link address does no harm", () => {
  const text = "One [1].";
  const l = { ...link(text, "[1]", "A"), address: "https://doi.org/10.1/x#florilegium=%E0%A4%A" };
  assert.deepEqual(found({ text, clusters: [["A"]], texts: ["[1]"], links: [l] }), [["[1]", "A", "ok"]]);
  assert.ok(sameAddress("https://DOI.org/10.1/A b", "https://doi.org/10.1/A%20b"));
  assert.ok(!sameAddress("https://doi.org/10.1/a", "https://doi.org/10.1/A"));
});

test("words over a link: the marker after them, once, and nothing is lost", () => {
  const text = "Sorption as others saw before";
  const box = { text, clusters: [["A"]], texts: ["[1]"], addresses: [null], links: [link(text, "as others saw before", "A")] };
  const w = boxWork(box, matchBox(box), () => "[1]", () => "https://doi.org/10.1/x#florilegium=A");
  assert.deepEqual(w.texts, [{ index: text.length - 1, length: 1, text: "e [1]" }]);
  assert.deepEqual([w.unlink, w.links.map((l) => [l.index, l.length])], [[0], [[text.length + 1, 3]]]);
  // Unlinking failed: the marker behind the words is known the next time.
  const again = { ...box, text: `${text} [1]`, links: box.links };
  assert.deepEqual(matchBox(again).marks.map((m) => [m.index, m.length, m.state]), [[text.length + 1, 3, "ok"]]);
});

test("a link in several parts that spread over other words is taken off all of them", () => {
  const text = "Gels (Müller-β, 2020) and more here.";
  const part = (what, at) => ({ ...link(text, what, "A"), at });
  const box = { text, clusters: [["A"]], texts: ["(Müller-β, 2020)"], links: [part("(Müller-", 0), part("β", 1), part(", 2020) and more", 2)] };
  const w = boxWork(box, matchBox(box), () => "(Müller-β, 2020)", () => "https://doi.org/10.1/x#florilegium=A");
  assert.deepEqual([w.unlink, w.texts, w.repairs], [[2, 1, 0], [], []]);
  assert.deepEqual(w.links.map((l) => text.substr(l.index, l.length)), ["(Müller-β, 2020)"]);
});

test("a word typed into a marker splits its link in two: still one marker", () => {
  const want = "(Kim et al., 2020; Lee, 2021)";
  const text = "As in (Kim et al., 2020; WRONG, 2021) here.";
  const box = { text, clusters: [["A", "B"]], texts: [want], addresses: ["https://doi.org/10.1/x#florilegium=A,B"],
    links: [link(text, "(Kim et al., 2020; ", "A,B"), { ...link(text, ", 2021)", "A,B"), at: 1 }] };
  assert.deepEqual(found(box), [["(Kim et al., 2020; WRONG, 2021)", "A+B", "edited"]]);
  const w = boxWork(box, matchBox(box), () => want, () => "https://doi.org/10.1/x#florilegium=A,B");
  assert.deepEqual(w.texts, [{ index: 6, length: 31, text: want }]);
  assert.deepEqual(w.links.map((l) => [l.index, l.length]), [[6, want.length]]);
  const n = "Two [1, x 2] here.";
  assert.deepEqual(found({ text: n, clusters: [["A", "B"]], texts: ["[1, 2]"], links: [link(n, "[1, ", "A,B"), link(n, " 2]", "A,B")] }),
    [["[1, x 2]", "A+B", "edited"]]);
});

test("only a piece of the link is reported after typing into a marker: the marker is still found whole", () => {
  const at = (text, piece) => found({ text, clusters: [["A", "B"]], texts: ["[3, 4]"], links: [link(text, piece, "A,B")] });
  assert.deepEqual(at("Cited here [3, xx4] and on.", "[3, "), [["[3, xx4]", "A+B", "edited"]]);
  assert.deepEqual(at("Cited here [xx3, 4] and on.", "3, 4]"), [["[xx3, 4]", "A+B", "edited"]]);
  const own = "As (Kim and coworkers found this out) before.";
  const box = { text: own, clusters: [["A"]], texts: ["(Kim, 2020)"], links: [link(own, "(Kim", "A")] };
  const w = boxWork(box, matchBox(box), () => "(Kim, 2020)", () => "https://doi.org/10.1/x#florilegium=A");
  assert.match(w.texts.reduce((t, e) => t.slice(0, e.index) + e.text + t.slice(e.index + e.length), own), /and coworkers found this out/);
  const other = "Both [1, x[2] here.";
  assert.deepEqual(found({ text: other, clusters: [["A"], ["B"]], texts: ["[1]", "[2]"], links: [link(other, "[1, ", "A"), link(other, "[2]", "B")] })
    .map((x) => x[1]), ["A", "B"]);
});

test("the link of a marker someone typed in isn't reported at all: the marker is still found, not taken out", () => {
  const box = (text, clusters, texts, links = []) => ({ text, clusters, texts, addresses: clusters.map((c) => `https://doi.org/10.1/x#florilegium=${c}`), links });
  assert.deepEqual(found(box("Cited here [3, xx4].", [["A", "B"]], ["[3, 4]"])), [["[3, xx4]", "A+B", "edited"]]);
  assert.deepEqual(found(box("Cited here [3, xx4].", [["A", "B"]], [])), [["[3, xx4]", "A+B", "edited"]]);   // a deck from 0.2
  assert.deepEqual(found(box("As in (Kim et al., 2020; WRONG et al., 2021).", [["A", "B"]], ["(Kim et al., 2020; Lee et al., 2021)"])),
    [["(Kim et al., 2020; WRONG et al., 2021)", "A+B", "edited"]]);
  assert.deepEqual(found(box("One [1x] and two [2y].", [["A"], ["B"]], ["[1]", "[2]"])), [["[1x]", "A", "edited"], ["[2y]", "B", "edited"]]);
  const gone = (text, want) => matchBox(box(text, [["A"]], [want])).dropped.length;
  assert.equal(gone("Deleted, with my own words (see below).", "(Kim et al., 2020)"), 1);
  assert.equal(gone("Deleted, with my own year (ca. 2020).", "(Kim et al., 2020)"), 1);
  assert.equal(gone("Deleted, with my own words (see Table 3).", "[1]"), 1);
  const two = matchBox(box("One [x9] here.", [["A"], ["B"]], ["[1]", "[2]"]));
  assert.deepEqual([two.dropped.length, two.unsure.length], [0, 1]);               // can't tell which: nothing is changed
});

test("two markers of the same paper stay two, also when the first lost its end", () => {
  const want = "(Kim, 2020)";
  const text = "One (Kim, 20 and one (Kim, 2020).";
  const box = { text, clusters: [["A"], ["A"]], texts: [want, want], links: [link(text, "(Kim, 20", "A"), link(text, want, "A")] };
  assert.equal(found(box).length, 2);
  const lines = "One (Kim,\nnext 2020) line.";
  const b2 = { text: lines, clusters: [["A"]], texts: [want], links: [link(lines, "(Kim,", "A"), link(lines, " 2020)", "A")] };
  assert.equal(found(b2).length, 2);
});

test("the same paper cited twice side by side is two markers, however the links come", () => {
  const w = "(Kim, 2020)";
  const text = `So ${w}${w}.`;
  const box = { text, clusters: [["A"], ["A"]], texts: [w, w] };
  const one = { ...link(text, w + w, "A"), at: 0 };
  const two = [link(text, w, "A"), { ...link(text, w, "A", 5), at: 1 }];
  for (const links of [[one], two]) {
    const m = matchBox({ ...box, links });
    assert.deepEqual(m.marks.map((x) => [x.index, x.length, x.k, x.link.exact]), [[3, 11, 0, true], [14, 11, 1, true]]);
  }
});

test("links that vanish from the whole deck aren't taken for deletions", () => {
  const box = { slide: 0, top: 0, left: 0, text: "One [1, p. 2] left [2].", clusters: [["A"], ["B"]], texts: [null, null],
    addresses: ["https://a#florilegium=A", "https://b#florilegium=B"], links: [] };
  const p = planDeck([box]);
  assert.deepEqual([p.boxes[0].dropped, p.boxes[0].unsure.length, p.order], [[], 1, ["A", "B"]]);
});

test("a new citation goes among the stored ones, deleted ones included", () => {
  const m = (...ks) => ({ marks: ks.map(([k, index]) => ({ k, index })) });
  assert.equal(placeForNew(m([0, 5], [2, 30]), 20), 1);
  assert.equal(placeForNew(m([0, 5], [2, 30]), 40), 3);
  assert.equal(placeForNew(m([1, 30]), 2), 1);
  assert.equal(placeForNew(m(), 2), 0);
  assert.deepEqual(parseTexts("nonsense"), { texts: [], others: [] });
});

test("what the pane says", () => {
  const items = { A: { author: [{ family: "Kim" }], issued: { "date-parts": [[2020]] } }, B: { author: [{ family: "Lee" }], issued: { "date-parts": [[2021]] } } };
  const lines = repairLines({ cited: ["B"], gone: ["A"], repairs: [
    { slide: 2, kind: "dropped", was: "[1]", ids: ["A"] },
    { slide: 2, kind: "dropped", was: "(Lee, 2021)", ids: ["B"] },
    { slide: 3, kind: "restored", was: "[4]", now: "[2]", ids: ["B"] },
    { slide: 3, kind: "words", was: "as others saw", now: "[2]", ids: ["B"] },
    { slide: 4, kind: "unsure", was: "[2]", ids: ["A", "B"] },
    { slide: 4, kind: "extra", was: "[18]", ids: [] }] }, items);
  assert.deepEqual(lines.map((l) => [l.text, l.problem]), [
    ["Slide 2: the marker [1] for Kim 2020 isn't in the text any more, so that citation was taken out. To put it back, insert it again.", true],
    ["Slide 2: the marker (Lee, 2021) isn't in this text box any more. It's still cited elsewhere in the presentation.", false],
    ["Slide 3: “[4]” was changed by hand. It's [2] again.", false],
    ["Slide 3: the words “as others saw” were typed over a citation. They stay, and [2] now comes after them.", false],
    ["Slide 4: a marker was deleted, and Florilegium can't tell whether “[2]” is Kim 2020 or Lee 2021. It was left as it is: delete it and insert the citation again.", true],
    ["Slide 4: “[18]” looks like a citation but has no reference behind it. It was left as it is.", false],
    ["No longer cited in this presentation: Kim 2020.", true]]);
  assert.deepEqual(statusLine({ references: 0, slides: 0, missing: [], changedMeanwhile: [] }), { text: "No citations yet.", problem: false });
  assert.equal(statusLine({ references: 1, slides: 1, missing: ["A"], changedMeanwhile: [2] }).text, "1 reference on 1 slide. Slide 2 changed " +
    "meanwhile and was left alone. Click Update Citations and References again. 1 cited reference isn't stored in this file. " +
    "Start Florilegium, then click Update Citations and References.");
});

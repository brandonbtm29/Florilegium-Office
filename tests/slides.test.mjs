// Long reference lists, a list per talk, and the slide style without markers (shared/foot.js, shared/talks.js,
// powerpoint/slide-styles.js) in the real refresh, on the desktop and on the web.
import { test, afterEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { Doc, Shape } from "./fake-powerpoint.mjs";
import { lineCount } from "../shared/fit.js";
import { roomIn } from "../powerpoint/slide-styles.js";

const deck = await import("../powerpoint/deck.js");
const { createDeckSession } = await import("../powerpoint/session.js");
Object.assign(deck.timing, { settle: 0, wait: 0 });

const SURNAMES = ["Abel", "Brun", "Carr", "Dole", "Egan", "Falk", "Gore", "Hahn", "Ives", "Jung"];
const paper = (n) => ({ id: `P${n}`, type: "article-journal", title: `Sorption of made-up dye ${n} on carbon and on other things`,
  author: [{ family: `${SURNAMES[n % 10]}${"abcdefgh"[Math.floor(n / 10)]}`, given: "J." }, { family: "Lee", given: "M." }],
  "container-title": "Journal of Examples", volume: String(n + 1), page: `${n}1`, issued: { "date-parts": [[2000 + (n % 20)]] }, DOI: `10.1000/p${n}` });
const LIBRARY = Object.fromEntries(Array.from({ length: 90 }, (_x, n) => [`P${n}`, paper(n)]));
const read = (p) => readFileSync(new URL(p.split("?")[0], new URL("../powerpoint/", import.meta.url)), "utf8");
const library = {
  items: async (_base, ids) => ({ items: ids.filter((i) => LIBRARY[i]).map((i) => LIBRARY[i]), missing: ids.filter((i) => !LIBRARY[i]) }),
  styles: async () => ({ default: "american-chemical-society", styles: [] }),
  style: async (_base, id) => ({ id, xml: read(`../tests/fixtures/${id}.csl`) }),
  locale: async () => null,
};
let doc;
let session;
const setup = (options, slides = 4) => {
  doc = new Doc(Array.from({ length: slides }, (_x, i) => `Slide ${i} says this.`), options).install();
  session = createDeckSession({ deck, library, fetchText: async (p) => read(p) });
  session.connect("http://127.0.0.1");
};
afterEach(() => assert.deepEqual(doc.stray, []));             // nothing written on a slide that isn't open, on the web
function both(name, fn, slides) {
  test(name, async () => { setup({}, slides); await fn(); });
  test(`${name} (web)`, async () => { setup({ web: true }, slides); await fn(); });
}

const open = (i) => { doc.open = doc.slides[i].id; };
const feet = (i) => doc.slides[i].shapes.filter((s) => s.tags.has("FLOR_SOURCES"));
const lists = () => doc.slides.flatMap((s, i) => (s.shapes.some((x) => x.tags.has("FLOR_REFLIST")) ? [i] : []));
const listBox = (i) => doc.slides[i].shapes.find((x) => x.tags.has("FLOR_REFLIST"));
const entries = (i) => listBox(i).string.split("\n").slice(1).filter((l) => l !== "\u00A0" && !l.startsWith("doi.org/"));
const titles = async (...cites) => {
  await session.changeStyle("slide-titles");
  for (const [slide, ids] of cites) { open(slide); await session.insert(ids); }
};
const mark = async (slide, ids) => {                          // a citation at the end of a slide's text, as numbers
  if (!doc.tags.has("FLOR_STYLE")) await session.changeStyle("american-chemical-society");
  open(slide);
  doc.at(doc.slides[slide].shapes[0], "this");
  return session.insert(ids);
};
// How high a list comes out, its heading included.
const high = (i) => {
  const { text, width } = listBox(i);
  let at = 0;
  return 7.2 + text.toString().split("\r").reduce((sum, line) => {
    const size = text.look("size", at, Math.max(1, line.length));
    at += line.length + 1;
    return sum + lineCount(line, roomIn(width), { size, font: doc.font }) * size * 1.2;
  }, 0);
};
const quiet = async () => {                                   // a second Refresh writes nothing
  await session.refresh();
  doc.writes.length = doc.tagWrites.length = doc.opened.length = 0;
  const r = await session.refresh();
  assert.deepEqual([doc.writes, doc.tagWrites, doc.opened, r.repairs], [[], [], [], []]);
  return r;
};

// ------------------------------------------------------------------ the slide style
both("titles at the foot: two papers on a slide, and a second Refresh writes nothing", async () => {
  await titles([1, ["P1", "P2"]]);
  assert.equal(feet(1).length, 1);
  const [f] = feet(1);
  assert.equal(f.string, "Bruna, J.; Lee, M. Sorption of made-up dye 1 on carbon and on other things. Journal of Examples 2001, 2, 11\n" +
    "Carra, J.; Lee, M. Sorption of made-up dye 2 on carbon and on other things. Journal of Examples 2002, 3, 21");
  assert.deepEqual([f.text.with("bold"), f.text.with("italic")], [["2001", "2002"], ["Journal of Examples", "2", "Journal of Examples", "3"]]);
  assert.equal(f.text.look("size"), 12);
  assert.ok(f.top + f.height <= 540 && f.top > 440, `${f.top}+${f.height}`);
  assert.equal(doc.slides[1].shapes[0].string, "Slide 1 says this.");
  const foot = f.top + f.height;
  await session.insert(["P3"]);
  assert.equal(f.string.split("\n").length, 3);
  assert.ok(Math.abs(f.top + f.height - foot) < 1, "it grows upward");
  await quiet();
  assert.equal(doc.open, doc.slides[1].id);
});

both("titles at the foot: a deleted line is a citation taken out, a box with nothing left goes", async () => {
  await titles([1, ["P1", "P2"]], [2, ["P2"]]);
  await deck.addReferencesSlide({ body: 14 });
  await session.refresh();
  assert.equal(entries(4).length, 2);
  const [f] = feet(1);
  f.edit(f.text.toString().split("\r")[0] + "\r", "");
  const r = await session.refresh();
  assert.deepEqual(r.repairs, [{ text: "Slide 2: the line of Bruna and Lee 2001 isn't at the foot any more, so that citation was taken out. To put it back, insert it again.", problem: true }]);
  assert.equal(r.status.text, "1 reference on 2 slides.");
  assert.deepEqual(entries(4).map((l) => l.slice(0, 5)), ["Carra"]);
  feet(1)[0].text.replace(0, feet(1)[0].text.chars.length, "");
  const s = await session.refresh();
  assert.deepEqual(s.repairs.map((x) => x.text), ["Slide 2: the line of Carra and Lee 2002 isn't at the foot any more. It's still cited elsewhere in the presentation."]);
  assert.equal(feet(1).length, 0);
  await quiet();
});

both("titles at the foot: a box pasted on another slide cites its papers there", async () => {
  await titles([0, ["P1"]], [1, ["P2"]]);
  feet(0)[0].copy(doc.slides[2]);
  let r = await session.refresh();
  assert.deepEqual([r.status.text, r.repairs], ["2 references on 3 slides.", []]);
  feet(2)[0].edit("Bruna, J.; Lee, M. ", "");                    // the copy is its own
  r = await session.refresh();
  assert.match(feet(2)[0].string, /^Bruna, J\.; Lee, M\. Sorption/);
  assert.deepEqual(r.repairs, [{ text: "Slide 3: the line of Bruna and Lee 2001 was changed by hand: “Sorption of made-up dye 1 on carbon and on other things. " +
    "Journal of Examples 2001, 2, 11”. It's as the style has it again.", problem: false }]);
  await quiet();
});

both("titles at the foot: the References slide by name, the DOI small and gray", async () => {
  await titles([0, ["P2"]], [1, ["P1"]]);
  await session.addReferences();
  const l = listBox(4);
  assert.deepEqual(l.string.split("\n").map((x) => x.slice(0, 19)), ["References", "Bruna, J.; Lee, M. ", "doi.org/10.1000/p1", "\u00A0", "Carra, J.; Lee, M. ", "doi.org/10.1000/p2"]);
  const size = (t) => l.text.look("size", l.string.indexOf(t), t.length);
  assert.deepEqual([size("References"), size("Bruna"), size("doi.org/10.1000/p1"), size("\u00A0"), size("Carra"), size("doi.org/10.1000/p2")], [21, 14, 12, 6, 14, 12]);
  assert.equal(l.text.chars[l.string.indexOf("doi.org")].color, "#767676");
  await quiet();
  open(2);
  await session.insert(["P3"]);
  assert.deepEqual([size("Bruna"), size("doi.org/10.1000/p1"), size("Dolea"), l.text.chars[l.string.indexOf("Dolea")].color], [14, 12, 14, undefined]);
  await quiet();
});

// ------------------------------------------------------------------ long lists
const range = (a, b) => Array.from({ length: b - a }, (_x, k) => `P${a + k}`);
for (const [name, start] of [["numbers", async () => { await mark(0, range(0, 40)); await mark(1, range(40, 73)); }],
  ["titles at the foot", async () => { await session.changeStyle("slide-titles"); for (let k = 0; k < 4; k++) { open(k); await session.insert(range(k * 18, Math.min(73, k * 18 + 19))); } }]]) {
  both(`${name}: 73 papers go on to further References slides, and back`, async () => {
    await start();
    await session.addReferences();
    const at = lists();
    assert.ok(at.length > 1, `${at}`);
    assert.deepEqual(at, at.map((_x, k) => at[0] + k), "right behind each other");
    const all = at.flatMap(entries);
    assert.equal(new Set(all).size, 73);
    if (name === "numbers") assert.deepEqual(all.map((l) => /^\[(\d+)\]/.exec(l)[1]), range(1, 74).map((x) => x.slice(1)));
    else assert.deepEqual(all, all.slice().sort());
    assert.equal(doc.slides.length, 4 + at.length);
    for (const i of at) assert.ok(high(i) <= listBox(i).height, `slide ${i}: ${high(i)} in ${listBox(i).height}`);
    await quiet();
    assert.deepEqual(lists(), at);
    // Most of it goes: the slides Refresh added go, too.
    if (name === "numbers") doc.slides[0].shapes[0].edit(/\[.*?\]/.exec(doc.slides[0].shapes[0].string)[0], "");
    else for (const k of [0, 1, 2]) doc.slides[k].shapes.splice(doc.slides[k].shapes.indexOf(feet(k)[0]), 1);
    await session.refresh();
    assert.ok(lists().length < at.length);
    assert.equal(lists().flatMap(entries).length, name === "numbers" ? 33 : 19);
    await quiet();
  });
}

// ------------------------------------------------------------------ a list per talk
both("three talks with their own lists and numbers", async () => {
  await mark(0, ["P1"]); await mark(1, ["P2", "P1"]); await mark(2, ["P3"]); await mark(3, ["P2"]); await mark(4, ["P4"]); await mark(5, ["P1"]);
  await session.addReferences();                                 // one list, at the end
  assert.deepEqual([lists(), entries(6).length], [[6], 4]);
  assert.equal(doc.slides[4].shapes[0].string, "Slide 4 says this [4].");
  open(1); await session.addReferences();
  open(4); await session.addReferences();                        // slides 0 1 L 2 3 L 4 5 L
  assert.deepEqual(lists(), [2, 5, 8]);
  assert.deepEqual([0, 1, 3, 4, 6, 7].map((i) => /\[.*\]/.exec(doc.slides[i].shapes[0].string)[0]), ["[1]", "[1, 2]", "[1]", "[2]", "[1]", "[2]"]);
  assert.deepEqual(lists().map((i) => entries(i).map((l) => l.slice(0, 9))), [["[1] Bruna", "[2] Carra"], ["[1] Dolea", "[2] Carra"], ["[1] Egana", "[2] Bruna"]]);
  assert.match(doc.slides[4].shapes.find((s) => s.tags.has("FLOR_FOOTER")).string, /^\[2\] Carra/);
  await quiet();
  open(4);
  await assert.rejects(session.addReferences(), /already has a References slide/);
}, 6);

both("three talks, titles at the foot: every list has its own papers", async () => {
  await titles([0, ["P1"]], [1, ["P2"]], [2, ["P3"]], [3, ["P2"]], [4, ["P4"]], [5, ["P1"]]);
  await session.addReferences();
  open(1); await session.addReferences();
  open(4); await session.addReferences();
  assert.deepEqual(lists().map((i) => entries(i).map((l) => l.slice(0, 5))), [["Bruna", "Carra"], ["Carra", "Dolea"], ["Bruna", "Egana"]]);
  await quiet();
}, 6);

both("a talk's long list goes on behind it, and the next talk keeps its own", async () => {
  await mark(0, range(0, 60)); await mark(2, ["P70", "P1"]);
  await session.addReferences();
  open(1); await session.addReferences();
  const at = lists();
  assert.ok(at.length >= 3 && at[0] === 2 && at[at.length - 1] === doc.slides.length - 1, `${at}`);
  assert.equal(at.slice(0, -1).flatMap(entries).length, 60);
  assert.deepEqual(entries(at[at.length - 1]).map((l) => l.slice(0, 9)), ["[1] Abelh", "[2] Bruna"]);
  await quiet();
});

// ------------------------------------------------------------------ what people do with them
both("numbers: a slide put between two pages of a list doesn't make two talks", async () => {
  await mark(0, range(0, 60)); await mark(3, ["P70"]);
  open(3);
  await session.addReferences();
  const at = lists();
  assert.ok(at.length >= 2);
  const s = doc.addSlide("Put in between, says this.");
  doc.slides.splice(doc.slides.indexOf(s), 1);
  doc.slides.splice(at[0] + 1, 0, s);
  await session.refresh();
  assert.equal(doc.slides[3].shapes[0].string, "Slide 3 says this [61].");
  assert.equal(lists().flatMap(entries).length, 61);
  assert.equal(lists().length, at.length);
  await quiet();
});

both("numbers: a marker copied to another talk gets that talk's number, and nobody is told off", async () => {
  await mark(0, ["P1"]); await mark(2, ["P2"]); await mark(3, ["P3"]); await mark(4, ["P1"]);      // in the second talk it is [3]
  await session.addReferences();
  open(1); await session.addReferences();                        // 0 1 L 2 3 4 L
  assert.equal(doc.slides[5].shapes[0].string, "Slide 4 says this [3].");
  const [from, to] = [doc.slides[0].shapes[0], doc.slides[4].shapes[0]];
  const at = from.text.toString().indexOf("[1]");
  to.paste(from.text.chars.slice(at, at + 3), "Slide 3 ");
  const r = await session.refresh();
  assert.equal(to.string, "Slide 3 [2]says this [3].");
  assert.deepEqual(r.repairs, []);
  await quiet();
}, 5);

both("titles at the foot: a box with only the person's words stays the slide's box", async () => {
  await titles([1, ["P1"]]);
  const [f] = feet(1);
  f.text.replace(0, f.text.chars.length, "Own photo, 2024");
  await session.refresh();
  open(1);
  await session.insert(["P2"]);
  assert.equal(feet(1).length, 1);
  assert.match(f.string, /^Own photo, 2024\nCarra/);
  await quiet();
});

both("titles at the foot: a line pasted where there is no box, and a box pasted over the slide's own", async () => {
  await titles([0, ["P1", "P2"]], [1, ["P3"]]);
  doc.slides[2].shapes.push(new Shape(doc, doc.slides[2], feet(0)[0].string.split("\n")[1], { top: 200 }));
  feet(0)[0].copy(doc.slides[1]);
  const r = await session.refresh();
  assert.deepEqual([r.status.text, r.repairs], ["3 references on 3 slides.", []]);
  assert.deepEqual([feet(2).length, feet(1).length], [1, 1]);
  assert.deepEqual(feet(1)[0].string.split("\n").map((l) => l.slice(0, 5)), ["Dolea", "Bruna", "Carra"]);
  await quiet();
});

both("from numbers to titles at the foot: the markers go out of the text, their papers to the foot", async () => {
  await mark(0, ["P1", "P2"]); await mark(2, ["P1"]);
  await session.addReferences();
  await session.changeStyle("slide-titles");
  assert.deepEqual([0, 2].map((i) => doc.slides[i].shapes[0].string), ["Slide 0 says this.", "Slide 2 says this."]);
  assert.deepEqual([0, 1, 2].map((i) => (feet(i)[0] ? feet(i)[0].string.split("\n").map((l) => l.slice(0, 5)) : null)), [["Bruna", "Carra"], null, ["Bruna"]]);
  assert.equal(doc.slides.flatMap((s) => s.shapes).filter((s) => s.tags.has("FLOR_FOOTER") || s.tags.has("FLOR_CITES")).length, 0);
  assert.equal(entries(4).length, 2);
  await quiet();
  await assert.rejects(session.changeStyle("apa"), /can't tell where in the text/);
  assert.equal(JSON.parse(doc.tags.get("FLOR_STYLE")).id, "slide-titles");
});

both("back to a style with citations in the text, once the lines at the foot are gone", async () => {
  await titles([0, ["P1"]]);
  const text = feet(0)[0].text;
  text.replace(0, text.chars.length, "Own photo, 2024");
  await session.changeStyle("american-chemical-society");
  const [f] = feet(0);
  open(0);
  doc.at(f, "2024");                                           // a box that was the slide's own is one like any other
  await session.insert(["P2"]);
  assert.equal(f.string, "Own photo, 2024 [1]");
  await quiet();
});

both("a presentation's first citation: the reference goes to the foot of the open slide, nothing into its text", async () => {
  assert.equal(await session.losesMarkers("slide-titles"), 0);
  open(2);
  const r = await session.insert(["P1"]);
  assert.equal(doc.slides[2].shapes[0].string, "Slide 2 says this.");
  assert.match(feet(2)[0].string, /^Bruna, J\./);
  assert.deepEqual([r.already, r.status.text], [false, "1 reference on 1 slide."]);
  assert.deepEqual((await session.insert(["P1"])).already, true);
  assert.equal((await session.insert(["P1", "P2"])).already, false);
  assert.equal(feet(2)[0].string.split("\n").length, 2);
  await quiet();
});

both("slides with numbers in a presentation with the slide style: their citations go to the foot, and that is told", async () => {
  await mark(1, ["P2"]); await mark(2, ["P3"]); await mark(2, ["P1"]);
  const from = doc.slides.slice(1, 3).map((s) => s.shapes[0]);
  setup({ web: doc.web });
  await titles([0, ["P1"]]);
  from.forEach((x, i) => { doc.slides[2 + i].shapes.length = 0; x.copy(doc.slides[2 + i]); });
  const r = await session.refresh();
  assert.deepEqual(r.repairs, [{ text: "Slides 3 and 4: the citations went out of the text and to the foot of the slide, as this presentation's style has them.",
    problem: true, moved: true }]);
  assert.deepEqual(doc.slides.slice(2).map((s) => s.shapes[0].string), ["Slide 1 says this.", "Slide 2 says this."]);
  assert.equal(feet(3)[0].string.split("\n").length, 2);
  await quiet();
});

both("slides from a file with numbers in a presentation without a style: the first citation there leaves them in the text", async () => {
  await mark(1, ["P2"]);
  doc.tags.delete("FLOR_STYLE");
  assert.equal(await session.citesAtFoot({ style: null }), false);
  open(0);
  doc.at(doc.slides[0].shapes[0], "says");
  await session.insert(["P1"]);
  assert.equal(JSON.parse(doc.tags.get("FLOR_STYLE")).id, "american-chemical-society");
  assert.deepEqual(doc.slides.slice(0, 2).map((s) => s.shapes[0].string), ["Slide 0 says [1] this.", "Slide 1 says this [2]."]);
  await quiet();
});

both("what is told: how many lists, and the papers behind the last one", async () => {
  await mark(0, ["P1"]); await mark(1, ["P2"]); await mark(2, ["P3"]); await mark(3, ["P4", "P1"]);
  assert.equal(await session.losesMarkers("slide-titles"), 4);
  open(0); let r = await session.addReferences();                 // one list, at the end: it has all papers
  assert.deepEqual([r.status.text, r.news], ["4 references on 4 slides.", []]);
  open(1); r = await session.addReferences();
  assert.deepEqual([r.status.text, r.news], ["4 references on 4 slides, in 2 lists with their own numbers.", []]);
  doc.slides.splice(5, 1);                                     // the last list is deleted, the one before it is the only one then
  r = await session.refresh();
  assert.deepEqual([lists(), r.status.text, r.news], [[2], "4 references on 4 slides.", []]);
  open(3); await session.addReferences();                      // 0 1 L 2 L 3
  r = await session.refresh();
  assert.deepEqual(lists(), [2, 4]);
  assert.deepEqual(r.news, ["Slide 6 comes after the last References slide, so the 2 references there are in no list. " +
    "To give them a list, click slide 6, then Add References Slide."]);
  open(5); r = await session.addReferences();
  assert.deepEqual([lists(), r.news], [[2, 4, 6], []]);
  assert.equal(doc.slides[5].shapes[0].string, "Slide 3 says this [1, 2].");
});

test("a slide from a presentation with the slide style, in one with numbers: its lines stay, and that is told", async () => {
  setup({});
  await titles([0, ["P1"]]);
  const [from] = feet(0);
  setup({});
  await mark(0, ["P2"]);
  from.copy(doc.slides[1]);
  const r = await session.refresh();
  assert.match(r.news[0], /^Slide 2: the references at the foot come from a presentation with another style\./);
  assert.match(feet(1)[0].string, /^Bruna/);
  assert.equal(r.status.text, "1 reference on 1 slide.");
  await session.changeStyle("slide-titles");                    // and this makes them citations again
  assert.equal((await session.refresh()).status.text, "2 references on 2 slides.");
});

for (const web of [false, true]) {
  test(`boxes that fit their text: lists split by the slide, and the foot keeps its lower edge${web ? " (web)" : ""}`, async () => {
    setup({ grows: true, web });
    await mark(0, ["P1", "P2"]);
    await session.addReferences();
    await mark(1, ["P3", "P4", "P5"]);                           // the box is only as high as its two lines
    assert.equal(lists().length, 1);
    await mark(2, range(6, 73));
    assert.ok(lists().length > 1);
    await quiet();
    setup({ grows: true, web });
    await titles([1, ["P1"]]);
    const low = () => feet(1)[0].top + feet(1)[0].height;
    const was = low();
    await session.insert(["P2", "P3"]);
    assert.ok(Math.abs(low() - was) < 1.5, `${low()} ${was}`);
    await quiet();
  });
}

test("a long title on a new box is cut for its own font at once", async () => {
  setup({});
  LIBRARY.LONG = { ...paper(9), id: "LONG", title: "Sorption of small polar molecules from humid air on activated carbon made from wood and from coconut shells at room temperature and above" };
  await titles([1, ["LONG"]]);
  assert.match(feet(1)[0].string, /…/);
  doc.writes.length = 0;
  await session.refresh();
  assert.deepEqual(doc.writes, []);
  await quiet();
});

test("older PowerPoint: a list goes on at the end; a second list only at the end", async () => {
  setup({ version: 5 });
  await mark(0, range(0, 73));
  await session.addReferences();
  assert.ok(lists().length > 1);
  await quiet();
  setup({ version: 5 });
  await mark(0, range(0, 73));
  await deck.addReferencesSlide();
  doc.addSlide("Backup, says this.");
  await session.refresh();
  assert.ok(lists().length > 1 && lists()[0] === 4 && lists()[1] === 6, `${lists()}`);       // at the end, and still one list
  assert.equal(new Set(lists().flatMap(entries)).size, 73);
  await quiet();
  open(1);
  await assert.rejects(session.addReferences(), /only add a slide at the end/);
});

test("talks with masters of their own: a new list takes the look of the slides before it", async () => {
  setup({});
  doc.slides.slice(2).forEach((s) => { s.master = "M2"; });
  await mark(0, ["P1"]); await mark(3, ["P2"]);
  await session.addReferences();
  open(1); await session.addReferences();
  assert.deepEqual(lists().map((i) => doc.slides[i].master), ["M1", "M2"]);
});

test("the web: a slide that won't open leaves no empty slide behind", async () => {
  setup({ web: true });
  await mark(0, range(0, 73));
  await session.addReferences();
  const n = doc.slides.length;
  for (const i of lists().slice(1).reverse()) doc.slides.splice(i, 1);
  open(0);
  doc.stuck = true;
  await assert.rejects(session.refresh(), /didn't open the slide/);
  doc.stuck = false;
  await session.refresh();
  assert.equal(doc.slides.length, n);
});

both("titles at the foot: a paper without data keeps its line, also in the list", async () => {
  await titles([0, ["P1"]], [1, ["P2"]]);
  await session.addReferences();
  session.connect(null);
  const items = JSON.parse(doc.tags.get("FLOR_ITEMS"));
  delete items.P2;
  doc.tags.set("FLOR_ITEMS", JSON.stringify(items));
  const r = await session.refresh();
  assert.match(r.status.text, /1 cited reference isn't stored in this file/);
  assert.deepEqual(entries(4).map((l) => l.slice(0, 5)), ["Bruna", "Carra"]);
  assert.match(feet(1)[0].string, /^Carra, J\./);
  doc.writes.length = 0;
  await session.refresh();
  assert.deepEqual(doc.writes, []);
});

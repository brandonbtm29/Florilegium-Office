// The slide style, a list per talk and long lists, when something is missing, stops halfway or was moved about: each of these was
// a fault once.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Shape } from "./fake-powerpoint.mjs";
import { both, deck, doc, entries, feet, high, LIBRARY, listBox, lists, mark, open, quiet, session, setup, titles } from "./slides-fake.mjs";

const range = (from, to) => Array.from({ length: to - from + 1 }, (_x, n) => `P${from + n}`);
const cited = () => JSON.parse(doc.tags.get("FLOR_CITED")).slice().sort();
const items = () => JSON.parse(doc.tags.get("FLOR_ITEMS"));
const forget = (...ids) => {                                  // the file doesn't have these papers' data
  doc.tags.set("FLOR_ITEMS", JSON.stringify(Object.fromEntries(Object.entries(items()).filter(([id]) => !ids.includes(id)))));
};
const line = (n) => new RegExp(`dye ${n} on carbon`);
const say = (r) => [...r.repairs.map((x) => x.text), ...r.news, r.status.text].join("\n");
const numbered = (list) => doc.slides.flatMap((s, i) => (list(s) ? [i] : []));
const more = () => numbered((s) => (s.tags.get("FLOR_REFSLIDE") || "").startsWith("2:"));

// ------------------------------------------------------------------ papers whose data the file doesn't have
both("a marker whose paper isn't in the file stays, with its line, until the data is there", async () => {
  await mark(0, ["P1", "P2"]);
  await mark(1, ["P3"]);
  forget("P1");
  session.connect(null);
  let r = await session.changeStyle("slide-titles");
  assert.equal(doc.slides[0].shapes[0].string, "Slide 0 says this [1, 2].");
  assert.equal(doc.slides[0].shapes.filter((s) => s.tags.has("FLOR_FOOTER")).length, 1, "what the slide said of its papers");
  assert.match(say(r), /Slide 1: \[1, 2\] stays in the text, because this file doesn't have all of the papers/);
  assert.equal(doc.slides[1].shapes[0].string, "Slide 1 says this.");
  assert.match(feet(1)[0].string, line(3));
  doc.writes.length = doc.tagWrites.length = 0;
  await session.refresh();
  assert.deepEqual([doc.writes, doc.tagWrites], [[], []]);
  session.connect("http://127.0.0.1");
  r = await session.refresh();
  assert.equal(doc.slides[0].shapes[0].string, "Slide 0 says this.");
  assert.match(feet(0)[0].string, /dye 1 on carbon[^]*dye 2 on carbon/);
  assert.deepEqual(cited(), ["P1", "P2", "P3"]);
  assert.equal(doc.slides[0].shapes.filter((s) => s.tags.has("FLOR_FOOTER")).length, 0);
  await quiet();
});

both("a box pasted over the slide's own, with papers the file doesn't have: their lines stay as they are", async () => {
  await titles([0, ["P1", "P2"]], [1, ["P3"]]);
  const had = feet(0)[0].string;
  feet(0)[0].copy(doc.slides[1]);
  doc.slides[0].shapes.splice(1, 1);
  forget("P1", "P2");
  session.connect(null);
  await session.refresh();
  assert.equal(feet(1).length, 1);
  assert.equal(feet(1)[0].string.split("\n").slice(1).join("\n"), had);
  session.connect("http://127.0.0.1");
  await session.refresh();
  assert.deepEqual(cited(), ["P1", "P2", "P3"]);
  await quiet();
});

// ------------------------------------------------------------------ the person's own words
both("words typed into a marker: when it goes to the foot, that is told", async () => {
  await mark(0, ["P1"]);
  doc.slides[0].shapes[0].edit("[1]", "[1, but see Fig. 3]");
  const r = await session.changeStyle("slide-titles");
  assert.equal(doc.slides[0].shapes[0].string, "Slide 0 says this.");
  assert.match(say(r), /“\[1, but see Fig\. 3\]” went out of the text together with its citation\. If you need your words in it, type them again\./);
  assert.match(feet(0)[0].string, line(1));
});

both("words typed into a line of a box that was pasted over the slide's own: told, and one box stays", async () => {
  await titles([0, ["P1"]], [1, ["P3"]]);
  feet(0)[0].copy(doc.slides[1]).edit("Sorption", "Sorption (is Fig. 3 wrong?)");
  const r = await session.refresh();
  assert.match(say(r), /Slide 2: the line of Bruna and Lee 2001 was changed by hand: “[^”]*is Fig\. 3 wrong/);
  assert.equal(feet(1).length, 1);
  assert.match(feet(1)[0].string, /dye 3 on carbon[^]*dye 1 on carbon/);
  await quiet();
});

both("a second box that the slide's own reaches when it grows becomes part of it at once", async () => {
  await titles([0, ["P1"]], [1, ["P3"]]);
  const box = feet(1)[0].copy(doc.slides[0]);
  box.top -= 40;
  await session.refresh();
  assert.equal(feet(0).length, 2, "it lies above, on nothing");
  open(0);
  await session.insert(["P5", "P6", "P7", "P8"]);
  assert.equal(feet(0).length, 1);
  assert.deepEqual(cited(), ["P1", "P3", "P5", "P6", "P7", "P8"]);
  await quiet();
});

both("a box whose text was deleted takes the next paper", async () => {
  await titles([0, ["P1"]]);
  const { text } = feet(0)[0];
  text.replace(0, text.chars.length, "");
  await session.insert(["P2"]);
  assert.match(feet(0)[0].string, line(2));
  assert.equal(feet(0)[0].text.look("size"), 12);
  await quiet();
});

both("two markers with a space between them, and nothing else in the box", async () => {
  await mark(0, ["P1"]);
  const box = doc.slides[0].shapes[0];
  box.text.replace(0, box.text.toString().indexOf("["), "");
  doc.at(box, "[1]");
  await session.insert(["P2"]);
  box.text.replace(box.string.length - 1, 1, "");
  assert.equal(box.string, "[1] [2]");
  await session.changeStyle("slide-titles");
  assert.equal(box.string.trim(), "");
  assert.equal(feet(0)[0].string.split("\n").length, 2);
  await quiet();
});

both("a marker that goes takes its link along, also where the link had spread", async () => {
  await mark(0, ["P1"]);
  const { text } = doc.slides[0].shapes[0];
  const last = text.chars.length - 1;
  text.chars[last].link = text.chars[last - 1].link;           // the full stop is in the link too
  await session.changeStyle("slide-titles");
  assert.deepEqual([text.toString(), text.links], ["Slide 0 says this.", []]);
});

// ------------------------------------------------------------------ stopped halfway
for (const web of [false, true]) {
  test(`a change of style that stops at any round trip loses no paper${web ? " (web)" : ""}`, async () => {
    let stopped = 0;
    for (let k = 1, last = false; !last; k++) {
      setup({ web });
      await mark(0, ["P1", "P2"]);
      await mark(1, ["P3"]);
      const at = doc.syncs + k;
      doc.failAt = at;
      await session.changeStyle("slide-titles").catch(() => { stopped += 1; });
      last = doc.syncs < at;
      doc.failAt = 0;
      await session.changeStyle("slide-titles");
      assert.deepEqual(cited(), ["P1", "P2", "P3"], `stopped at ${k}`);
      assert.deepEqual([0, 1].map((i) => feet(i).map((f) => f.string.split("\n").length)), [[2], [1]], `stopped at ${k}`);
    }
    assert.ok(stopped > 10, `${stopped}`);
  });

  test(`typed into the box while a paper goes in: both are there, at any round trip${web ? " (web)" : ""}`, async () => {
    for (let k = 1, typed = true; typed; k++) {
      setup({ web });
      await titles([1, ["P3"]], [0, ["P1", "P2"]]);
      const { text } = feet(0)[0];
      const at = doc.syncs + k;
      typed = false;
      doc.onSync = (n) => { if (n === at) { typed = true; text.replace(text.chars.length, 0, " (my words)"); } };
      await session.insert(["P9"]);
      doc.onSync = null;
      await session.refresh();
      if (typed) assert.match(feet(0)[0].string, /my words/, `typed at ${k}`);
      assert.deepEqual(cited(), ["P1", "P2", "P3", "P9"], `typed at ${k}`);
    }
  });
}

test("typed into a second box with the same lines, right before it goes: the words stay", async () => {
  const lost = [];                                           // the round trips at which nobody can see it: right between the last look and that
  for (let k = 1, typed = true; typed; k++) {
    setup({});
    await titles([1, ["P3"]], [0, ["P1", "P2"]]);
    const { text } = feet(0)[0].copy(doc.slides[0]);
    const at = doc.syncs + k;
    typed = false;
    doc.onSync = (n) => {
      if (n !== at) return;
      typed = feet(0).some((f) => f.text === text) || "gone";
      text.replace(text.chars.length, 0, " (my words)");
    };
    await session.insert(["P9"]);
    doc.onSync = null;
    await session.refresh();
    if (typed === true && !feet(0).some((f) => /my words/.test(f.string))) lost.push(k);
    assert.deepEqual(cited(), ["P1", "P2", "P3", "P9"], `typed at ${k}`);
    await quiet();
  }
  assert.ok(lost.length <= 1, lost.join());
});

test("a paper goes on the slide that was open when it was inserted, also at the second try", async () => {
  const on = [];                                               // for each round trip at which the person types, and then clicks slide 3
  for (let k = 1; k < 25; k++) {
    setup({});
    await titles([0, ["P1"]]);
    const { text } = feet(0)[0];
    const at = doc.syncs + k;
    doc.onSync = (n) => { if (n === at) { text.replace(text.chars.length, 0, " (my words)"); open(2); } };
    await session.insert(["P9"]);
    doc.onSync = null;
    on.push([0, 2].filter((i) => feet(i).some((f) => line(9).test(f.string))).join());
  }
  assert.match(on.join(" "), /^(2 )+(0 )+0$/, "from the moment it knows the slide, the paper goes there");
});

test("typed into the box again and again: the paper isn't in, and the message says so", async () => {
  setup({});
  await titles([0, ["P1"]]);
  const { text } = feet(0)[0];
  doc.onSync = () => { text.replace(text.chars.length, 0, "x"); };
  await assert.rejects(session.insert(["P9"]), /so it isn't cited\. Insert it again\./);
  doc.onSync = null;
  assert.deepEqual(cited(), ["P1"]);
});

both("PowerPoint adds no slide for the rest of a list: the citations go in all the same, and that is told", async () => {
  await titles([0, ["P1"]]);
  await session.addReferences();
  open(1);
  doc.noSlides = true;
  const r = await session.insert(range(10, 45));
  assert.equal(feet(1)[0].string.split("\n").length, 36);
  assert.equal(entries(lists()[0]).length, 37);
  assert.deepEqual([r.status.problem, /too long for its slide/.test(r.status.text)], [true, true]);
  doc.noSlides = false;
  await session.refresh();
  assert.ok(lists().length > 1 && lists().every((i) => high(i) <= 540 - listBox(i).top));
  await quiet();
});

test("an error while a slide is added leaves no empty slide behind", async () => {
  for (const web of [false, true]) {
    let stopped = 0;
    for (let k = 1; k < 40; k++) {
      setup({ web });
      await titles([0, range(1, 9)]);
      const had = doc.slides.length;
      doc.failAt = doc.syncs + k;
      await session.addReferences().then(() => {}, () => { stopped += 1; });
      doc.failAt = 0;
      const bare = doc.slides.slice(had).filter((s) => !s.shapes.some((x) => x.tags.has("FLOR_REFLIST")));
      if (bare.length) assert.deepEqual([bare.length, bare[0].shapes.length], [0, 0], `stopped at ${k}`);
    }
    assert.ok(stopped > 5);
  }
});

// ------------------------------------------------------------------ several talks
const twoTalks = async (first, second) => {                   // slides 1 and 2, list, slides 3 and 4, list
  await mark(0, first);
  await mark(2, second);
  await session.addReferences();
  open(1);
  await session.addReferences();
};

both("the first slide of a long list is deleted: the rest is that talk's list, and the talk before keeps its own", async () => {
  await twoTalks(["P1", "P2", "P3"], range(10, 45));
  assert.deepEqual([lists(), more()], [[2, 5, 6], [6]]);
  doc.slides.splice(5, 1);
  await session.refresh();
  assert.deepEqual(lists(), [2, 5, 6]);
  assert.deepEqual([entries(2).length, entries(5).length + entries(6).length], [3, 36]);
  assert.match(doc.slides[3].shapes[0].string, /\[1–36\]/);
  await quiet();
});

both("a list gets shorter, with another talk's slide between its pages: one Update puts all of it right", async () => {
  await twoTalks(range(1, 34), ["P60"]);
  assert.deepEqual([lists(), more()], [[2, 3, 6], [3]]);
  const [s] = doc.slides.splice(4, 1);                         // a slide of the second talk goes between the two pages
  doc.slides.splice(3, 0, s);
  await session.refresh();
  assert.match(doc.slides[3].shapes[0].string, /\[35\]/);
  doc.slides[0].shapes[0].edit("[1–34]", "");
  open(1);
  doc.at(doc.slides[1].shapes[0], "this");
  const r = await session.insert(["P1"]);
  assert.deepEqual(lists(), [2, 5]);
  assert.match(doc.slides[3].shapes[0].string, /\[1\]/, "the second talk's first paper now");
  assert.deepEqual([entries(2).length, entries(5).length], [1, 1]);
  assert.match(say(r), /a slide that only had the end of it was deleted/);
  await quiet();
});

both("a slide with the end of a list that has something new on it stays, and that is told", async () => {
  await twoTalks(range(1, 34), ["P60"]);
  doc.slides[3].shapes.push(new Shape(doc, doc.slides[3], "Thank you!"));
  doc.slides[0].shapes[0].edit("[1–34]", "");
  await mark(1, ["P1"]);
  const r = await session.refresh();
  assert.deepEqual(lists(), [2, 3, 6]);
  assert.ok(doc.slides[3].shapes.some((x) => x.string === "Thank you!"));
  assert.match(say(r), /Slide 4: nothing is left for the References list there, because the one before it has all papers of the talk/);
  await quiet();
});

both("messages name the slides as they are after a list got shorter", async () => {
  await twoTalks(range(1, 34), ["P60"]);
  doc.slides[0].shapes[0].edit("[1–34]", "");
  doc.slides[4].shapes[0].edit("[1]", "[1, see]");
  const r = await session.refresh();
  assert.equal(lists().length, 2);
  assert.match(doc.slides[3].shapes[0].string, /\[1\]/);
  assert.match(say(r), /Slide 4: “\[1, see\]” was changed by hand/);
});

// ------------------------------------------------------------------ how a list is divided
both("a list whose box was moved down: one Update makes all the slides it needs", async () => {
  for (const n of [55, 65, 75]) {
    setup({ web: doc.web });
    await titles([0, ["P0"]]);
    await session.addReferences();
    listBox(4).top = 60;
    open(1);
    await session.insert(range(1, n));
    assert.ok(lists().every((i) => high(i) <= 540 - listBox(i).top), `${n} papers`);
    const all = doc.slides.length;
    await quiet(/the lines at the foot need more room/);
    assert.equal(doc.slides.length, all);
  }
});

both("a list put at the foot of its slide, or in a low box, doesn't get a slide for each paper", async () => {
  await titles([0, range(1, 8)]);
  await session.addReferences();
  Object.assign(listBox(4), { top: 470, height: 60 });
  await session.refresh();
  assert.deepEqual(lists(), [4]);
  assert.equal(entries(4).length, 8);
  const r = await quiet(/runs off its slide/);
  assert.deepEqual(r.repairs.map((l) => [l.text.slice(0, 44), l.problem]), [["Slide 5: the References list runs off its sl", true]]);
});

both("a further slide of a list in larger letters gets as much as fits on it, and its own size stays", async () => {
  await mark(0, range(1, 60));
  await session.addReferences();
  assert.equal(lists().length, 2);
  const { text } = listBox(lists()[1]);
  text.chars.slice("References".length + 1).forEach((c) => { c.size = 18; });
  await session.refresh();
  assert.ok(lists().every((i) => high(i) <= 540 - listBox(i).top));
  assert.equal(listBox(lists()[1]).text.look("size", 12, 20), 18);
  await quiet();
});

both("all slides of a list have the same letters, heading and entries, also when the list came first", async () => {
  await session.addReferences();
  open(0);
  await session.insert(range(1, 40));
  assert.ok(lists().length > 2);
  assert.deepEqual(new Set(lists().map((i) => [listBox(i).text.look("size", 0, 10), listBox(i).text.look("size", 11, 5)].join())), new Set(["21,14"]));
});

both("the empty title of a layout goes from a new References slide, what the design brings else stays", async () => {
  doc.places = [{ kind: "Title" }, { kind: "Footer", text: "Group meeting" }];
  await titles([0, range(1, 40)]);
  await session.addReferences();
  assert.ok(lists().length > 2);
  lists().forEach((i) => assert.deepEqual(doc.slides[i].shapes.map((s) => s.kind || s.string.slice(0, 10)), ["Footer", "References"]));
  open(0);
  const { text } = feet(0)[0];
  text.replace(0, text.chars.length, "");
  await session.insert(["P1"]);
  assert.equal(lists().length, 1, "the date and the like don't keep a slide");
});

// ------------------------------------------------------------------ where the box goes
both("the box stands above the date, and above a caption low on the slide", async () => {
  const add = (i, text, place, type) => doc.slides[i].shapes.push(new Shape(doc, doc.slides[i], text, { left: 60, width: 200, height: 20, ...place, type }));
  add(0, "31 December", { top: 505 }, "Placeholder");
  add(1, "Adapted from a talk", { top: 480 }, "TextBox");
  add(2, "Far up", { top: 200 }, "TextBox");
  await titles([0, ["P1", "P2"]], [1, ["P1"]], [2, ["P1"]]);
  const low = (i) => feet(i)[0].top + feet(i)[0].height;
  assert.ok(low(0) <= 505 && low(1) <= 480 && low(2) > 505, [0, 1, 2].map(low).join());
  await quiet();
});

test("4:3 slides in a PowerPoint that can't say how large they are: known by the slide master", async () => {
  for (const [size, master] of [[[720, 540], [36, 648, 491, 38]], [[960, 540], [66, 828, 500.5, 28.75]], [[720, 405], [49.5, 621, 375.4, 21.6]]]) {
    setup({ version: 9 });
    doc.size = size;
    const [left, width, top, height] = master;
    doc.master = [new Shape(doc, {}, "Title", { left, width, top: 20, height: 80 }), new Shape(doc, {}, "1", { left, width: 100, top, height })];
    await titles([0, ["P1"]]);
    const [f] = feet(0);
    assert.ok(f.left + f.width <= size[0] && f.top + f.height <= size[1] && f.top > size[1] * 0.8, `${size}: ${f.left}+${f.width}, ${f.top}+${f.height}`);
  }
});

// ------------------------------------------------------------------ copy, cut and paste
test("the web loses the tag of a box that is cut and pasted: known again by its lines", async () => {
  setup({ web: true });
  await titles([0, ["P1", "P2"]], [1, ["P3"]]);
  const pasted = feet(0)[0].copy(doc.slides[2]);
  pasted.tags.clear();
  doc.slides[0].shapes.splice(1, 1);
  const r = await session.refresh();
  assert.deepEqual([feet(2).length, r.repairs, cited()], [1, [], ["P1", "P2", "P3"]]);
  await quiet();
});

both("a line pasted as text in larger letters is cut to fit once", async () => {
  const long = { ...LIBRARY.P1, id: "P1", title: `${LIBRARY.P1.title}, and a good deal more about dyes, carbon and what a pore can hold of them in the end` };
  const had = LIBRARY.P1;
  LIBRARY.P1 = long;
  try {
    await titles([0, ["P1"]]);
    const text = feet(0)[0].string;
    doc.slides[1].shapes.push(new Shape(doc, doc.slides[1], text, { left: 24, top: 480, width: 912, height: 30 }));      // 18 points, as a new box has it
    await session.refresh();
    assert.equal(feet(1).length, 1);
    doc.writes.length = 0;
    await session.refresh();
    assert.deepEqual(doc.writes, []);
  } finally { LIBRARY.P1 = had; }
});

both("a talk copied into a new file: its lines at the foot are its citations there", async () => {
  await titles([0, ["P1", "P2"]], [1, ["P3"]]);
  ["FLOR_STYLE", "FLOR_ITEMS", "FLOR_MARKERS", "FLOR_CITED", "FLOR_LINES", "FLOR_LOCALE"].forEach((key) => doc.tags.delete(key));
  const r = await session.refresh();
  assert.equal(r.status.text, "3 references on 2 slides.");
  assert.equal(JSON.parse(doc.tags.get("FLOR_STYLE")).id, "slide-titles");
  assert.deepEqual(cited(), ["P1", "P2", "P3"]);
  await quiet();
});

both("lines from the slide style whose papers are cited on that slide with markers too aren't spoken of", async () => {
  await titles([0, ["P1"]]);
  const box = feet(0)[0];
  doc.slides[0].shapes.splice(1, 1);
  await session.changeStyle("american-chemical-society");
  await mark(0, ["P1"]);
  box.copy(doc.slides[0]);
  box.copy(doc.slides[1]);
  const { news } = await session.refresh();
  assert.equal(news.length, 1);
  assert.match(news[0], /^Slide 2: the references at the foot come from a presentation with another style/);
});

// ------------------------------------------------------------------ which slide is open
test("the web, with several slides selected: nobody can tell which one is open, so the person is asked to click one", async () => {
  setup({ web: true });
  await titles([1, ["P1"]]);
  open(3);
  doc.selection = [doc.slides[0].id, doc.slides[1].id];
  await assert.rejects(session.insert(["P2"]), /Click the slide that the paper belongs to first/);
  assert.deepEqual(cited(), ["P1"]);
  setup({});
  await titles([1, ["P1"]]);
  open(3);
  doc.selection = [doc.slides[0].id, doc.slides[1].id];
  await session.insert(["P2"]);
  assert.equal(feet(3).length, 1, "on the desktop the open one comes first");
});

test("a poster can have the list beside the rest: papers are cited there as anywhere", async () => {
  setup({}, 1);
  await titles([0, ["P1"]]);
  await session.addReferences();
  const list = listBox(1);
  doc.slides[0].shapes.push(list);
  list.slide = doc.slides[0];
  doc.slides.splice(1, 1);
  open(0);
  await session.insert(["P2"]);
  assert.equal(entries(0).length, 2);
  setup({});
  await titles([0, ["P1"]]);
  await session.addReferences();
  open(4);
  await assert.rejects(session.insert(["P2"]), /This is a References slide/);
});

test("a new References slide is shown: on the desktop it is opened", async () => {
  setup({});
  await titles([0, ["P1"]]);
  await session.addReferences();
  assert.equal(doc.open, doc.slides[4].id);
});

test("the web never answers when a slide should be opened: the older way does it, and is remembered", async () => {
  setup({ web: true });
  await titles([0, ["P1"]], [1, ["P2"]]);
  await session.addReferences();
  const { answer } = deck.timing;
  deck.timing.answer = 20;
  doc.hangs = true;
  open(0);
  await session.insert(["P3"]);
  assert.equal(entries(4).length, 3);
  assert.equal(doc.open, doc.slides[0].id);
  deck.timing.answer = answer;
  const t = Date.now();
  open(1);
  await session.insert(["P4"]);
  assert.ok(Date.now() - t < 2000, "not waited for again");
  assert.equal(entries(4).length, 4);
});

// ------------------------------------------------------------------ the box's place, and lists made to fit by hand
test("Enter pressed in the box at the foot, or a line deleted without its break: the box is where it was, and high enough", async () => {
  for (const grows of [false, true]) for (const web of [false, true]) for (const papers of [[], ["P7"]]) {
    for (const how of ["end", "middle", "twice", "gone"]) {
      setup({ grows, web });
      await titles([0, ["P1", "P2"]]);
      const [f] = feet(0);
      const { text } = f;
      const low = f.top + f.height;
      const [first] = f.string.split("\n");
      if (how === "end") text.replace(text.chars.length, 0, "\r\r\r");
      if (how === "middle") text.replace(first.length, 0, "\r\r");
      if (how === "twice") text.replace(text.chars.length, 0, `\r${first}`);
      if (how === "gone") text.replace(0, first.length, "");
      f.fit();
      if (papers.length) await session.insert(papers); else await session.refresh();
      const what = `${how}, ${grows ? "fits its text" : "stays as high"}, ${papers.length} more`;
      const need = 7.2 + f.string.split("\n").length * 12 * 1.2;
      assert.ok(f.height >= need - 0.5 && f.height < need + 24, `${what}: ${f.height} for ${need}`);
      assert.ok(Math.abs(f.top + f.height - low) < 2 || (how === "gone" && !papers.length), `${what}: ends at ${f.top + f.height}, not ${low}`);
      assert.ok(f.top + f.height <= 540, what);
      await quiet();
    }
  }
});

test("a long list that the person has made fit on its slide stays there; one that grows past it goes on", async () => {
  const squeeze = async (n, how) => {
    setup({ grows: true });
    await mark(0, range(1, n));
    await session.addReferences();
    const [first, ...rest] = lists();
    Object.assign(listBox(first), how);
    listBox(first).fit();
    for (const i of rest.reverse()) {                        // as 0.8.0 left it: all on one slide
      listBox(first).text.replace(listBox(first).text.chars.length, 0, `\r${listBox(i).text.toString().split("\r").slice(1).join("\r")}`);
      doc.slides.splice(i, 1);
    }
    listBox(first).fit();
    await quiet();
    return lists().map((i) => entries(i).length);
  };
  assert.deepEqual(await squeeze(36, { dense: 1.25 }), [36], "closer lines");
  assert.deepEqual(await squeeze(50, { dense: 2 }), [50], "two columns");
  assert.deepEqual(await squeeze(50, { auto: "AutoSizeTextToFitShape", height: 480 }), [50], "smaller letters by PowerPoint");
  assert.equal((await squeeze(36, {})).length, 2, "as it comes");
  await squeeze(36, { dense: 1.25 });
  await mark(1, range(40, 60));
  assert.equal(lists().length, 2);
  await quiet();
  setup({ grows: true });                                    // the same in the slide style
  await titles([0, range(1, 9)]);
  await session.addReferences();
  Object.assign(listBox(4), { dense: 2 }).fit();
  await titles([1, range(10, 14)]);
  assert.deepEqual([lists().length, entries(4).length], [1, 14]);
  await quiet();
});

test("slides like none of the usual ones, and PowerPoint can't say how large they are: no list is cut to fit", async () => {
  setup({ version: 9 });
  doc.size = [540, 780];
  doc.master = [new Shape(doc, {}, "Title", { left: 27, width: 486, top: 30, height: 100 }), new Shape(doc, {}, "1", { left: 27, width: 120, top: 723, height: 41 })];
  await mark(0, range(1, 34));
  await session.addReferences();
  assert.equal(lists().length, 1);
});

test("PowerPoint stops before a list's letters have their sizes: the next Update sees to it", async () => {
  for (const web of [false, true]) for (const k of web ? [31, 33, 35, 54] : [25, 27, 41, 48]) {
    setup({ web });
    await titles([0, range(1, 9)]);
    await session.addReferences();
    open(1);
    doc.failAt = doc.syncs + k;
    await session.insert(range(10, 12)).catch(() => {});
    doc.failAt = 0;
    await session.refresh();
    const i = lists()[0];
    assert.equal(listBox(i).text.look("size", listBox(i).text.toString().indexOf("doi.org"), 5), 12, `${web ? "web" : "desktop"}, round trip ${k}`);
    await quiet();
  }
});

// ------------------------------------------------------------------ whose line is it?
both("a line copied into another slide's box, whose first slide is then deleted, is still a citation", async () => {
  await titles([0, ["P1", "P2"]], [1, ["P3"]]);
  const [, second] = feet(0)[0].string.split("\n");
  const [f] = feet(1);
  f.text.replace(f.text.chars.length, 0, `\r${second}`);
  doc.slides.splice(0, 1);
  open(0);
  await session.refresh();
  assert.deepEqual(cited(), ["P2", "P3"]);
  await quiet();
});

test("the web loses the tag of a box that also holds the person's own words: its papers stay cited", async () => {
  const hands = [
    [["P1", "P2"], (b) => b.text.replace(b.text.chars.length, 0, "\rOwn photo")],
    [["P1"], (b) => b.text.replace(b.text.chars.length, 0, "\rOwn photo")],
    [["P1"], (b) => b.text.replace(0, 0, "Figure from: ")],
    [["P1", "P2"], (b) => b.edit("Sorption", "Sorption (see text)")],
  ];
  for (const [ids, change] of hands) for (const twice of [false, true]) {
    setup({ web: true });
    await titles([0, ids], ...(twice ? [[3, ids]] : []));
    const [box] = feet(0);
    change(box);
    const pasted = box.copy(doc.slides[1]);
    pasted.tags.clear();
    doc.slides[0].shapes.splice(1, 1);
    await session.refresh();
    if (twice && ids.length === 1) continue;                 // the line stands in another box too: it can be a caption
    if (!twice) assert.deepEqual([feet(1).length, cited()], [1, ids]);
    await quiet();
  }
});

test("the web loses the tag of a box with two lines joined by hand, and a copy of it stands on another slide: both stay cited", async () => {
  setup({ web: true });
  await titles([0, ["P1", "P2"]]);
  const [box] = feet(0);
  box.text.replace(box.string.indexOf("\n"), 1, "; ");
  box.copy(doc.slides[3]);
  const pasted = box.copy(doc.slides[1]);
  pasted.tags.clear();
  doc.slides[0].shapes.splice(1, 1);
  await session.refresh();
  assert.deepEqual([1, 3].map((i) => feet(i).length), [1, 1]);
  await quiet();
});

both("a caption that quotes a line, a list of key papers, and a label or title with the words of a web page's line are the person's", async () => {
  LIBRARY.W1 = { id: "W1", type: "webpage", title: "What is adsorption?", URL: "https://example.org/a" };
  LIBRARY.W2 = { id: "W2", type: "webpage", title: "How does activated carbon take all those dyes out of water?", URL: "https://example.org/b" };
  await titles([0, ["P1", "P2"]], [1, ["W1", "W2"]]);
  const [one, two] = feet(0)[0].string.split("\n");
  const add = (i, text, type = "TextBox") => { const s = new Shape(doc, doc.slides[i], text, { top: 300, width: 700, height: 60, type }); doc.slides[i].shapes.push(s); return s; };
  const theirs = [add(2, `Figure from: ${one}`), add(2, `Key papers\r${one}\r${two}`), add(3, "What is adsorption?"), add(3, "What is adsorption? An introduction", "Placeholder"),
    add(3, "How does activated carbon take all those dyes out of water?", "Placeholder")];
  const had = theirs.map((s) => s.string);
  await session.refresh();
  open(2);
  await session.insert(["P5"]);
  open(3);
  await session.insert(["P6"]);
  assert.deepEqual(theirs.map((s) => s.string), had);
  assert.deepEqual(theirs.map((s) => s.tags.size), [0, 0, 0, 0, 0]);
  assert.deepEqual([2, 3].map((i) => feet(i).map((f) => f.string.split("\n").length)), [[1], [1]]);
  await quiet();
});

test("a line moved to another slide while the person types there: left alone, and still cited at the next Update", async () => {
  const had = LIBRARY.P2;
  LIBRARY.P2 = { ...had, title: `${had.title}, and a good deal more about dyes, carbon and what a pore can hold of them in the end` };
  try {
    for (const web of [false, true]) for (const own of [false, true]) for (let k = 6; k < 21; k++) {
      setup({ web });
      await titles([0, ["P1", "P2"]], ...(own ? [[2, ["P3"]]] : []));
      if (own) feet(2)[0].width = 600;
      await session.refresh();
      const text = feet(0)[0].string.split("\n")[1];
      feet(0)[0].edit(`\r${text}`, "");
      const box = own ? feet(2)[0] : new Shape(doc, doc.slides[2], "", { top: 480, width: 700 });
      if (!own) doc.slides[2].shapes.push(box);
      box.text.replace(box.text.chars.length, 0, `${own ? "\r" : ""}${text}`);
      const at = doc.syncs + k;
      doc.onSync = (n) => { if (n === at) box.text.replace(box.text.chars.length, 0, " (adapted)"); };
      await session.refresh();
      doc.onSync = null;
      await session.refresh();
      assert.match(box.tags.get("FLOR_SOURCES") || "", /P2/, `${web ? "web" : "desktop"}, ${own ? "in a box that was there" : "a box of its own"}, round trip ${k}`);
    }
  } finally { LIBRARY.P2 = had; }
});

test("the texts can't be read once, right when a box has lost its tag: the next Update knows it", async () => {
  for (let k = 1; k < 12; k++) {
    setup({ web: true });
    await titles([0, ["P1", "P2"]], [1, ["P3"]]);
    feet(0)[0].copy(doc.slides[2]).tags.clear();
    doc.slides[0].shapes.splice(1, 1);
    doc.failAt = doc.syncs + k;
    await session.refresh().catch(() => {});
    doc.failAt = 0;
    await session.refresh();
    assert.deepEqual(cited(), ["P1", "P2", "P3"], `round trip ${k}`);
  }
});

// ------------------------------------------------------------------ what is told, and what a stop leaves
test("an Update that stops tells what it had overwritten and taken out by then, or the next one does", async () => {
  for (const web of [false, true]) for (let k = 1; k < 34; k++) {
    setup({ web });
    await titles([0, ["P1"]], [1, ["P2"]]);
    feet(0)[0].edit("Sorption", "Sorption (Fig. 3 is wrong!)");
    feet(1)[0].text.replace(0, feet(1)[0].string.length, "Own photo");
    doc.failAt = doc.syncs + k;
    const first = await session.refresh().then(say, (e) => (e.lines || []).map((l) => l.text).join("\n"));
    doc.failAt = 0;
    const all = `${first}\n${say(await session.refresh())}`;
    assert.match(all, /Fig\. 3 is wrong/, `${web ? "web" : "desktop"}, round trip ${k}`);
    assert.match(all, /Carra and Lee 2002/, `${web ? "web" : "desktop"}, round trip ${k}`);
  }
});

both("a paper that doesn't go in after three tries: what was found on other slides is told, once, and the lists don't have it", async () => {
  await titles([0, ["P1"]], [1, ["P2", "P3"]]);
  await session.addReferences();
  const [f] = feet(1);
  const at = f.text.toString().indexOf("\r");
  f.text.replace(at, f.text.chars.length - at, "");
  const { text } = feet(0)[0];
  open(0);
  doc.onSync = () => text.replace(text.chars.length, 0, "x");
  await assert.rejects(session.insert(["P9"]), (err) => {
    assert.match(err.message, /isn't cited\. Insert it again/);
    assert.equal(err.lines.filter((l) => /the line of Dolea and Lee 2003 isn't at the foot any more/.test(l.text)).length, 1);
    return true;
  });
  doc.onSync = null;
  assert.equal(entries(4).length, 2);
});

test("a marker that stays because its paper isn't in the file is told once, however often the paper to insert is tried", async () => {
  for (let k = 1; k < 25; k++) {
    setup({});
    await mark(0, ["P1"]);
    await mark(1, ["P2"]);
    forget("P2");
    session.connect(null);
    await session.changeStyle("slide-titles");
    doc.tags.set("FLOR_ITEMS", JSON.stringify({ ...items(), P9: LIBRARY.P9 }));
    open(0);
    const { text } = feet(0)[0];
    const at = doc.syncs + k;
    doc.onSync = (n) => { if (n === at) text.replace(text.chars.length, 0, "x"); };
    const { repairs } = await session.insert(["P9"]);
    doc.onSync = null;
    assert.equal(repairs.filter((l) => /\[2\] stays in the text/.test(l.text)).length, 1, `round trip ${k}`);
  }
});

both("words typed into a marker that has to wait for its paper: told when it goes in the end", async () => {
  await mark(0, ["P1"]);
  await mark(1, ["P2"]);
  doc.slides[0].shapes[0].edit("[1]", "[1, but see Fig. 3]");
  doc.slides[1].shapes[0].edit("[2]", "typed over it");
  forget("P1", "P2");
  session.connect(null);
  const first = say(await session.changeStyle("slide-titles"));
  assert.match(first, /\[1, but see Fig\. 3\] and \[\?\] stay in the text/);
  await session.refresh();                                   // the tag still knows what the marker said
  session.connect("http://127.0.0.1");
  const r = await session.refresh();
  assert.equal(doc.slides[0].shapes[0].string, "Slide 0 says this.");
  assert.match(say(r), /“\[1, but see Fig\. 3\]” went out of the text together with its citation/);
});

test("a PowerPoint without links, and an Update that stops: a marker's new text and what is noted of it go in together", async () => {
  for (const version of [9, 10]) for (let k = 1; k < 30; k++) {
    setup({ version });
    await mark(0, ["P1"]);
    await mark(1, ["P2"]);
    doc.failAt = doc.syncs + k;
    await session.changeStyle("apa").catch(() => {});
    doc.failAt = 0;
    await session.changeStyle("apa");
    assert.deepEqual(cited(), ["P1", "P2"], `1.${version}, round trip ${k}`);
  }
});

test("a long citation with names in a box that lost its tags isn't written a second time", async () => {
  setup({ web: true });
  await mark(0, range(11, 18));
  await session.changeStyle("apa");
  const box = doc.slides[0].shapes[0];
  const had = box.string;
  assert.ok(had.length > 150);
  const pasted = box.copy(doc.slides[1]);
  pasted.tags.clear();
  doc.slides[0].shapes.splice(0, 1);
  const r = await session.refresh();
  assert.equal(pasted.string, had);
  assert.deepEqual(r.repairs, []);
});

// ------------------------------------------------------------------ lists of several talks
both("a talk that was copied, and then a slide put between the pages of its list: still one list", async () => {
  await mark(0, range(1, 34));
  await mark(1, ["P60", "P1"]);
  await session.addReferences();
  assert.equal(lists().length, 2);
  doc.slides.forEach((s, i) => { s.id = `${700 + i}#${i}`; });          // in another file: new IDs, the same tags
  open(0);
  await session.refresh();
  const [s] = doc.slides.splice(1, 1);
  doc.slides.splice(4, 0, s);
  const r = await session.refresh();
  assert.equal(s.shapes[0].string, "Slide 1 says this [1, 35].");
  assert.equal(r.status.text, "35 references on 2 slides.");
  await quiet();
});

test("a PowerPoint that can't move slides: the last list doesn't go on behind slides whose papers have no list yet", async () => {
  setup({ version: 7 }, 2);
  await mark(0, ["P1"]);
  await session.addReferences();
  ["A", "B"].forEach((x) => doc.addSlide(`Slide ${x} says this.`));
  await mark(3, range(10, 30));
  open(4);
  await session.addReferences();
  const c = doc.addSlide("Slide C says this.");
  await mark(6, range(50, 80));
  const had = c.shapes[0].string;
  await mark(4, range(31, 48));
  assert.equal(c.shapes[0].string, had);
  assert.equal(lists().length, 2);
  await quiet(/runs off its slide/);
});

test("two talks from before each had a list of its own: said once, also when a paper is inserted", async () => {
  const two = async (isNext) => {
    setup({});
    await mark(0, ["P1", "P2"]);
    await mark(2, ["P3"]);
    await session.addReferences();
    const [list] = doc.slides.splice(4, 1);                  // as 0.8.0 left two decks in one: the whole list on both slides
    doc.slides.splice(isNext ? 3 : 1, 0, list);
    doc.duplicate(isNext ? 3 : 1);
    if (!isNext) doc.slides.push(...doc.slides.splice(2, 1));
    doc.tags.delete("FLOR_TALKS");
    return doc.slides.length;
  };
  await two(false);
  let r = await session.refresh();
  assert.match(r.status.text, /Each References slide has only the papers of its own talk now, and the numbers start at 1 in each\./);
  assert.ok(r.status.problem);
  assert.deepEqual(lists().map((i) => entries(i).length), [2, 1]);
  assert.equal((await quiet()).status.problem, false);
  await two(true);
  r = await mark(0, ["P5"]);
  assert.equal(r.repairs.filter((l) => l.problem && /Slide 5: nothing is left for the References list there.*You can delete that list, or the slide if nothing else is on it/.test(l.text)).length, 1);
  assert.deepEqual((await session.refresh()).repairs, []);
  setup({});                                                 // two talks that cite the same papers, made now: nothing to say
  await mark(0, ["P1"]);
  await mark(1, ["P2"]);
  await session.addReferences();
  ["A", "B"].forEach((x) => doc.addSlide(`Slide ${x} says this.`));
  await mark(5, ["P1"]);
  await mark(6, ["P2"]);
  await session.addReferences();
  assert.equal(listBox(4).string, listBox(7).string);
  doc.slides[6].shapes[0].edit(" [2]", "");
  r = await session.refresh();
  assert.deepEqual(lists().map((i) => entries(i).length), [2, 1]);
  assert.doesNotMatch(r.status.text, /its own talk now/);
});

test("the web, with several slides selected: an Update comes back to the open one, and the cursor stands behind a new citation", async () => {
  setup({ web: true });
  await mark(0, ["P1"]);
  await mark(2, ["P2"]);
  await session.addReferences();
  open(1);
  doc.at(doc.slides[1].shapes[0], "this");
  doc.selection = [doc.slides[0].id, doc.slides[1].id];
  doc.selected = null;
  await session.insert(["P3"]);
  assert.equal(doc.open, doc.slides[1].id);
  assert.equal(doc.selected && doc.selected.start, "Slide 1 says this [2]".length);
  doc.selection = [doc.slides[0].id, doc.slides[1].id];
  LIBRARY.P1.title += "!";
  doc.slides[2].shapes[0].edit("[3]", "");
  await session.refresh();
  assert.equal(doc.open, doc.slides[1].id);
  LIBRARY.P1.title = LIBRARY.P1.title.slice(0, -1);
});

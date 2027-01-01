// The slide style and long lists, when the person goes on by hand: each of these was a fault that came up when the hand tests were gone
// through on the stand-in.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Shape } from "./fake-powerpoint.mjs";
import { both, doc, entries, feet, high, LIBRARY, listBox, lists, mark, open, quiet, session, setup, titles, undoable } from "./slides-fake.mjs";

const range = (from, to) => Array.from({ length: to - from + 1 }, (_x, n) => `P${from + n}`);
const line = (n) => new RegExp(`dye ${n} on carbon`);
const low = (f) => f.top + f.height;
const near = (a, b, what) => assert.ok(Math.abs(a - b) < 1, `${what}: ${a}, not ${b}`);
const type = (f, at, text) => {
  const { size } = f.text.chars[at] || {};
  f.text.replace(at, 0, text);
  if (!at) f.text.chars.slice(0, text.length).forEach((c) => { c.size = size; });
  f.fit();
};

const without = (f, k) => {                                  // the person deletes a line of a box
  const all = f.string.split("\n");
  f.edit(k ? `\r${all[k]}` : `${all[k]}\r`, "");
  f.fit();
};
const note = (i) => doc.slides[i].shapes.push(new Shape(doc, doc.slides[i], "Group meeting, 1 January", { top: 512, left: 60, width: 300, height: 20 }));

LIBRARY.LONG = { ...LIBRARY.P1, id: "LONG", title: `Sorption of made-up dyes on carbon ${"and on other things ".repeat(4)}in water` };      // a full line

// ------------------------------------------------------------------ where the box at the foot ends
test("words typed in front of a full line, a line of the person's own, more lines: the box ends where it did", async () => {
  for (const web of [false, true]) for (const isMoved of [false, true]) {
    const hands = { "in front": (f) => type(f, 0, "Figure from: "), own: (f) => type(f, f.text.chars.length, "\rOwn photo"),
      enter: (f) => type(f, f.text.chars.length, "\r"), both: (f) => { type(f, f.text.chars.length, "\rOwn photo"); type(f, 0, "Figure from: "); } };
    for (const [how, change] of Object.entries(hands)) for (const papers of [[], ["P7"]]) {
      setup({ web, grows: true });
      await titles([0, ["LONG"]]);
      const [f] = feet(0);
      assert.match(f.string, /…/);
      if (isMoved) f.top = 300;
      const had = low(f);
      change(f);
      if (papers.length) await session.insert(papers); else await session.refresh();
      const own = isMoved && /own|both/.test(how);           // nobody knows whether that line was there when the box was put there
      near(low(f), had + (own ? 14.4 : 0), `${how}, ${web ? "web" : "desktop"}, ${isMoved ? "moved, " : ""}${papers.length} more`);
      await quiet();
    }
  }
});

test("lines deleted, and new ones later: the box ends where it did and not higher each time", async () => {
  for (const web of [false, true]) {
    setup({ web, grows: true });
    await titles([0, ["P1", "P2", "P3"]]);
    const [f] = feet(0);
    const had = low(f);
    for (let n = 4; n < 8; n++) {
      f.text.replace(0, f.string.indexOf("\n") + 1, "");
      f.fit();
      await session.insert([`P${n}`]);
      near(low(f), had, `${n}`);
    }
    f.top -= 60;                                             // the person moves it: from then on it ends there
    await session.insert(["P9"]);
    near(low(f), had - 60, "moved");
    f.text.replace(0, f.string.indexOf("\n") + 1, "");
    f.fit();
    await session.insert(["P10"]);
    near(low(f), had - 60, "moved, and a line less");
    await quiet();
  }
});

test("an Undo that stops halfway, in the box at the foot or in the list: one Update puts all of it right", async () => {
  for (const web of [false, true]) for (const tags of [true, false]) for (const isNew of [false, true]) for (const isMoved of isNew ? [false] : [false, true]) {
    const states = [];
    for (let k = 0; !k || k < states.length; k++) {
      setup({ web, grows: true });
      await titles(...(isNew ? [] : [[0, ["P1"]]]), [1, ["P2"]]);
      if (isMoved) feet(0)[0].top = 300;
      const had = low(feet(isMoved ? 0 : 1)[0]);             // all boxes end there
      open(3);
      await session.addReferences();
      open(0);
      states.length = 0;
      undoable(states, { tags });
      await session.insert(["P3", "P4", "P5"]);
      doc.onSync = null;
      states[k]();
      const what = `${web ? "web" : "desktop"}, ${tags ? "with" : "without"} the tags, a ${isNew ? "new box" : isMoved ? "box that was moved" : "box with lines"}, step ${k} of ${states.length}`;
      await session.refresh();
      feet(0).forEach((f) => near(low(f), had, what));
      doc.writes.length = 0;
      await session.refresh();
      assert.deepEqual(doc.writes, [], what);
    }
    assert.ok(states.length > 2);
  }
});

test("an Undo of Add References Slide that stops halfway: the list gets its own letters again", async () => {
  const sizes = () => { const { text, string } = listBox(4); let at = 0; return string.split("\n").map((l) => { const { size } = text.chars[at] || {}; at += l.length + 1; return size; }); };
  for (const web of [false, true]) for (const tags of [true, false]) {
    const states = [];
    for (let k = 0; !k || k < states.length; k++) {
      setup({ web, grows: true });
      await titles([0, ["P1", "P2"]]);
      states.length = 0;
      undoable(states, { tags });
      await session.addReferences();
      doc.onSync = null;
      const had = sizes();
      states[k]();
      const from = doc.slides.length > 4 && listBox(4) && listBox(4).string.includes("\n") ? 1 : 0;      // a plain heading above papers can be the person's
      await session.refresh();
      const what = `${web ? "web" : "desktop"}, ${tags ? "with" : "without"} the tags, step ${k} of ${states.length}`;
      if (doc.slides.length > 4 && listBox(4)) assert.deepEqual(sizes().slice(from), had.slice(from), what);
    }
    assert.ok(states.length > 2);
  }
});

test("where the person puts the box it stays, also a line's height away or where it was once; and so does the bold they gave it", async () => {
  for (const web of [false, true]) {
    setup({ web, grows: true });
    await titles([0, ["P1"]]);
    const [f] = feet(0);
    for (const n of [2, 3, 4]) await session.insert([`P${n}`]);
    let next = 20;
    for (const by of [14.4, -28.8, 14.4, 10, -43.2, 3]) {
      f.top += by;
      const had = low(f);
      await session.refresh();
      near(low(f), had, `moved by ${by}`);
      await session.insert([`P${next++}`]);
      near(low(f), had, `moved by ${by}, and one more paper`);
      without(f, 0);
      await session.insert(["P5"]);
      without(f, f.string.split("\n").length - 1);
      await session.refresh();
      f.top = had - f.height;
      await session.refresh();
    }
    const at = f.string.indexOf("made-up");
    f.text.chars.slice(at, at + 7).forEach((c) => { c.bold = true; });
    type(f, f.text.chars.length, "\rOwn photo");
    f.top += 3;
    await session.refresh();
    assert.ok(f.text.chars.slice(at, at + 7).every((c) => c.bold));
    await quiet();
  }
});

test("the person moves the box back up after the typing, or its text stands at the lower edge: it ends where it did", async () => {
  for (const words of ["Figure from: ", "enter"]) for (const by of [0, 12, 14.4, 18, "text at the lower edge"]) {
    setup({ grows: true });
    await titles([0, ["LONG"]]);
    const [f] = feet(0);
    const had = low(f);
    if (words === "enter") type(f, f.text.chars.length, "\r"); else type(f, 0, words);
    near(low(f), had + 14.4, "longer");
    f.top -= typeof by === "number" ? by : 14.4;
    await session.refresh();
    near(low(f), had, `${words}, ${by}`);
    near(f.height, 21.6, "one line");
    await quiet();
  }
});

test("a box that PowerPoint doesn't fit gets only as high as its lines need; two equal lines of the person's own count as two", async () => {
  for (const fixed of ["AutoSizeNone", "AutoSizeTextToFitShape"]) {
    setup({ grows: true });
    await titles([0, ["P1", "P2", "P3"]]);
    const [f] = feet(0);
    const [top, had] = [f.top, low(f)];
    f.auto = fixed;
    for (let n = 4; n < 10; n++) {
      without(f, 0);
      await session.insert([`P${n}`]);
      near(f.top, top, `${fixed}, ${n}`);
      near(low(f), had, `${fixed}, ${n}`);
    }
  }
  setup({ grows: true });
  await titles([0, ["P1"]]);
  const [f] = feet(0);
  type(f, f.text.chars.length, "\rOwn photo\rOwn photo");
  await session.refresh();
  f.top = 300;
  const had = low(f);
  await session.insert(["P2"]);
  near(low(f), had, "equal lines");
});

test("a line that is a little longer by the reckoning than in PowerPoint: a box of many lines ends where it did, at once", async () => {
  setup({ grows: true });
  await titles([0, ["LONG", ...range(1, 19)]]);
  const [f] = feet(0);
  const [top, had] = [f.top, low(f)];
  const fit = Shape.prototype.fit;
  Shape.prototype.fit = function () { if (this === f) { this.top = f.top; this.height = had - top; } else fit.call(this); };      // it takes a line less
  try {
    type(f, 0, "Figure from: ");
    await session.refresh();
    near(low(f), had, "20 lines");
    await quiet();
  } finally { Shape.prototype.fit = fit; }
});

both("a box at the foot that is higher than its slide: said, and only then", async () => {
  await titles([0, range(1, 30)]);
  assert.deepEqual((await session.refresh()).repairs, []);
  const r = await session.insert(range(31, 40));
  const text = "Slide 1: the lines at the foot need more room than the slide has. Take some papers out, or make the letters smaller.";
  assert.deepEqual(r.repairs, [{ text, problem: true }]);
  await quiet(/need more room/);
  open(1);
  assert.deepEqual((await session.insert(range(41, 80))).repairs.map((l) => l.text), [text, text.replace("Slide 1", "Slide 2")]);
  for (const change of [{ dense: 1.25 }, { dense: 2 }, { auto: "AutoSizeTextToFitShape", top: 30, height: 490 }]) {      // closer lines, columns, smaller letters
    setup({ web: doc.web, grows: true });
    await titles([0, range(1, 40)]);
    Object.assign(feet(0)[0], change).fit();
    assert.deepEqual((await session.refresh()).repairs, [], JSON.stringify(change));
    await quiet();
  }
});

// ------------------------------------------------------------------ what Update says
both("a title changed by hand, and a line that is gone from one slide only, are told; a line that was moved isn't", async () => {
  await titles([0, ["P1"]], [1, ["P1", "P2"]]);
  feet(0)[0].edit("Sorption", "Adsorption");
  let r = await session.refresh();
  assert.deepEqual(r.repairs.map((l) => [/^Slide 1: the line of .* was changed by hand: “.*Adsorption.*”\. It's as the style has it again\.$/.test(l.text), l.problem]), [[true, true]]);
  const [f] = feet(1);
  const [one] = f.string.split("\n");
  f.edit(`${one}\r`, "");
  r = await session.refresh();
  assert.deepEqual(r.repairs.map((l) => [/^Slide 2: .* isn't at the foot any more\. It's still cited elsewhere/.test(l.text), l.problem]), [[true, true]]);
  await titles([2, ["P3", "P4"]], [3, ["P5"]]);
  const [from, to] = [feet(2)[0], feet(3)[0]];
  to.paste(from.cut(`\r${from.string.split("\n")[1]}`), "6, 51");
  assert.deepEqual(to.string.split("\n").length, 2);
  r = await session.refresh();
  assert.deepEqual(r.repairs.map((l) => l.problem), [false]);
  await quiet();
}, 4);

both("no word of a line that still stands on its slide, nor of a title that Refresh has cut itself", async () => {
  setup({ web: doc.web, grows: true });
  await titles([0, ["P1", "P2"]], [1, ["LONG"]]);
  const [a] = feet(0);
  const b = a.copy(doc.slides[0]);
  b.left = 480;
  for (const f of [a, b]) { f.width = 400; f.fit(); }
  without(a, 1);
  without(b, 0);
  assert.deepEqual((await session.refresh()).repairs, []);
  await quiet();
  const [f] = feet(1);
  type(f, 0, "Figure from: ");
  for (const tags of [true, false]) {
    const states = [];
    undoable(states, { tags });
    await session.refresh();                                 // the title is cut shorter
    doc.onSync = null;
    states[0]();                                             // and an Undo brings it back
    assert.deepEqual((await session.refresh()).repairs, [], `${tags ? "with" : "without"} the tags`);
    states[0]();
  }
  await session.refresh();
  f.edit(" and on other", "");                               // what the person has cut from it is told
  assert.match((await session.refresh()).repairs.map((l) => l.text).join(), /^Slide 2: the line of .* was changed by hand/);
});

both("a box pasted over the slide's own, with a line less: they don't come to stand on each other", async () => {
  for (const words of ["", "Figure from: "]) {
    setup({ web: doc.web, grows: true });
    await titles([0, ["P1", "P2"]], [1, ["P3"]]);
    const pasted = feet(0)[0].copy(doc.slides[1]);
    pasted.fit();
    without(pasted, 1);
    if (words) type(pasted, 0, words);
    const had = feet(1).map((f) => [f.top, f.height]);
    await quiet();
    assert.deepEqual(feet(1).map((f) => [f.top, f.height]), had);
  }
});

// ------------------------------------------------------------------ a box that lost its tags
both("a caption of the person's own with the very words of a box at the foot stays theirs, unless it is as wide", async () => {
  await titles([0, ["P1"]]);
  const [box] = feet(0);
  type(box, 0, "Figure from: ");
  await session.refresh();
  const caption = new Shape(doc, doc.slides[2], box.string, { top: 180, left: 60, width: 500, height: 30 });
  doc.slides[2].shapes.push(caption);
  await session.refresh();
  assert.deepEqual([feet(2).length, caption.string], [0, box.string]);
  caption.width = box.width;
  await session.refresh();
  assert.equal(feet(2).length, 1);
});

test("a pasted box without its tags counts, also with the person's words in it, as long as it looks like one", async () => {
  const hands = { plain: () => {}, "in front": (b) => type(b, 0, "Figure from: "), behind: (b) => type(b, b.text.chars.length, "\rOwn photo") };
  for (const [how, change] of Object.entries(hands)) for (const isNamed of [true, false]) for (const isLater of [false, true]) {
    setup({ web: true });
    await titles([0, ["P1"]]);
    open(3);
    await session.addReferences();
    const [box] = feet(0);
    if (!isLater) change(box);
    const pasted = box.copy(doc.slides[2]);
    pasted.tags.clear();
    if (isNamed) pasted.name = box.name;
    if (isLater) change(pasted);                             // without the name that is a caption: see slides-odd.test.mjs
    await session.refresh();
    const counts = isNamed || how === "plain" || !isLater;
    const what = `${how}, ${isNamed ? "named" : "no name"}, typed ${isLater ? "after" : "before"} it was copied`;
    assert.equal(feet(2).length, counts ? 1 : 0, what);
    open(2);
    await session.insert(["P2"]);
    assert.deepEqual(feet(2).map((b) => b.string.split("\n").length), counts ? [how === "behind" ? 3 : 2] : [1], what);
    await quiet();
  }
});

// ------------------------------------------------------------------ "Do not Autofit" on a References list
test("a list whose box PowerPoint doesn't fit any more: nothing moves as long as nothing changes", async () => {
  for (const web of [false, true]) for (const fixed of ["AutoSizeNone", "AutoSizeMixed"]) for (const n of [1, 2, 7, 14, 15, 16, 17, 18, 19, 20, 21, 30]) {
    setup({ web, grows: true });
    await titles([0, range(1, n)]);
    await session.addReferences();
    const had = lists().map((i) => entries(i).length);
    lists().forEach((i) => { listBox(i).auto = fixed; });
    await session.refresh();
    assert.deepEqual(lists().map((i) => entries(i).length), had, `${n} papers, ${fixed}`);
    await quiet();
  }
});

test("a list of one paper in a box that isn't fitted, and then many more: they go on to further slides, or to the caption below", async () => {
  for (const web of [false, true]) for (const fixed of ["AutoSizeNone", "AutoSizeMixed"]) {
    const grown = async (more) => {
      setup({ web, grows: true });
      await titles([0, ["P0"]]);
      await session.addReferences();
      listBox(4).auto = fixed;
      if (more) more();
      await titles([0, range(1, 23)], [1, range(24, 45)]);
      await quiet();
      return lists().map((i) => entries(i).length);
    };
    setup({ web, grows: true });
    await titles([0, range(0, 23)], [1, range(24, 45)]);
    open(3);
    await session.addReferences();
    const fresh = lists().map((i) => entries(i).length);
    assert.ok(fresh.length > 2);
    assert.deepEqual(await grown(), fresh);
    const caption = () => doc.slides[4].shapes.push(new Shape(doc, doc.slides[4], "Ask me for the files", { top: 300, left: 100, width: 300, height: 30 }));
    const [first, ...rest] = await grown(() => { listBox(4).height = 200; caption(); });
    assert.ok(first < fresh[0] / 2 + 2 && first > 1 && rest.length > 1, `${first} above the caption`);
  }
});

test("a list that runs off its slide and can't go on is told", async () => {
  setup({ version: 7 });                                     // a PowerPoint that can't move slides
  await mark(0, ["P0"]);
  await session.addReferences();
  doc.addSlide("Another talk.");
  await mark(5, ["P1"]);
  open(5);
  await session.addReferences();
  const r = await mark(1, range(2, 40));
  const long = { problem: true,
    text: "Slide 5: the References list runs off its slide. Move its box up, or make its letters smaller." };
  assert.deepEqual([r.repairs, lists()], [[long], [4, 6]]);
  await quiet(/runs off its slide/);
});

test("something below the list, and its box isn't fitted any more: nothing moves; and the list goes on above it, not behind it", async () => {
  for (const web of [false, true]) {
    setup({ web, grows: true });
    await titles([0, range(1, 13)]);
    await session.addReferences();
    const had = lists().map((i) => entries(i).length);
    assert.equal(had.length, 2);
    lists().forEach(note);
    await quiet();
    lists().forEach((i) => { listBox(i).auto = "AutoSizeNone"; });
    await quiet();
    assert.deepEqual(lists().map((i) => entries(i).length), had);
    setup({ web, grows: true });
    await titles([0, ["P0"]]);
    await session.addReferences();
    listBox(4).auto = "AutoSizeNone";
    note(4);
    await titles([1, range(1, 23)], [2, range(24, 45)]);
    await quiet();
    assert.deepEqual(lists().map((i) => entries(i).length), [11, 11, 11, 11, 2]);
    assert.ok(high(4) < 512 - 30);
  }
});

test("papers that come one by one to a list that isn't fitted: a second slide in time, and a second Refresh moves nothing", async () => {
  for (const [grows, height] of [[false, 480], [false, 510], [true, 0]]) {
    setup({ grows });
    await mark(0, range(1, 30));
    await session.addReferences();
    if (height) listBox(4).height = height; else listBox(4).auto = "AutoSizeNone";
    for (let n = 31; n < 36; n++) {
      await mark(1, [`P${n}`]);
      const had = lists().map((i) => entries(i).length);
      assert.equal(had.reduce((a, b) => a + b), n);
      assert.ok(30 + high(4) <= 540, `${n} papers, ${height}: ${had}`);
      await quiet();
      assert.deepEqual(lists().map((i) => entries(i).length), had, `${n} papers, ${height}`);
    }
  }
});

test("“Shrink text on overflow” on one slide of a list: nothing moves", async () => {
  for (const which of [0, 1]) {
    setup({ grows: true });
    await titles([0, range(1, 15)]);
    await session.addReferences();
    const had = lists().map((i) => entries(i).length);
    listBox(lists()[which]).auto = "AutoSizeTextToFitShape";
    await quiet();
    assert.deepEqual(lists().map((i) => entries(i).length), had);
  }
});

test("the last slide of a list that can't go on: in columns nothing is told, and what comes gets the letters the person gave it", async () => {
  setup({ version: 7, grows: true });                        // a PowerPoint that can't move slides
  await mark(0, range(1, 40));
  await session.addReferences();
  const other = doc.addSlide("Another talk.");
  open(6);
  await session.addReferences();
  await mark(doc.slides.indexOf(other), ["P80"]);
  await mark(1, range(41, 75));
  await quiet(/runs off its slide/);
  Object.assign(listBox(lists()[1]), { dense: 2 }).fit();
  await quiet();

  setup({ version: 7, grows: true });
  await titles([0, range(1, 20)]);
  await session.addReferences();
  const { text } = listBox(5);
  text.chars.slice(11).forEach((c) => { c.size = Math.round(c.size * 1.3); });
  const next = doc.addSlide("Another talk.");
  open(6);
  await session.addReferences();
  await titles([doc.slides.indexOf(next), ["P80"]], [2, range(50, 53)]);
  const sizes = new Set(text.toString().split("\r").reduce(([at, all], l) => [at + l.length + 1, / Lee/.test(l) ? [...all, text.chars[at].size] : all], [0, []])[1]);
  assert.deepEqual([...sizes], [18]);
  assert.equal(entries(5).length, 13);
});

// ------------------------------------------------------------------ markers that go out of the text
both("markers go out of the text with a space beside them: also where a line starts, several in a row, in any kind of line break", async () => {
  const cases = [["Foams\r# hold water well.", "Foams\nhold water well."], ["# Foams hold water.", "Foams hold water."], ["Foams\v# hold.\r# So do gels #.", "Foams\nhold.\nSo do gels."],
    ["# # Foams\r# # hold.", "Foams\nhold."], ["Foams #\rhold # water.", "Foams\nhold water."], ["Foams\r#\rhold.", "Foams\n\nhold."], ["Foams\u00A0# hold", "Foams hold"], ["Foams# hold", "Foams hold"]];
  for (const [text, after] of cases) {
    setup({ web: doc.web }, 2);
    const parts = text.split("#");
    const box = doc.slides[0].shapes[0];
    box.text.replace(0, box.text.chars.length, parts.join("\u0001"));
    for (let k = 1; k < parts.length; k++) {
      const at = box.text.toString().indexOf("\u0001");
      box.text.replace(at, 1, "");
      if (!doc.tags.has("FLOR_STYLE")) await session.changeStyle("american-chemical-society");
      open(0);
      doc.cursor = { shape: box, pos: at };
      await session.insert([`P${k}`]);
    }
    await session.changeStyle("slide-titles");
    assert.equal(box.string, after, JSON.stringify(text));
    await quiet();
  }
});

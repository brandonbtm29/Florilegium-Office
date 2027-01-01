// The slide style and long lists, when the person goes on by hand: each of these was a fault that came up when the hand tests were gone
// through on the stand-in.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Shape } from "./fake-powerpoint.mjs";
import { both, doc, entries, feet, LIBRARY, listBox, lists, mark, open, quiet, session, setup, titles, undoable } from "./slides-fake.mjs";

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
  for (const web of [false, true]) for (const tags of [true, false]) for (const isNew of [false, true]) {
    const states = [];
    for (let k = 0; !k || k < states.length; k++) {
      setup({ web, grows: true });
      await titles(...(isNew ? [] : [[0, ["P1"]]]), [1, ["P2"]]);
      const had = low(feet(1)[0]);                           // all boxes end there
      open(3);
      await session.addReferences();
      open(0);
      states.length = 0;
      undoable(states, { tags });
      await session.insert(["P3", "P4", "P5"]);
      doc.onSync = null;
      states[k]();
      const what = `${web ? "web" : "desktop"}, ${tags ? "with" : "without"} the tags, a ${isNew ? "new box" : "box with lines"}, step ${k} of ${states.length}`;
      await session.refresh();
      feet(0).forEach((f) => near(low(f), had, what));
      doc.writes.length = 0;
      await session.refresh();
      assert.deepEqual(doc.writes, [], what);
    }
    assert.ok(states.length > 2);
  }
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

// ------------------------------------------------------------------ a box that lost its tags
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
    text: "Slide 5: the References list runs off its slide, and Florilegium can't add another one for the rest. Move its box up, or make the letters smaller." };
  assert.deepEqual([r.repairs, lists()], [[long], [4, 6]]);
  await quiet(/runs off its slide/);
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

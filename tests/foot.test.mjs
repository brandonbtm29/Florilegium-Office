// The lines at the foot of a slide as citations: finding them again after hand edits, and what is written (shared/foot.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFoot, writeFoot, footIds, footTag, parseFoot } from "../shared/foot.js";

// Three made-up papers, their lines as pieces and as text.
const PIECES = {
  K: [{ t: "Kim, J. et al. Sorption of organic dyes on activated carbon. " }, { t: "Water Res.", italic: true }, { t: " " }, { t: "2020", bold: true }, { t: ", " }, { t: "175", italic: true }, { t: ", 115678" }],
  L: [{ t: "Lee, M. Zeolites for drying natural gas. " }, { t: "Langmuir", italic: true }, { t: " " }, { t: "2018", bold: true }, { t: ", " }, { t: "34", italic: true }, { t: ", 1–9" }],
  P: [{ t: "Park, S.; Cho, H. Porous networks that swell in water. " }, { t: "Langmuir", italic: true }, { t: " " }, { t: "2021", bold: true }, { t: ", " }, { t: "37", italic: true }, { t: ", 44–52" }],
};
const T = Object.fromEntries(Object.entries(PIECES).map(([id, p]) => [id, p.map((x) => x.t).join("")]));
const lines = (...ids) => ids.map((id) => ({ id, text: T[id] }));
const entry = (id) => PIECES[id] || null;
const apply = (text, edits) => edits.reduce((t, e) => t.slice(0, e.index) + e.text + t.slice(e.index + e.length), text);
const norm = (t) => t.replace(/\r\n|[\r\v]/g, "\n");

// Reads and writes a box, and checks what holds for every box: the edits give the text, they don't overlap, the runs sit on
// the right letters, and a second Refresh has nothing to do.
function refresh(text, had, { add = [], elsewhere = [], entries = entry } = {}) {
  const read = readFoot(text, had, elsewhere);
  const w = writeFoot(text, read, { add, entry: entries });
  const now = apply(text, w.edits);
  assert.equal(norm(now), w.text);
  w.edits.forEach((e, i) => { if (i) assert.ok(e.index + e.length <= w.edits[i - 1].index, "edits in order, last one first"); });
  for (const r of w.runs) {
    const t = w.text.substr(r.start, r.length);
    assert.ok(!r.italic || /^(Water Res\.|Langmuir|\d+)$/.test(t), t);
    assert.ok(!r.bold || /^\d{4}$/.test(t), t);
  }
  const again = writeFoot(now, readFoot(now, w.lines, elsewhere), { entry: entries });
  assert.deepEqual([again.edits, again.repairs, again.lines], [[], [], w.lines], "a second Refresh changes nothing");
  return { ...w, now, read, ids: footIds(read), kinds: w.repairs.map((r) => `${r.kind} ${r.ids}`) };
}

test("the tag", () => {
  assert.deepEqual(parseFoot(footTag(lines("K", "L"))), lines("K", "L"));
  assert.equal(footTag([]), null);
  assert.equal(footTag([], "Our own data"), "[]", "it stays the slide's box");
  for (const bad of [null, "", "{", "7", "{}", "[1]", '[["K"]]', '[["", "x"]]']) assert.deepEqual(parseFoot(bad), []);
});

test("a new box, and a paper added to it", () => {
  const first = refresh("", [], { add: ["K", "L", "K"] });
  assert.equal(first.text, `${T.K}\n${T.L}`);
  assert.deepEqual(first.lines, lines("K", "L"));
  const more = refresh(first.now, first.lines, { add: ["P", "K"] });
  assert.equal(more.text, `${T.K}\n${T.L}\n${T.P}`);
  assert.deepEqual(more.edits.map((e) => [e.index, e.length, e.text]), [[first.now.length - 1, 1, `9\n${T.P}`]]);
  assert.deepEqual(more.repairs, []);
});

test("untouched, in any kind of line break", () => {
  for (const br of ["\n", "\r", "\v", "\r\n"]) {
    const w = refresh([T.K, T.L].join(br), lines("K", "L"));
    assert.deepEqual([w.edits, w.repairs, w.ids], [[], [], ["K", "L"]]);
    assert.equal(w.runs.filter((r) => r.bold).length, 2);
  }
});

test("a deleted line is a paper taken out, wherever it stood", () => {
  for (const gone of ["K", "L", "P"]) {
    const left = ["K", "L", "P"].filter((id) => id !== gone);
    const whole = refresh(left.map((id) => T[id]).join("\r"), lines("K", "L", "P"));
    assert.deepEqual([whole.edits, whole.kinds, whole.ids], [[], [`dropped ${gone}`], left]);
    const emptied = refresh(["K", "L", "P"].map((id) => (id === gone ? "" : T[id])).join("\r"), lines("K", "L", "P"));
    assert.deepEqual([emptied.text, emptied.kinds], [left.map((id) => T[id]).join("\n"), [`dropped ${gone}`]]);
  }
  const all = refresh("\r\r", lines("K", "L"));
  assert.deepEqual([all.text, all.lines, all.kinds], ["", [], ["dropped K", "dropped L"]]);
});

test("the person's order stays", () => {
  const w = refresh([T.P, T.K, T.L].join("\r"), lines("K", "L", "P"), {});
  assert.deepEqual([w.edits, w.ids, w.lines], [[], ["P", "K", "L"], lines("P", "K", "L")]);
});

test("words of their own stay, on a line of their own and around a reference", () => {
  const text = `Figure from: ${T.K}\rOur own data, March\r${T.L} (page 7)`;
  const w = refresh(text, lines("K", "L"), { add: ["P"] });
  assert.equal(w.text, `${norm(text)}\n${T.P}`);
  assert.deepEqual([w.repairs, w.lines], [[], lines("K", "L", "P")]);
  assert.equal(w.edits.length, 1);
  const bold = w.runs.filter((r) => r.bold).map((r) => w.text.substr(r.start, r.length));
  assert.deepEqual(bold, ["2020", "2018", "2021"]);
  assert.ok(w.runs.every((r) => !/Figure|own data|page 7/.test(w.text.substr(r.start, r.length))), "their look is the person's");
});

test("a line changed inside is written again, and the words before it stay", () => {
  const w = refresh(`Figure from: ${T.K.replace("organic dyes", "dyes").replace("175", "176")}\r${T.L}`, lines("K", "L"));
  assert.equal(w.text, `Figure from: ${T.K}\n${T.L}`);
  assert.deepEqual(w.kinds, ["restored K"]);
  assert.match(w.repairs[0].was, /^Kim.*Sorption of dyes.*176/);
  assert.equal(w.repairs[0].now, T.K);
  const half = refresh(T.K.slice(0, 62), lines("K"));
  assert.deepEqual([half.text, half.kinds], [T.K, ["restored K"]]);
});

test("words added in the middle of a line are a change, too", () => {
  const w = refresh(T.K.replace("on activated", "(see also Lee) on activated"), lines("K"));
  assert.deepEqual([w.text, w.kinds], [T.K, ["restored K"]]);
});

test("another paper typed over a line is the person's own", () => {
  const own = "Kim, J. et al. Membranes that reject salt. Water Res. 2019, 160, 3–12";
  const w = refresh(`${own}\r${T.L}`, lines("K", "L"));
  assert.deepEqual([w.edits, w.kinds, w.lines], [[], ["dropped K"], lines("L")]);
});

test("a line broken by hand: the break stays, and it is still the paper", () => {
  for (const br of ["\r", "\v"]) {
    const w = refresh(T.K.replace(" on activated", `${br}on activated`) + `\r${T.L}`, lines("K", "L"));
    assert.deepEqual([w.edits, w.repairs, w.ids], [[], [], ["K", "L"]]);
  }
});

test("two lines run together", () => {
  const w = refresh(`${T.K} ${T.L}`, lines("K", "L"));
  assert.deepEqual([w.edits, w.repairs, w.ids], [[], [], ["K", "L"]]);
});

test("the same line twice is written once, but not when the person says why", () => {
  const w = refresh([T.K, T.K, T.L].join("\r"), lines("K", "L"));
  assert.deepEqual([w.text, w.repairs], [`${T.K}\n${T.L}`, []]);
  const text = `Left: ${T.K}\rRight: ${T.K}`;
  assert.deepEqual(refresh(text, lines("K")).edits, []);
});

// Titles cut to fit: the more words of the person's own share the line, the shorter.
const cutting = (id, own) => {
  const [first, ...rest] = PIECES[id];
  const words = first.t.trim().split(" ");
  return own ? [{ t: `${words.slice(0, Math.max(6, words.length - Math.ceil(own.length / 8))).join(" ")}… ` }, ...rest] : PIECES[id];
};

test("one paper on two lines whose titles are cut in two ways", () => {
  const first = refresh(`Left: ${T.K}\rAnd on the right: ${T.K}\r${T.K}`, lines("K"), { entries: cutting });
  assert.deepEqual(first.lines.map((l) => l.id), ["K", "K", "K"]);
  assert.match(first.text, /^Left: Kim.* activated… Water Res\. .*\nAnd on the right: Kim.* dyes… Water Res\. .*\nKim.*carbon\. Water/);
  const less = refresh(first.now.split("\r")[1], first.lines, { entries: cutting });
  assert.deepEqual([less.repairs, less.lines.length], [[], 1], "the paper is still cited");
});

test("two records of one paper: one line each", () => {
  const twins = { A: PIECES.K, B: PIECES.K };
  const had = [{ id: "A", text: T.K }, { id: "B", text: T.K }];
  const both = refresh(`${T.K}\r${T.K}`, had, { entries: (id) => twins[id] });
  assert.deepEqual([both.edits, both.ids], [[], ["A", "B"]]);
  const one = refresh(T.K, had, { entries: (id) => twins[id] });
  assert.deepEqual([one.ids, one.kinds], [["A"], ["dropped B"]]);
});

test("a line copied from another slide's box cites the paper here", () => {
  const w = refresh(`${T.K}\r${T.P}`, lines("K"), { elsewhere: lines("L", "P") });
  assert.deepEqual([w.edits, w.repairs, w.lines], [[], [], lines("K", "P")]);
  assert.deepEqual(refresh(T.K, lines("K"), { elsewhere: lines("L", "P") }).lines, lines("K"));
});

test("a paper whose data is missing keeps the line it has", () => {
  const w = refresh(`${T.K}\r${T.L}`, lines("K", "L"), { entries: (id) => (id === "K" ? null : entry(id)) });
  assert.deepEqual([w.edits, w.repairs, w.lines], [[], [], lines("K", "L")]);
  assert.deepEqual(refresh("", [], { add: ["X"] }).text, "");
});

test("data that changed in the library: only that line is written", () => {
  const changed = { ...PIECES, L: [{ t: "Lee, M. K. Zeolites for drying natural gas. " }, { t: "Langmuir", italic: true }] };
  const w = refresh([T.K, T.L, T.P].join("\r"), lines("K", "L", "P"), { entries: (id) => changed[id] });
  assert.deepEqual([w.edits.length, w.repairs, w.edits[0].index], [1, [], T.K.length + 1]);
  assert.equal(w.lines[1].text, "Lee, M. K. Zeolites for drying natural gas. Langmuir");
});

test("a line that is part of another, or of a word, isn't mistaken for it", () => {
  const e = { S: [{ t: "Kim, J. Water" }], K: [{ t: "Kim, J. Water and salt" }] };
  const had = [{ id: "S", text: "Kim, J. Water" }, { id: "K", text: "Kim, J. Water and salt" }];
  const w = refresh("Kim, J. Water and salt\rKim, J. Water", had, { entries: (id) => e[id] });
  assert.deepEqual([w.edits, w.repairs, w.ids], [[], [], ["K", "S"]]);
  assert.deepEqual(readFoot("Kim, J. Waterworks", [{ id: "S", text: "Kim, J. Water" }]).dropped.length, 1);
});

test("without superscript and subscript in the program: Unicode", () => {
  const e = () => [{ t: "CO" }, { t: "2", sub: true }, { t: " on carbon" }];
  assert.equal(writeFoot("", readFoot("", []), { add: ["C"], entry: e, scripts: false }).text, "CO₂ on carbon");
});

// The cases below went wrong once: found by trying some ten thousand edited boxes.
const ALL = Object.keys(PIECES);
const words = (t) => [...t.matchAll(/[\p{L}\p{N}]+/gu)];

test("any one word changed, also the first or the last: only the line is there afterwards", () => {
  for (const id of ALL) {
    words(T[id]).forEach((m) => {
      const w = m[0];
      for (const to of [`${w.slice(0, -1)}${/\d$/.test(w) ? (Number(w.slice(-1)) + 1) % 10 : "x"}`, /\d/.test(w) ? "77" : "Wasser", w.length > 3 ? w.slice(0, -1) : ""]) {
        const t = T[id].slice(0, m.index) + to + T[id].slice(m.index + w.length);
        const r = refresh(t, lines(id));
        assert.equal(r.text, T[id], t);
        assert.deepEqual(r.kinds, [`restored ${id}`], t);
      }
    });
  }
});

test("lines joined with Backspace, with nothing between them", () => {
  for (const a of ALL) {
    for (const b of ALL.filter((x) => x !== a)) {
      const r = refresh(T[a] + T[b], lines(a, b));
      assert.deepEqual([r.edits, r.repairs, r.ids], [[], [], [a, b]], a + b);
    }
  }
  const own = refresh(`${T.L}Our own data`, lines("L"));
  assert.deepEqual([own.edits, own.ids], [[], ["L"]]);
});

test("two changed lines in one paragraph are both found", () => {
  const w = refresh(`${T.K.replace("organic ", "")} ${T.L.replace("natural ", "")}`, lines("K", "L"));
  assert.equal(w.text, `${T.K} ${T.L}`);
  assert.deepEqual([w.kinds.sort(), w.ids], [["restored K", "restored L"], ["K", "L"]]);
});

test("words typed into a second line of the same paper are quoted before they go", () => {
  const cut = T.K.replace("on activated carbon.", "on…");
  const had = [...lines("K"), { id: "K", text: cut }];
  const w = refresh(`${T.K}\n${cut.replace("dyes on", "dyes MYWORDS on")}`, had);
  assert.equal(w.text, T.K);
  assert.deepEqual(w.kinds, ["restored K"]);
  assert.match(w.repairs[0].was, /MYWORDS/);
});

test("a page's title that also stands in a paper's line doesn't take its place", () => {
  const page = [{ id: "Z", text: "Zeolites for drying natural gas." }];
  const entries = (id) => (id === "Z" ? [{ t: page[0].text }] : entry(id));
  const changed = refresh(T.L.replace("34", "35"), lines("L"), { elsewhere: page, entries });
  assert.deepEqual([changed.text, changed.ids, changed.kinds], [T.L, ["L"], ["restored L"]]);
  const both = refresh(`${T.L.replace("34", "35")}\n${page[0].text}`, [...lines("L"), ...page], { entries });
  assert.deepEqual([both.ids, both.kinds], [["L", "Z"], ["restored L"]]);
  const broken = refresh(T.L.replace("gas. ", "gas.\r"), lines("L"), { elsewhere: page, entries });
  assert.deepEqual([broken.edits, broken.ids], [[], ["L"]]);
  // Typed by hand, and the page cited after that: the page gets a line of its own.
  const typed = refresh(T.L, [], { add: ["Z"], entries });
  assert.equal(typed.text, `${T.L}\n${page[0].text}`);
});

test("a line broken with Enter that has words in front, or is changed as well", () => {
  const front = `Adapted from: ${T.K.replace("dyes on", "dyes\ron")}`;
  assert.deepEqual([refresh(front, lines("K")).edits, refresh(front, lines("K")).ids], [[], ["K"]]);
  const w = refresh(T.K.replace("organic dyes on", "dyes\ron"), lines("K"));
  assert.deepEqual([w.text, w.kinds], [T.K, ["restored K"]]);
});

test("the person's words around a changed line stay whole", () => {
  for (const [before, after] of [["", " (Figure 1)"], ["Slide for students, from: ", ""], ["Reprinted with permission from: ", " (page 7)"]]) {
    const w = refresh(`${before}${T.L.replace("1–9", "1-9")}${after}`, lines("L"));
    assert.equal(w.text, `${before}${T.L}${after}`);
  }
});

test("another paper by the same people typed over a line is not turned into the old one", () => {
  const other = "Kim, J. et al. Sorption of heavy metals on activated carbon. Water Res. 2020, 181, 115902";
  const w = refresh(other, lines("K"));
  assert.deepEqual([w.text, w.ids, w.kinds], [other, [], ["dropped K"]]);
  // Known from another slide, and pasted here with a word gone: theirs, not a changed K.
  const near = refresh(other.replace("heavy ", ""), lines("K"), { elsewhere: [{ id: "H", text: other }] });
  assert.deepEqual([near.ids, near.kinds], [[], ["dropped K"]]);
});

test("a line of two words that lost its period is still the paper", () => {
  const had = [{ id: "S", text: "Zeolite database." }];
  const w = refresh("Zeolite database", had, { entries: () => [{ t: "Zeolite database." }] });
  assert.deepEqual([w.text, w.kinds], ["Zeolite database.", ["restored S"]]);
});

test("a line written again leaves the person's words beside it alone", () => {
  const entries = (id) => (id === "K" ? [{ t: "New. " }, ...PIECES.K] : entry(id));
  const w = refresh(`Figure from: ${T.K}`, lines("K"), { entries });
  assert.deepEqual(w.edits, [{ index: 13, length: T.K.length, text: `New. ${T.K}` }]);
});

test("a paper taken out and cited again at once isn't reported, and one with two lines only once", () => {
  assert.deepEqual(refresh("", lines("K"), { add: ["K"] }).kinds, []);
  assert.deepEqual(refresh("", [...lines("K"), { id: "K", text: T.K.replace("on activated carbon.", "on…") }]).kinds, ["dropped K"]);
});

test("any mix of edits: the box is right after one Refresh, and stays", () => {
  let seed = 7;
  const random = (n) => { seed = (seed * 48271) % 2147483647; return seed % n; };
  const own = ["", " ", "Own note", "Figure 2 from a talk", "😀"];
  for (let i = 0; i < 1500; i++) {
    const had = ["K", "L", "P"].filter(() => random(4));
    let rows = had.map((id) => T[id]);
    for (let n = random(5); n > 0; n--) {
      const k = random(rows.length + 1);
      const what = random(7);
      if (what === 0) rows.splice(k, 1);
      else if (what === 1) rows.splice(k, 0, own[random(own.length)]);
      else if (what === 2 && rows[k]) rows[k] = `${own[2 + random(2)]}: ${rows[k]}`;
      else if (what === 3 && rows[k]) { const at = random(rows[k].length); rows[k] = rows[k].slice(0, at) + rows[k].slice(at + 1 + random(9)); }
      else if (what === 4 && rows[k]) { const at = random(rows[k].length); rows[k] = `${rows[k].slice(0, at)}x${rows[k].slice(at)}`; }
      else if (what === 5) rows.splice(k, 0, T[["K", "L", "P"][random(3)]]);
      else rows = [...rows.slice(k), ...rows.slice(0, k)];
    }
    refresh(rows.join(["\r", "\n", "\v", "\r\n"][random(4)]), lines(...had), { add: random(3) ? [] : ["P"], elsewhere: random(2) ? lines("L") : [],
      entries: random(2) ? entry : cutting });
  }
});

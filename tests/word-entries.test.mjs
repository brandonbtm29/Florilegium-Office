// Writing only the entries of a reference list that change (word/entries.js and writeChanges in word/document.js).
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { changesOf, linesOf } from "../word/entries.js";
import { plainText } from "../word/richtext.js";
import { createSession } from "../word/session.js";
import { newPrefs, parsePrefs, prefsProperties } from "../word/zotero.js";
import { FakeWord, look, shown } from "./word-fake.mjs";

// Numbers that look random and are the same in every run.
function numbers(seed) {
  let x = seed;
  return (n) => { x = (x * 1103515245 + 12345) % 2147483648; return Math.floor((x / 2147483648) * n); };
}

// ------------------------------------------------------------------ what to change
const runsOf = (entries) => entries.flatMap((text, i) => [...(i ? [{ text: "\n" }] : []), { text: `${text} ` }, { text: "Journal", i: true }]);
const textOf = (runs) => plainText(runs).replaceAll("\n", "\r");
// Does the changes on a list of texts, as Word does them on paragraphs.
function applied(old, changes) {
  const lines = old.split("\r");
  let before = Infinity;
  for (const { at, number, runs, after = [], gone } of changes) {
    assert.ok(at < before, "from the end to the beginning");
    before = at;
    if (gone || after.length) assert.notEqual(at, lines.length && old.split("\r").length - 1, "nothing goes, and nothing is new, behind the last one");
    if (gone) assert.ok(at > 0);
    const own = gone ? [] : [runs ? plainText(runs) : number ? lines[at].replace(number.from, number.to) : lines[at]];
    lines.splice(at, 1, ...own, ...after.map(plainText));
  }
  return lines.join("\r");
}

test("whatever comes, goes or moves in a list, the changes give the new one", () => {
  const next = numbers(7);
  let few = 0;
  for (let round = 0; round < 600; round += 1) {
    const isNumbered = round % 3 > 0;
    const entries = (names) => names.map((name, i) => (isNumbered ? `${i + 1}.\tAuthor ${name}, Paper` : `Author ${name} (2020) Paper`));
    const names = Array.from({ length: 2 + next(12) }, (_, i) => `N${i}`);
    const later = names.slice();
    for (let k = next(4); k >= 0; k -= 1) {
      const at = next(later.length + 1);
      const how = next(3);
      if (how === 0) later.splice(at, 0, `New${k}`); else if (how === 1) later.splice(at, 1); else if (later.length > 1) later.splice(at, 0, ...later.splice(next(later.length), 1));
    }
    if (!later.length) continue;
    const [old, runs] = [textOf(runsOf(entries(names))), runsOf(entries(later))];
    const changes = changesOf(old, runs, runsOf(entries(names)));
    if (!changes) continue;
    few += 1;
    assert.equal(applied(old, changes), textOf(runs), `${names} -> ${later}`);
  }
  assert.ok(few > 200, `${few}`);
});

test("one more paper in the middle: it is written, and the others only get another number", () => {
  const names = ["Kim", "Lee", "Moss", "Nash", "Olsen"];
  const list = (all) => runsOf(all.map((n, i) => `${i + 1}. ${n}`));
  const changes = changesOf(textOf(list(names)), list(["Kim", "Lee", "Adams", "Moss", "Nash", "Olsen"]));
  assert.deepEqual(changes.map(({ at, number, after }) => [at, number && `${number.from} to ${number.to}`, after && after.map(plainText)]),
    [[4, "5. to 6.", undefined], [3, "4. to 5.", undefined], [2, "3. to 4.", undefined], [1, undefined, ["3. Adams Journal"]]]);
  assert.deepEqual(changesOf(textOf(list(names)), list(names)), []);
});

test("an entry with the same letters and other italics is written again, if it is known how it was", () => {
  const was = [{ text: "Kim, Water. " }, { text: "Nature", i: true }, { text: "\nLee, Oil. Gels\nMoss, Salt. Foods\nNash, Air. Winds" }];
  const now = [{ text: "Kim, Water. Nature\nLee, Oil. Gels\nMoss, Salt. Foods\nNash, Air. Winds" }];
  assert.deepEqual(changesOf(textOf(was), now, was).map((c) => c.at), [0]);
  assert.deepEqual(changesOf(textOf(was), now), []);
  assert.deepEqual(linesOf(was)[0], linesOf([was[0], was[1]])[0]);
});

test("a list with little in common with the old one is written as a whole, and so is a list of one", () => {
  const list = (all) => runsOf(all);
  assert.equal(changesOf(textOf(list(["A", "B", "C", "D"])), list(["E", "F", "G", "D"])), null);
  assert.equal(changesOf(textOf(list(["A"])), list(["A", "B"])), null);
  assert.equal(changesOf(textOf(list(["A", "B"])), list(["A"])), null);
});

// ------------------------------------------------------------------ in Word
const idOf = (i) => `RAB12CD${String(i).padStart(2, "0")}`;
const PAPERS = Object.fromEntries(Array.from({ length: 40 }, (_, i) => {
  const id = idOf(i);
  return [id, { id, type: "article-journal", title: i % 4 ? `Paper ${id}` : `Paper on H<sub>2</sub>O <i>in</i> ${id}`, "container-title": `Journal ${i % 5}`,
    author: [{ family: `${String.fromCharCode(65 + ((i * 7) % 26))}author${i}`, given: "A." }], volume: String(i + 1), issued: { "date-parts": [[1990 + i]] } }];
}));
const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const STYLES = { apa: read("./fixtures/apa.csl"), nature: read("./fixtures/nature.csl") };
const usEnglish = async () => read("../vendor/locales-en-US.xml");
const library = {
  items: async (_b, ids) => ({ items: ids.map((i) => PAPERS[i]).filter(Boolean), missing: [], retracted: [] }),
  styles: async () => ({ default: "nature", styles: [] }),
  style: async (_b, id) => ({ id, title: id, xml: STYLES[id], parent: "", default_locale: "" }),
  locale: async (_b, lang) => ({ lang, xml: await usEnglish() }),
};
let word;
let session;
let reads = 0;                                         // how often the whole document was read
const counted = { ...doc, readDocument: (what) => { reads += 1; return doc.readDocument(what); } };
const newSession = () => { session = createSession({ doc: counted, library, usEnglish }); session.connect("https://127.0.0.1:23121"); };
const beforeEachTime = () => { word = new FakeWord().install(); newSession(); };
beforeEach(beforeEachTime);
// A document with a sentence for each paper, and the list at its end with a paragraph behind it.
async function documentWith(ids, style = "nature") {
  const p = newPrefs();
  Object.assign(p.style, { id: `http://www.zotero.org/styles/${style}`, locale: "en-US" });
  for (const { key, value } of prefsProperties(p)) word.properties.set(key, value);
  ids.forEach((id) => word.paragraph(`Sentence [[flor: ${id} #${id}]].`));
  word.paragraph("");
  word.paragraph("The end.");
  word.selection = word.body.range(word.body.find("The end.") - 8, word.body.find("The end.") - 8);
  await session.addList();
}
const list = () => word.fields.find((f) => f.code.includes("ZOTERO_BIBL"));
const place = (id) => word.body.find(`Sentence [[flor: ${id} #${id}]].`);
// What a list looks like that is written in one go.
async function whole(ids, style) {
  const [mine, my] = [word, session];
  word = new FakeWord().install();
  newSession();
  await documentWith(ids, style);
  const out = [look(list()), word.text(), list().story.nodes.filter((n) => n.t === "ch" && n.c === "\r").map((n) => n.style)];
  [word, session] = [mine.install(), my];
  return out;
}
const now = () => [look(list()), word.text(), list().story.nodes.filter((n) => n.t === "ch" && n.c === "\r").map((n) => n.style)];
const ids = (n, from = 0) => Array.from({ length: n }, (_, i) => idOf(i + from));
function addSentence(id, at) {                         // behind the sentence at this place, or in front of the first one
  const { nodes } = word.body;
  const marks = nodes.flatMap((n, i) => (n.t === "ch" && n.c === "\r" ? [i] : []));
  const other = new FakeWord();
  other.paragraph(`Sentence [[flor: ${id} #${id}]].`);
  nodes.splice(at ? marks[at - 1] + 1 : 0, 0, ...other.body.nodes);
}
function deleteSentence(at) {
  const { nodes } = word.body;
  const marks = nodes.flatMap((n, i) => (n.t === "ch" && n.c === "\r" ? [i] : []));
  const from = at ? marks[at - 1] + 1 : 0;
  nodes.splice(from, marks[at] + 1 - from);
}

for (const style of ["nature", "apa"]) {
  test(`${style}: papers that come and go change only their entries, and the list is the same as one written in one go`, async () => {
    const next = numbers(style.length);
    const cited = ids(12);
    await documentWith(cited, style);
    assert.deepEqual(now(), await whole(cited, style));
    let unused = ids(20, 12);
    for (let round = 0; round < (style === "apa" ? 6 : 14); round += 1) {
      const at = round === 0 ? cited.length : round === 1 ? 0 : next(cited.length);       // also at the very end and at the start
      if (round % 3 < 2) {
        const [id] = unused;
        unused = unused.slice(1);
        addSentence(id, at);
        cited.splice(at, 0, id);
      } else { deleteSentence(at); cited.splice(at, 1); }
      const before = word.log.writes;
      const r = await session.refresh({ thorough: true });
      assert.deepEqual(r.odd, []);
      assert.deepEqual(now(), await whole(cited, style), `round ${round}`);
      assert.ok(word.log.writes - before < 90, `${word.log.writes - before} writes in round ${round}`);
    }
  });
}

test("a list of a hundred steps isn't written again for one paper more", async () => {
  await documentWith(ids(30));
  const all = word.log.writes;
  addSentence(idOf(35), 20);
  await session.refresh();
  const few = word.log.writes - all;
  await session.changeStyle("apa");
  const again = word.log.writes - all - few;
  assert.ok(few * 3 < again, `${few} and ${again}`);
});

test("in a session of its own: a click on Update writes the list as a whole, so its italics are right; an insert doesn't", async () => {
  await documentWith(ids(10));
  const right = look(list());
  const loseItalics = () => list().story.nodes.forEach((n) => { if (n.fmt) n.fmt = { ...n.fmt, italic: false }; });
  loseItalics();
  newSession();
  addSentence(idOf(20), 5);
  await session.refresh({ thorough: true });
  assert.deepEqual(now(), await whole([...ids(5), idOf(20), ...ids(5, 5)]));
  loseItalics();
  newSession();
  deleteSentence(5);
  const r = await session.refresh();
  assert.deepEqual(r.odd, []);
  assert.equal(shown(list()), right.replace(/<[^>]+>/g, ""));
});

for (const [what, set] of [
  ["Word can't do the first of it", () => { word.refuseIntersect = true; }],
  ["the old last entry stays beside the new one", () => { word.refuseStretch = true; }],
  ["an entry doesn't go", () => { word.keepsParagraphs = true; }],
  ["an entry goes and its line doesn't", () => { word.keepsParagraphs = "empty"; }],
]) {
  test(`${what}: the list is written as a whole, and after a second time always`, async () => {
    const cited = ids(12);
    await documentWith(cited);
    const usual = { refuseIntersect: false, refuseStretch: false, keepsParagraphs: false };
    const next = async (id) => {                       // one more at the end, and the fifth goes
      addSentence(idOf(id), 12);
      deleteSentence(4);
      cited.push(idOf(id));
      cited.splice(4, 1);
      const writes = word.log.writes;
      assert.deepEqual((await session.refresh()).odd, []);
      assert.deepEqual(now(), await whole(cited));
      return word.log.writes - writes;
    };
    set();
    const first = await next(30);
    Object.assign(word, usual);
    const between = await next(31);                    // it may have been an Undo just then
    set();
    await next(32);
    await next(33);
    Object.assign(word, usual);
    const last = await next(34);
    assert.ok(between * 2 < first && between * 2 < last, `${first}, ${between}, ${last}`);
  });
}

const entry = (n) => look(list()).split("\r")[n];
const without = (tags, text) => text.replace(new RegExp(`</?(${tags})>`, "g"), "");

test("a title corrected in Florilegium: a space comes with the next update, italics with the next Update of the person's", async () => {
  const { title } = PAPERS[idOf(3)];
  try {
    PAPERS[idOf(3)].title = "Effect ofpH on Escherichia coli";
    await documentWith(ids(10));
    PAPERS[idOf(3)].title = "Effect of pH on <i>Escherichia coli</i>";
    newSession();
    addSentence(idOf(20), 9);
    await session.refresh();                           // Cite, say, or While you write
    assert.match(entry(3), /Effect of pH on <i>Escherichia coli<\/i>/);
    PAPERS[idOf(3)].title = "Effect of pH on Escherichia coli";
    newSession();
    addSentence(idOf(21), 9);
    await session.refresh();                           // the letters are the same: it goes by them
    assert.match(entry(3), /<i>Escherichia coli<\/i>/);
    addSentence(idOf(22), 9);
    await session.refresh({ thorough: true });
    assert.match(entry(3), /on Escherichia coli\./);
  } finally { PAPERS[idOf(3)].title = title; }
});

test("a space deleted or typed in an entry of the list is put right", async () => {
  await documentWith(ids(8));
  const right = now();
  const { nodes } = word.body;
  nodes.splice(word.body.find("Vauthor3, A. "), 1);
  assert.equal((await session.refresh()).listsWritten, 1);
  assert.deepEqual(now(), right);
  nodes.splice(word.body.find("Vauthor3, A. "), 0, { t: "ch", c: " ", fmt: {} });
  await session.refresh({ thorough: true });
  assert.deepEqual(now(), right);
});

test("a style that gives the list the same words in other formats: the next change writes all of it", async () => {
  const own = STYLES.nature;
  try {
    for (const isKnown of [true, false]) {
      beforeEachTime();
      STYLES.other = own.replaceAll('font-weight="bold"', 'font-style="italic"').replace("/nature<", "/other<");
      assert.notEqual(STYLES.other, own);
      await documentWith(ids(8));
      if (!isKnown) newSession();
      await session.changeStyle("other");
      addSentence(idOf(20), 4);
      await session.refresh();
      assert.ok(!look(list()).includes("<b>"), look(list()));
    }
  } finally { delete STYLES.other; }
});

test("Undo that stops anywhere in an update, then one more paper: every entry is in its right formats", async () => {
  const cited = [...ids(4), idOf(20), ...ids(4, 4), idOf(21)];
  const right = {};
  for (const style of ["nature", "apa"]) [right[style]] = await whole([...cited, idOf(22)], style);
  const seen = () => look(list()).replaceAll(".</i>", "</i>.");      // one full stop may stay in italics: it can't be told
  for (const style of ["nature", "apa"]) for (let steps = 1, most = 2; steps < most; steps += 1) {
    beforeEachTime();
    await documentWith(ids(8), style);
    [[idOf(20), 4], [idOf(21), 9]].forEach(([id, at]) => addSentence(id, at));
    word.past = [];
    await session.refresh();
    most = Math.min(word.past.length, style === "apa" ? 7 : 40);   // APA takes citeproc long
    word.undo(steps);
    addSentence(idOf(22), 10);
    await session.refresh();
    const texts = without("i|b|sub|sup", seen());
    if (texts === without("i|b|sub|sup", right[style])) assert.equal(seen(), right[style], `${style}, ${steps} steps`);
    await session.refresh({ thorough: true });
    assert.equal(seen(), right[style], `${style}, ${steps} steps, and Update`);
  }
});

test("a new entry in an empty line of the list keeps the italics it begins with", async () => {
  const other = PAPERS[idOf(35)];
  PAPERS[idOf(35)] = { id: idOf(35), type: "book", title: "Oysters of the world", publisher: "FAO", issued: { "date-parts": [[2001]] } };
  try {
    await documentWith(ids(9), "apa");
    const { nodes } = word.body;
    nodes.splice(nodes.findIndex((n, i) => i > word.body.find("Oauthor2, A.") && n.c === "\r"), 0, { t: "ch", c: "\r", style: "Bibliography", own: {}, fmt: {} });
    addSentence(idOf(35), 0);
    await session.refresh();
    assert.match(look(list()), /\r<i>Oysters of the world<\/i>/);
    const right = (await whole([idOf(35), ...ids(9)], "apa"))[0].replace("<i>\r", "\r<i>");       // nobody sees the format of a line's end
    assert.equal(look(list()), right);
  } finally { PAPERS[idOf(35)] = other; }
});

test("the list is deleted while the citations are written: Update says that the document changed", async () => {
  for (let n = 1; n < 12; n += 1) {
    beforeEachTime();
    await documentWith(ids(5));
    deleteSentence(0);
    const f = list();
    const from = word.log.syncs;
    word.beforeSync = (k) => {
      if (k !== from + n) return;
      const { nodes } = word.body;
      const [a, b] = ["begin", "end"].map((t) => nodes.findIndex((x) => x.t === t && x.f === f));
      nodes.splice(a, b - a + 1, ...nodes.slice(a, b + 1).filter((x) => x.t === "a"));
    };
    let said = "";
    try { await session.refresh(); } catch (err) { said = err.message; }
    assert.doesNotMatch(said, /undefined|now has 4/, `round trip ${n}`);
  }
});

test("something of the person's in a paragraph of the list: written as a whole", async () => {
  const cited = ids(8);
  await documentWith(cited);
  // The list and the words behind it in one paragraph.
  const { nodes } = word.body;
  const end = nodes.findIndex((n) => n.t === "end" && n.f === list());
  nodes.splice(end + 1, 0, { t: "ch", c: "!", fmt: {} });
  addSentence(idOf(30), 8);
  assert.deepEqual((await session.refresh()).odd, []);
  assert.ok(word.text().includes("8.\t") && word.text().includes("9.\t"));
  assert.ok(/!\r/.test(word.text()));
  assert.equal(parsePrefs([...word.properties].map(([key, value]) => ({ key, value }))).style.id, "http://www.zotero.org/styles/nature");
});

test("while the person writes, the look before counts: the document isn't read a second time for the text markers", async () => {
  await documentWith(ids(6));                          // papers no other test has: the add-in knows a marker it has seen before
  addSentence(idOf(36), 3);
  const count = async (work) => { const from = reads; await work(); return reads - from; };
  await session.look();
  const withLook = await count(() => session.refresh({ meanwhile: true }));
  addSentence(idOf(37), 3);
  assert.deepEqual([withLook, await count(() => session.refresh({ meanwhile: true }))], [1, 2]);
  // Something changed since the look: nothing is written, and the next look sees it.
  addSentence(idOf(38), 0);
  await session.look();
  addSentence(idOf(39), 0);
  const before = word.log.writes;
  await assert.rejects(session.refresh({ meanwhile: true }), /changed while Florilegium/);
  assert.equal(word.log.writes, before);
  await session.look();
  const { markers } = await session.refresh({ meanwhile: true });
  assert.deepEqual([markers.done, markers.left], [2, []]);
});

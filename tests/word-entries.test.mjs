// Writing only the entries of a reference list that change (word/entries.js and writeChanges in word/document.js).
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import * as doc from "../word/document.js";
import { changesOf, linesOf } from "../word/entries.js";
import { looksOf, onePiece, stylesOf } from "../word/onepiece.js";
import { plainText } from "../word/richtext.js";
import { typedInto } from "../word/byhand.js";
import { createSession, describe } from "../word/session.js";
import { newPrefs, parsePrefs, prefsProperties } from "../word/zotero.js";
import { FakeWord, LAYOUT, look, shown } from "./word-fake.mjs";

// Numbers that look random and are the same in every run.
function numbers(seed) {
  let x = seed;
  return (n) => { x = (x * 1103515245 + 12345) % 2147483648; return Math.floor((x / 2147483648) * n); };
}

// ------------------------------------------------------------------ what to change
const runsOf = (entries) => entries.flatMap((text, i) => [...(i ? [{ text: "\n" }] : []), { text: `${text} ` }, { text: "Journal", i: true }]);
const textOf = (runs) => plainText(runs).replaceAll("\n", "\r");
// Does the changes on a list of texts, as Word does them on paragraphs: each is where it was, whatever comes in front of it.
function applied(old, changes, look = () => {}) {
  const lines = old.split("\r").map((text) => [text]);
  const text = () => lines.flat().join("\r");
  const done = new Set();
  for (const { at, number, runs, after = [], gone } of changes) {
    assert.ok(!done.has(at), "one step for each");
    done.add(at);
    if (gone || after.length) assert.notEqual(at, lines.length - 1, "nothing goes, and nothing is new, behind the last one");
    if (gone) assert.ok(at > 0);
    const [own] = lines[at];
    lines[at] = [...(gone ? [] : [runs ? plainText(runs) : number ? own.replace(number.from, number.to) : own]), ...after.map(plainText)];
    look(text());
  }
  return text();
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

test("with every entry in its place: until the last step is done, the list has another text than it should, so an Update after a stop sees it", () => {
  const next = numbers(11);
  let styled = 0;
  for (let round = 0; round < 300; round += 1) {
    const names = Array.from({ length: 2 + next(9) }, (_, i) => `Author N${i}, Paper`);
    const later = names.map((name) => (next(4) ? name : `${name} more`));
    if (!next(3)) later.splice(next(later.length), 0, ...later.splice(next(later.length), 1));
    if (!next(4)) later.splice(next(later.length + 1), 0, "Author New, Paper");
    const [old, runs] = [names, later].map((all) => runsOf(all));
    if (textOf(old) === textOf(runs)) continue;
    const changes = changesOf(textOf(old), runs, null, { all: true });
    const looks = [];
    assert.equal(applied(textOf(old), changes, (text) => looks.push(text)), textOf(runs));
    assert.ok(!looks.slice(0, -1).includes(textOf(runs)), `${names} -> ${later}`);
    styled += looks.filter((text) => text === textOf(old)).length;
  }
  assert.ok(styled > 100, `${styled}`);
});

test("the same with few changes, when some entries only need other formats", () => {
  const next = numbers(5);
  let styled = 0;
  for (let round = 0; round < 300; round += 1) {
    const names = Array.from({ length: 6 + next(6) }, (_, i) => `Author N${i}, Paper`);
    const later = names.slice();
    later.splice(next(later.length), next(2), "Author New, Paper");
    const [old, runs] = [names, later].map((all) => runsOf(all));
    const was = old.map((r) => (r.i && !next(3) ? { ...r, i: false } : r));                 // by hand
    const changes = changesOf(textOf(old), runs, was);
    if (!changes) continue;
    const looks = [];
    assert.equal(applied(textOf(old), changes, (text) => looks.push(text)), textOf(runs));
    assert.ok(!looks.slice(0, -1).includes(textOf(runs)), `${names} -> ${later}`);
    styled += looks.filter((text) => text === textOf(old)).length;
  }
  assert.ok(styled > 100, `${styled}`);
});

test("one more paper in the middle: it is written, and the others only get another number", () => {
  const names = ["Kim", "Lee", "Moss", "Nash", "Olsen"];
  const list = (all) => runsOf(all.map((n, i) => `${i + 1}. ${n}`));
  const changes = changesOf(textOf(list(names)), list(["Kim", "Lee", "Adams", "Moss", "Nash", "Olsen"]));
  assert.deepEqual(changes.map(({ at, number, after }) => [at, number && `${number.from} to ${number.to}`, after && after.map(plainText)]),
    [[1, undefined, ["3. Adams Journal"]], [4, "5. to 6.", undefined], [3, "4. to 5.", undefined], [2, "3. to 4.", undefined]]);
  assert.deepEqual(changesOf(textOf(list(names)), list(names)), []);
});

test("an entry with the same letters and other italics is written again, if it is known how it was", () => {
  const was = [{ text: "Kim, Water. " }, { text: "Nature", i: true }, { text: "\nLee, Oil. Gels\nMoss, Salt. Foods\nNash, Air. Winds" }];
  const now = [{ text: "Kim, Water. Nature\nLee, Oil. Gels\nMoss, Salt. Foods\nNash, Air. Winds" }];
  assert.deepEqual(changesOf(textOf(was), now, was).map((c) => c.at), [0]);
  assert.deepEqual(changesOf(textOf(was), now), []);
  assert.deepEqual(linesOf(was)[0], linesOf([was[0], was[1]])[0]);
  // And one whose number is bold, whatever number it gets.
  const [bold, plain, less] = [[{ text: "1.\t", b: true }, { text: "Kim\n2.\tLee\n3.\tMoss" }], [{ text: "1.\tKim\n2.\tLee\n3.\tMoss" }], [{ text: "1.\tAdams\n2.\tKim\n3.\tLee\n4.\tMoss" }]];
  assert.deepEqual([changesOf(textOf(bold), plain, bold), changesOf(textOf(plain), plain, plain)].map((all) => all.map((c) => c.at)), [[0], []]);
  assert.deepEqual(changesOf("0.\tHill\r" + textOf(bold), less, [{ text: "0.\tHill\n" }, ...bold]).map((c) => [c.at, Boolean(c.runs)]), [[3, false], [2, false], [1, true], [0, true]]);
});

test("a list with little in common with the old one is written as a whole, and so is a list of one", () => {
  const list = (all) => runsOf(all);
  assert.equal(changesOf(textOf(list(["A", "B", "C", "D"])), list(["E", "F", "G", "D"])), null);
  assert.equal(changesOf(textOf(list(["A"])), list(["A", "B"])), null);
  assert.equal(changesOf(textOf(list(["A", "B"])), list(["A"])), null);
});

// ------------------------------------------------------------------ in Word
const idOf = (i) => `RAB12CD${String(i).padStart(2, "0")}`;
const PAPERS = Object.fromEntries(Array.from({ length: 42 }, (_, i) => {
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
let tell = () => {};                                   // hears what the update says it is doing
let ways = [];                                         // how the last update wrote the list
const newSession = () => { session = createSession({ doc: { ...counted, applyPlan: async (...all) => {
  const done = await doc.applyPlan(...all);
  if (done.ways.length) ways = done.ways.map(({ index, ...how }) => how);
  return done;
} }, library, usEnglish, onProgress: (text) => tell(text) }); session.connect("https://127.0.0.1:23121"); };
let givesXml = false;                                  // most tests here are about the ways without it; those at the end are about it
const newWord = () => { word = new FakeWord().install(); word.refuseXml = !givesXml; };
const beforeEachTime = () => { newWord(); newSession(); };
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
  const [mine, my, xml, how] = [word, session, givesXml, ways];
  givesXml = false;                                    // as the other tests have it
  beforeEachTime();
  givesXml = xml;
  await documentWith(ids, style);
  const out = [look(list()), word.text(), list().story.nodes.filter((n) => n.t === "ch" && n.c === "\r").map((n) => n.style)];
  [word, session, ways] = [mine.install(), my, how];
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

test("an entry goes and Word leaves its line there, empty: the line goes too, and nothing else is written", async () => {
  word.keepsParagraphs = "empty";
  const cited = ids(12);
  await documentWith(cited);
  for (const at of [0, 4, 9]) {                        // the first one, one in the middle, the last one
    deleteSentence(at);
    cited.splice(at, 1);
    const { writes } = word.log;
    assert.deepEqual((await session.refresh()).odd, []);
    assert.deepEqual([ways, word.log.writes - writes < 60], [[{ way: "few", few: "" }], true], `${word.log.writes - writes}`);
    assert.deepEqual(now(), await whole(cited));
  }
});

for (const [neighbours, isLast] of [[2, false], [3, false], [2, true]]) {
  test(`${neighbours} papers side by side go${isLast ? " from the end" : ""}, and Word leaves their lines there: they go too, and nothing else is written`, async () => {
    word.keepsParagraphs = "empty";
    const cited = ids(20);
    await documentWith(cited);
    for (let round = 0; round < 3; round += 1) {
      const at = isLast ? cited.length - neighbours : 3;
      for (let i = 0; i < neighbours; i += 1) deleteSentence(at);
      cited.splice(at, neighbours);
      let least = Infinity;
      word.beforeSync = () => { least = Math.min(least, cited.filter((id) => shown(list()).includes(id)).length); };
      assert.deepEqual((await session.refresh()).odd, []);
      word.beforeSync = null;
      assert.deepEqual([ways, least], [[{ way: "few", few: "" }], cited.length]);
      assert.deepEqual(now(), await whole(cited));
    }
  });
}

test("a paper that moves is never missing in the list while it is written", async () => {
  for (const [from, to] of [[23, 0], [20, 3], [0, 23]]) for (const isKnown of [true, false]) {
    beforeEachTime();
    const cited = ids(24);
    await documentWith(cited);
    deleteSentence(from);
    addSentence(cited[from], to);
    cited.splice(to, 0, ...cited.splice(from, 1));
    if (!isKnown) newSession();
    const missing = new Set();
    let looks = 0;
    word.beforeSync = () => { looks += 1; cited.filter((id) => !shown(list()).includes(id)).forEach((id) => missing.add(id)); };
    await session.refresh({ thorough: true });
    word.beforeSync = null;
    assert.ok(looks > 5);
    assert.deepEqual([[...missing], ways[0].way], [[], isKnown ? "few" : "inPlace"], `${from} to ${to}`);
    assert.deepEqual(now(), await whole(cited));
  }
});

// Word may save the document at any round trip: with an update that takes minutes that is likely.
for (const [what, change, wanted] of [
  ["another style", () => session.changeStyle("apa"), "apa"],
  ["a click on Update in a session of its own, with one paper less", async () => { newSession(); deleteSentence(3); await session.refresh({ thorough: true }); }],
  ["an update after Word did something else with a few changes", async () => {
    deleteSentence(3);
    word.keepsParagraphs = 1;
    await session.refresh();
  }],
]) {
  test(`${what}: the list has all its entries at every moment, and is right at the end`, async () => {
    const cited = ids(20);
    await documentWith(cited);
    const names = cited.filter((_, i) => i !== 3);
    const looks = [];
    word.beforeSync = () => {
      const text = shown(list());
      // In another style they also come in another order, so there one may stand for another meanwhile.
      looks.push(wanted ? text.split("\r").length : names.filter((id) => text.includes(id)).length);
    };
    await change();
    word.beforeSync = null;
    assert.ok(looks.length > 5);
    assert.equal(Math.min(...looks), wanted ? cited.length : names.length);
    assert.equal(ways[0].way, "inPlace");
    assert.deepEqual(now(), await whole(wanted ? cited : names, wanted));
  });
}

test("Word doesn't tell the formats of the list: every entry gets all of them", async () => {
  await documentWith(ids(8));
  word.refuseFont = true;
  await session.changeStyle("apa");
  assert.equal(ways[0].way, "inPlace");
  assert.deepEqual(now(), await whole(ids(8), "apa"));
});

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

test("a new style that stops anywhere, by an Undo or because Word closed: the next Update puts every entry in its right formats", async () => {
  const { author } = PAPERS[idOf(5)];
  try {
    // The same words for all papers but the last one, and other formats.
    STYLES.other = STYLES.nature.replaceAll('font-weight="bold"', 'font-style="italic"').replace("/nature<", "/other<").replace('et-al-min="6"', 'et-al-min="3"');
    PAPERS[idOf(5)].author = ["Zed", "Yu", "Xu", "Wu"].map((family) => ({ family, given: "A." }));
    const cited = ids(6);
    const [right] = await whole(cited, "other");
    let mixed = 0;
    for (let steps = 1, most = 2; steps < most; steps += 1) {
      beforeEachTime();
      await documentWith(cited);
      word.past = [];
      await session.changeStyle("other");
      assert.equal(look(list()), right);
      most = word.past.length;
      word.undo(steps);
      if (/<b>/.test(look(list())) && look(list()).split("<i>").length > 6 + 6) mixed += 1;
      if (steps % 2) newSession();
      await session.refresh({ thorough: true });
      assert.equal(look(list()), right, `${steps} steps back`);
    }
    assert.ok(mixed > 5, `${mixed}`);
  } finally { delete STYLES.other; PAPERS[idOf(5)].author = author; }
});

test("another style, or Update in a session of its own: the italics an entry begins with don't run on", async () => {
  const [one, two] = [idOf(33), idOf(34)];
  const were = [PAPERS[one], PAPERS[two]];
  // Books without an author: in APA they begin with the title, in italics.
  [[one, "Oysters of the world"], [two, "Birds of the coast"]].forEach(([id, title]) => {
    PAPERS[id] = { id, type: "book", title, publisher: "FAO", issued: { "date-parts": [[2001]] } };
  });
  const visible = (text) => text.replace(/<(\w+)>\r/g, "\r<$1>").replace(/\r<\/(\w+)>/g, "</$1>\r").replace(/<(\w+)><\/\1>/g, "").replace(/<\/(\w+)><\1>/g, "");
  try {
    const cited = [one, ...ids(5), two];
    await documentWith(cited, "apa");
    assert.match(visible(look(list())), /\r<i>Birds of the coast<\/i>.*\r<i>Oysters/s);
    await session.changeStyle("nature");
    assert.equal(ways[0].way, "inPlace");
    assert.equal(visible(look(list())), visible((await whole(cited, "nature"))[0]));
    await session.changeStyle("apa");
    newSession();
    deleteSentence(3);
    cited.splice(3, 1);
    await session.refresh({ thorough: true });
    assert.equal(ways[0].way, "inPlace");
    assert.equal(visible(look(list())), visible((await whole(cited, "apa"))[0]));
  } finally { [PAPERS[one], PAPERS[two]] = were; }
});

test("an entry in another paragraph style gets that of the others again, with a new style and with Update", async () => {
  const styles = () => { const [a, b] = ["begin", "end"].map((t) => word.body.nodes.findIndex((n) => n.t === t && n.f === list())); return word.body.nodes.slice(a, b).filter((n) => n.c === "\r").map((n) => n.style); };
  for (const change of [() => session.changeStyle("apa"), async () => { newSession(); addSentence(idOf(20), 3); await session.refresh({ thorough: true }); }]) {
    beforeEachTime();
    await documentWith(ids(8));
    const mark = word.body.nodes.find((n, i) => n.c === "\r" && i > word.body.find("Vauthor3, A. "));
    assert.equal(mark.style, "Bibliography");
    mark.style = "Normal";
    await change();
    assert.equal(ways[0].way, "inPlace");
    assert.deepEqual([...new Set(styles())], ["Bibliography"]);
  }
});

test("while the list is written, the person sees how far it is", async () => {
  await documentWith(ids(20));
  const told = [];
  for (const work of [() => { addSentence(idOf(30), 0); return session.refresh(); }, () => session.changeStyle("apa")]) {
    told.length = 0;
    tell = (text) => told.push(text);
    await work();
    const shares = told.filter((t) => t.startsWith("Writing the reference list")).map((t) => Number(/(\d+)%/.exec(t)[1]));
    assert.ok(shares.length && shares.every((x, i) => x <= 100 && (!i || x >= shares[i - 1])), told.join());
  }
  tell = () => {};
});

test("Word puts the entries wrong twice in a row, one by one and all in their place: after that the list is written as a whole", async () => {
  await documentWith(ids(12));
  for (let round = 0; round < 3; round += 1) {
    word.refuseIntersect = round < 2;
    addSentence(idOf(20 + round), 2);
    assert.deepEqual((await session.refresh()).odd, []);
    assert.equal(ways[0].way, "whole");
    assert.equal(Boolean(ways[0].few && ways[0].inPlace), round < 2, JSON.stringify(ways));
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

test("words of the person's right behind the list, or in front of it: they stay, and only what changes is written", async () => {
  const cited = ids(12);
  await documentWith(cited);
  const { nodes } = word.body;
  const put = (at, words) => nodes.splice(at, 0, ...[...words].map((c) => ({ t: "ch", c, fmt: {} })));
  put(nodes.findIndex((n) => n.t === "end" && n.f === list()) + 1, " Typed behind the last entry.");
  put(nodes.findIndex((n) => n.t === "begin" && n.f === list()), "References: ");
  for (const [id, at] of [[idOf(30), 12], [idOf(31), 0], [idOf(32), 5]]) {
    cited.splice(at, 0, id);
    addSentence(id, at);
    let least = Infinity;
    word.beforeSync = () => { least = Math.min(least, shown(list()).split("\r").length); };
    assert.deepEqual((await session.refresh()).odd, []);
    word.beforeSync = null;
    assert.deepEqual([ways[0].way, ways[0].few, least], ["few", "", cited.length - 1]);
    assert.equal(look(list()), (await whole(cited))[0]);
    assert.match(word.text(), /\rReferences: 1\.\t[^]*\)\. Typed behind the last entry\.\r/);
  }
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

// ------------------------------------------------------------------ words that somebody typed into an entry (word/byhand.js)
const inXml = (name, work) => test(`in one piece: ${name}`, async () => {
  givesXml = true;
  try { beforeEachTime(); await work(); } finally { givesXml = false; }
});
const type = (behind, words) => word.body.nodes.splice(word.body.find(behind) + 1, 0, ...[...words].map((c) => ({ t: "ch", c, fmt: { highlight: true } })));
const typed = () => word.body.nodes.filter((n) => n.fmt && n.fmt.highlight).map((n) => n.c).join("");

for (const isMany of [false, true]) {
  const name = `a word typed into an entry stays with Cite and While You Write, with another number, ${isMany ? "in one piece" : "entry by entry"}; Update takes it out and says so`;
  (isMany ? inXml : test)(name, async () => {
    const cited = ids(isMany ? 40 : 12);
    await documentWith(cited);
    type("Paper RAB12CD05", " my own words");
    type("Paper RAB12CD07", "!* ");
    // Papers no other test has: While You Write leaves a marker alone that the add-in has seen before.
    for (const [id, at, options] of [[idOf(isMany ? 0 : 40), 0, {}], [idOf(isMany ? 1 : 41), 2, { meanwhile: true }]]) {
      if (isMany) { deleteSentence(at); cited.splice(at, 1); } else { addSentence(id, at); cited.splice(at, 0, id); }
      const r = await session.refresh(options);
      assert.deepEqual([r.odd, r.typedOver, typed()], [[], [], " my own words!* "]);
      assert.equal(ways[0].way, isMany && !options.meanwhile ? "one" : "few");       // the second time fewer than 40 numbers change
      assert.match(shown(list()), new RegExp(`\\r${cited.indexOf(idOf(5)) + 1}\\.\\t[^\\r]*Paper RAB12CD05 my own words\\. Journal`));
    }
    newSession();                                      // Word was closed in between
    deleteSentence(0);
    cited.shift();
    await session.refresh();
    assert.equal(typed(), " my own words!* ");
    const r = await session.refresh({ thorough: true });
    assert.deepEqual(r.typedOver.map((x) => x.words), ["my own words.", "RAB12CD07!*"]);
    assert.match(describe(r).find((x) => /typed into 2 entries/.test(x.text)).text, /"my own words\." in "\d+\.? \w+author5, A\. Paper/);
    assert.deepEqual([r.odd, typed(), look(list())], [[], "", (await whole(cited))[0]]);
    assert.deepEqual((await session.refresh({ thorough: true })).typedOver, []);
  });
}

test("a word typed into an entry whose reference has changed too, and one typed into a list of one: they stay until Update", async () => {
  const { title } = PAPERS[idOf(3)];
  try {
    await documentWith(ids(6));
    type("Paper RAB12CD03", " typed");
    PAPERS[idOf(3)].title = "Paper with another title";
    addSentence(idOf(20), 0);
    await session.refresh();
    assert.match(shown(list()), /5\.\tVauthor3, A\. Paper RAB12CD03 typed\./);
    assert.deepEqual((await session.refresh({ thorough: true })).typedOver.map((x) => x.words), ["RAB12CD03 typed."]);
    assert.match(shown(list()), /5\.\tVauthor3, A\. Paper with another title\./);
  } finally { PAPERS[idOf(3)].title = title; }
  beforeEachTime();
  await documentWith(ids(1, 1));
  type("Paper RAB12CD01", " typed");
  addSentence(idOf(20), 0);
  await session.refresh();
  assert.match(look(list()), /2\.\tHauthor1, A\. Paper RAB12CD01 typed\. <i>Journal 1<\/i> <b>2<\/b>/);
});

test("what isn't typed by anybody is no reason to leave an entry alone: a corrected reference, other letters and dashes, a list by another program", () => {
  const entries = (...all) => all.map((text, id) => ({ id, runs: [{ text }] }));
  const about = (texts = [], data = [{}]) => () => ({ texts, data });
  const words = (was, is, ...more) => typedInto(was, entries(...is), about(...more)).map((x) => x.words);
  const [a, b] = ["Kim, S. (2020b). Some gels. J. Gels.", "Lee, A. (2019). More gels. J. Gels."];
  assert.deepEqual(words(`${a}\r${b}`, [a.replace("2020b", "2020c"), b]), []);
  assert.deepEqual(words(`${a}\r${b}`, [a.replace("Some", "Other"), b]), ["Some"]);
  assert.deepEqual(words(`${a}\r${b}`, [a.replace("Some", "Other"), b], [a]), []);
  assert.deepEqual(words(`${b}\r${a}`, [b, a.replace("Kim, S.", "\u2014\u2014\u2014.")], [], [{ author: [{ family: "Kim", given: "Sun" }] }]), []);
  assert.deepEqual(words(`${a}\r${b}`, [a, b.replace(" More", "")]), ["More"]);
  assert.deepEqual(words(`${a}\r${b}`, [a.replace("gels", "gels and more"), b]), []);              // somebody took words out
  const others = Array.from({ length: 9 }, (_, i) => `Kim, S. (200${i}). Paper ${"xyz".repeat(i + 1)}. J. Gels.`);
  assert.deepEqual(words(others.map((x, i) => (i % 3 ? x.replace("Paper", "Article") : x)).join("\r"), others), []);
  assert.deepEqual(words(`${a}\r${b} See [[flor: Kim 2020 #RAB12CD34E]].`, [a, b]), []);           // Update says that of a marker itself
});

test("a list that was deleted and inserted again: each entry has the look of the list's style, not that of the line it is put in", async () => {
  for (const xml of ["", "styled", "unstyled"]) {        // the last: Word gives no style for the only paragraph of the list, whatever is asked
    const isMany = xml !== "";
    givesXml = isMany;
    try {
      beforeEachTime();
      const cited = ids(isMany ? 40 : 8);
      await documentWith(cited);
      Object.assign(word.styles.Bibliography, { firstLineIndent: -20, leftIndent: 20 });              // the person's own
      const { nodes } = word.body;
      const [from, to] = ["begin", "end"].map((t) => nodes.findIndex((n) => n.t === t && n.f === list()));
      nodes.splice(from, to + 1 - from);
      word.styles.Normal = { firstLineIndent: 36 };
      const mark = nodes.slice(from).find((n) => n.c === "\r");
      Object.assign(mark, { style: "Normal", own: { lineSpacing: 24 } });
      word.selection = word.body.range(from, from);
      word.badXml = xml;
      await session.addList();
      word.badXml = null;
      const marks = nodes.filter((n) => n.t === "ch" && n.c === "\r").slice(cited.length, 2 * cited.length);
      assert.equal(ways[0].way, isMany ? "one" : "whole");
      assert.deepEqual(marks.map((n) => [n.style, { ...LAYOUT, ...word.styles[n.style], ...n.own }]),
        cited.map(() => ["Bibliography", { ...LAYOUT, ...word.styles.Bibliography }]));
      assert.deepEqual([word.styles.Bibliography.leftIndent, look(list())], [20, (await whole(cited))[0]]);
      const cite = idOf(isMany ? 0 : 20);                                                             // and one more at its end
      addSentence(cite, cited.length);
      await session.refresh();
      assert.ok(nodes.filter((n) => n.t === "ch" && n.c === "\r").slice(cited.length + 1, -1).every((n) => n.style === "Bibliography"));
    } finally { givesXml = false; }
  }
});

// ------------------------------------------------------------------ in one piece (word/onepiece.js)
const marksOf = () => list().story.nodes.slice(list().story.nodes.findIndex((n) => n.t === "sep" && n.f === list())).filter((n) => n.c === "\r");

inXml("an entry in another paragraph style gets that of the others with the first Update of a session, however the list is written", async () => {
  for (const [way, can, count] of [["few", 1.3, 10], ["few", 1.4, 10], ["one", 1.4, 40]]) {
    beforeEachTime();
    word.can.WordApiDesktop = can;
    await documentWith(ids(count));
    const { asked } = word.log;
    marksOf()[3].style = "Normal";
    newSession();
    addSentence(idOf(41), 0);
    assert.deepEqual([(await session.refresh({ thorough: true })).odd, ways[0].way], [[], way]);
    assert.deepEqual([...new Set(marksOf().slice(0, count + 1).map((n) => n.style))], ["Bibliography"], `${way} ${can}`);
    assert.ok(word.log.asked > asked + count);
  }
});

inXml("a new style: the look of the first entry is its own, and the others don't get it", async () => {
  await documentWith(ids(30));
  marksOf()[0].style = "Normal";                       // or with a page break in front of it
  await session.changeStyle("apa");
  assert.equal(ways[0].way, "one");
  assert.deepEqual(marksOf().slice(0, 30).map((n) => n.style), ["Normal", ...ids(29).map(() => "Bibliography")]);
});

inXml("a new style doesn't show that Word keeps the layout of a list in one piece: that is still looked at afterwards", async () => {
  await documentWith(ids(42), "apa");
  newSession();
  await session.changeStyle("nature");
  assert.equal(ways[0].way, "one");
  word.past = [];
  for (const [bad, way, why] of [["look", "few", /Indent/], [null, "one", /^$/], ["look", "one", /^$/]]) {          // once it was right, nobody asks anymore
    word.badXml = bad;
    deleteSentence(0);
    await session.refresh();
    assert.equal(ways[0].way, way);
    assert.match(ways[0].one, why);
  }
});

for (const style of ["nature", "apa"]) {
  inXml(`${style}: whatever comes, goes or moves, the list is the same as one written step by step`, async () => {
    const next = numbers(style.length + 1);
    const cited = ids(26);
    await documentWith(cited, style);
    assert.deepEqual([now(), ways[0].way], [await whole(cited, style), "one"]);       // a new list
    let unused = ids(14, 26);
    const seen = [];
    for (let round = 0; round < (style === "apa" ? 5 : 12); round += 1) {
      const at = [0, cited.length, 1][round] ?? next(cited.length);
      const count = 1 + next(3);
      if (round % 3 < 2) {
        for (const id of unused.splice(0, count)) { addSentence(id, at); cited.splice(at, 0, id); }
      } else for (let k = 0; k < count; k += 1) { deleteSentence(0); cited.shift(); }
      if (round % 4 === 3) newSession();                // Word was closed in between, say
      const r = await session.refresh({ thorough: round % 2 > 0 });
      assert.deepEqual(r.odd, []);
      assert.deepEqual(now(), await whole(cited, style), `round ${round}`);
      seen.push(ways[0].way);
    }
    if (style === "nature") assert.ok(seen.filter((way) => way === "one").length >= 3, seen.join());     // in APA few entries change
  });
}

inXml("a new number for each entry is one write and one step for Undo", async () => {
  await documentWith(ids(40));
  const old = shown(list());
  deleteSentence(0);
  word.past = [];
  const { pieces } = word;
  await session.refresh();
  assert.deepEqual([word.pieces - pieces, ways], [1, [{ one: "", way: "one" }]]);
  // Each of the 39 citations has one step for its number, and the list has one.
  assert.equal(word.past.length, 40);
  word.undo();
  assert.equal(shown(list()), old);
  const r = await session.refresh();
  assert.deepEqual([r.odd, r.questions, now()], [[], [], await whole(ids(39, 1))]);
});

inXml("the first Update of a session writes only what isn't right: what stands beside the text of an entry stays, and formats changed by hand go", async () => {
  const cited = ids(30);
  await documentWith(cited);
  const { nodes } = word.body;
  const at = (text) => word.body.find(text);
  nodes.splice(at("Paper RAB12CD05"), 0, { t: "note", note: { kind: "Footnote", story: word.body } });       // or a comment
  type("Paper RAB12CD07.", " ");                       // a space more
  for (let i = at("Paper RAB12CD09") - 4; i <= at("Paper RAB12CD09"); i += 1) nodes[i].fmt = { ...nodes[i].fmt, bold: true };
  for (let i = at("11.\t") - 3; i <= at("11.\t"); i += 1) nodes[i].fmt = { ...nodes[i].fmt, bold: true };                                 // and only a number
  assert.match(look(list()), /<b>11\.\t<\/b>/);
  for (const [id, place] of [[idOf(35), 30], [idOf(34), 0]]) {      // four entries, then one and all the numbers; all of it would be 500 writes
    newSession();                                      // Word was closed in between
    addSentence(id, place);
    cited.splice(place, 0, id);
    const { writes } = word.log;
    const r = await session.refresh({ thorough: true });
    assert.deepEqual([r.odd, r.typedOver, ways[0].way, look(list())], [[], [], "few", (await whole(cited))[0]]);
    assert.ok(word.log.writes - writes < 110, `${word.log.writes - writes} writes`);
    assert.ok(nodes.some((n) => n.t === "note"), "it is still there");
  }
});

inXml("a new style, and what the person changed in entries that stay", async () => {
  await documentWith(ids(30));
  list().story.nodes.filter((n) => n.c === "J").forEach((n) => { n.fmt = { ...n.fmt, bold: true }; });
  newSession();
  addSentence(idOf(35), 0);
  await session.refresh();                             // the others only get another number
  assert.deepEqual([ways[0].way, (look(list()).match(/<b>J<\/b>|<i><b>J|<b>J/g) || []).length > 25], ["one", true]);
  await session.changeStyle("apa");
  assert.equal(ways[0].way, "one");
  assert.deepEqual(now(), await whole([idOf(35), ...ids(30)], "apa"));
});

inXml("what each paragraph looks like isn't asked one by one, with the first list in one piece or with another style: that takes Word about 10 seconds for 150", async () => {
  await documentWith(ids(38));
  const { styles } = word;
  const marks = () => { const { nodes } = word.body; const at = nodes.findIndex((n) => n.t === "sep" && n.f === list()); return nodes.slice(at).filter((n) => n.c === "\r"); };
  const asks = async (work) => { const { asked } = word.log; const { pieces } = word; await work(); assert.equal(word.pieces - pieces, 1); return word.log.asked - asked; };
  newSession();
  addSentence(idOf(38), 0);
  assert.ok(await asks(() => session.refresh()) < 15);
  assert.ok(await asks(() => session.changeStyle("apa")) < 30);
  assert.deepEqual([styles.Bibliography.leftIndent, marks().filter((n) => n.own && Object.keys(n.own).length)], [36, []]);

  // As EndNote writes them, with a layout of their own on each entry. The line behind the list keeps its own.
  styles["EndNote Bibliography"] = {};
  marks().forEach((n) => { Object.assign(n, { style: "EndNote Bibliography", own: { firstLineIndent: 0, spaceAfter: 6 } }); });
  assert.ok(await asks(() => session.changeStyle("nature")) < 40);
  const layouts = marks().map(({ style, own = {} }) => [style, own.firstLineIndent ?? styles[style].firstLineIndent, own.spaceAfter ?? styles[style].spaceAfter].join());
  assert.deepEqual([...new Set(layouts.slice(0, 39))], ["EndNote Bibliography,-19.2,0"]);
  assert.deepEqual([layouts.length, layouts[39]], [40, "EndNote Bibliography,0,6"]);
  assert.ok(marks().slice(1, 38).every((n) => !Object.keys(n.own || {}).length), "their style does it, so changes to the style still reach them");
  assert.equal(now()[0], (await whole([idOf(38), ...ids(38)]))[0]);
});

for (const [what, reason] of [["line", /empty line|entries|paragraphs/], ["lost", /gone/], ["text", /another text/], ["look", /Indent/], ["error", /GeneralException/]]) {
  inXml(`Word does it wrong ("${what}"): it is taken back, and the list written as before; after two times it isn't tried`, async () => {
    await documentWith(ids(40));
    word.past = [];
    newSession();
    word.badXml = what;
    const cited = ids(40);
    for (let round = 0; round < 3; round += 1) {
      deleteSentence(0);
      cited.shift();
      const { pieces } = word;
      const r = await session.refresh();
      assert.deepEqual(r.odd, []);
      assert.deepEqual(now(), await whole(cited), `round ${round}`);
      assert.deepEqual([word.pieces - pieces, ways[0].way], [round < 2 && what !== "error" ? 1 : 0, "few"], `round ${round}`);
      if (round < 2) assert.match(ways[0].one, reason); else assert.equal(ways[0].one, undefined);
    }
  });
}

inXml("the list is gone and Word doesn't bring it back: it says so", async () => {
  await documentWith(ids(40));
  newSession();
  Object.assign(word, { badXml: "lost", past: [], undo() {} });
  deleteSentence(0);
  await assert.rejects(session.refresh(), /lost the reference list.*Undo in Word/);
});

inXml("not in a Word that can't undo for an add-in, and not on the web", async () => {
  await documentWith(ids(40));
  const { pieces } = word;
  word.can.WordApiDesktop = 1.3;
  deleteSentence(0);
  await session.refresh();
  assert.deepEqual([word.pieces, ways[0].way, ways[0].one], [pieces, "few", undefined]);
});

inXml("a list with more in it than text is written step by step", async () => {
  const cited = ids(40);
  await documentWith(cited);
  const { nodes } = word.body;
  nodes.splice(word.body.find("Paper RAB12CD05"), 0, { t: "note", note: { kind: "Footnote", story: word.body } });
  deleteSentence(0);
  await session.refresh();
  assert.deepEqual([ways[0].way, ways[0].one], ["few", "there is w:footnoteReference in the list"]);
  assert.ok(word.body.nodes.some((n) => n.t === "note"), "it is still there");
});

test("the XML: how the text looks, whatever stands beside it", () => {
  const r = (text, props = "") => `<w:r w:rsidR="1">${props && `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
  const xml = (...all) => `<pkg:package><w:body>${all.map((p) => `<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${p}</w:p>`).join("")}<w:sectPr/></w:body></pkg:package>`;
  const looks = (text, ...all) => looksOf(xml(...all), text).map((x) => [x.text, ["i", "b", "sup", "sub", "sc", "u"].filter((f) => x[f]).join(" ")]);
  const NONE = "i b sup sub sc u";
  assert.deepEqual(looks("1.\tKim \u0026 Lee\r2.\tH2O", `<w:r><w:t>1.</w:t><w:tab/></w:r><w:commentRangeStart w:id="0"/>${r("Kim &amp; ", '<w:i w:val="0"/><w:b/>')}${r("Lee", "<w:i/><w:iCs/>")}` +
    '<w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>',
  `${r("2.")}<w:r><w:tab/></w:r>${r("H")}${r("2", '<w:vertAlign w:val="subscript"/>')}<w:ins w:id="1">${r("O", '<w:u w:val="none"/><w:smallCaps/>')}</w:ins>`),
  [["1.\t", ""], ["Kim & ", "b"], ["Lee", "i"], ["\n", ""], ["2.\tH", ""], ["2", "sub"], ["O", "sc"]]);
  assert.deepEqual(looks("A link\rNo way\rOther", `${r("A ")}<w:hyperlink r:id="rId4">${r("link", '<w:rStyle w:val="Hyperlink"/>')}</w:hyperlink>`,
    r("No way", '<w:rStyle w:val="Strong"/>'), r("text")), [["A link", ""], ["\n", ""], ["No way", NONE], ["\n", ""], ["Other", NONE]]);
  assert.deepEqual([looksOf("", "A"), looksOf(xml(r("A")), "A\rB")], [null, null]);
});

test("the XML: the styles of the entries, unless one has a layout of its own", () => {
  const p = (style, more = "", mark = "") => `<w:p><w:pPr>${style && `<w:pStyle w:val="${style}"/>`}${more}<w:rPr>${mark}</w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>`;
  const style = (id, name, more = "") => `<w:style w:type="paragraph"${more} w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
  const names = (...all) => stylesOf(`<pkg:package><w:body>${all.join("")}<w:sectPr/></w:body><w:styles>${style("a", "Normal", ' w:default="1"')}${style("a3", "Bibliography")}${style("b", "Mine &amp; theirs")}</w:styles></pkg:package>`, all.map(() => "A").join("\r"), { isPlain });
  const own = '<w:ind w:left="720"/>';
  let isPlain = true;
  assert.deepEqual(names(p("", own), p("a3", "<w:tabs/>", '<w:spacing w:val="20"/>'), p("a3"), p("", own)), ["Bibliography"]);
  assert.deepEqual(names(p("a3"), p("a3"), p("b"), p(""), "<w:p><w:r><w:t>A</w:t></w:r></w:p>", p("a3")), ["Bibliography", "Mine & theirs", "Normal"]);
  for (const more of [own, '<w:spacing w:after="0"/>', '<w:numPr><w:numId w:val="1"/></w:numPr>', "<w:pPrChange/>"]) assert.equal(names(p("a3"), p("a3", more), p("a3")), null, more);
  assert.deepEqual([names(p("a3"), p("c"), p("a3")), names(p("a3"), p("a3")), stylesOf("", "A\rB\rC")], [null, null, null]);
  isPlain = false;                                     // when only their names matter
  assert.deepEqual(names(p("a3"), p("a3", own), p("b"), p("a3")), ["Bibliography", "Mine & theirs"]);
});

test("the XML: only what is known, each property in its place, and everything else as it was", () => {
  const p = (inner, props = "<w:pStyle w:val=\"Bibliography\"/>") => `<w:p w:rsidR="1"><w:pPr>${props}</w:pPr>${inner}</w:p>`;
  const r = (text, props = "") => `<w:r>${props && `<w:rPr>${props}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
  const xml = (...all) => `<pkg:package><w:body>${all.join("")}<w:sectPr/></w:body></pkg:package>`;
  const own = '<w:rFonts w:ascii="Arial"/><w:i/><w:noProof/><w:sz w:val="20"/><w:lang w:val="de-DE"/>';
  const doc3 = xml(p(r("1", own) + "<w:proofErr w:type=\"x\"/>" + r("2. Kim &amp; Ng, H", own)), p(r("13. Lee", own)), p(r("14. Moss")));
  const old = "12. Kim & Ng, H\r13. Lee\r14. Moss";
  const want = [{ text: "1. Kim & Ng, H\n2. " }, { text: "Lu", b: true, sup: true }, { text: "\n3. Moss" }];
  const { xml: made } = onePiece(doc3, old, want);
  assert.equal(made, xml(p(`<w:r><w:rPr>${own}</w:rPr><w:t xml:space="preserve">1. Kim &amp; Ng, H</w:t></w:r>`),
    p('<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:noProof/><w:sz w:val="20"/><w:lang w:val="de-DE"/></w:rPr><w:t xml:space="preserve">2. </w:t></w:r>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:bCs/><w:noProof/><w:sz w:val="20"/><w:vertAlign w:val="superscript"/><w:lang w:val="de-DE"/></w:rPr><w:t xml:space="preserve">Lu</w:t></w:r>').replace(' w:rsidR="1"', ""),
    p('<w:r><w:t xml:space="preserve">3. Moss</w:t></w:r>')));
  const why = (...all) => onePiece(xml(...all), old, want).why;
  const three = (extra) => [p(r("12. Kim &amp; Ng, H") + extra), p(r("13. Lee")), p(r("14. Moss"))];
  assert.equal(why(...three("")), undefined);
  assert.equal(why(...three('<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>')), undefined);
  for (const extra of ['<w:bookmarkStart w:id="0" w:name="mine"/><w:bookmarkEnd w:id="0"/>', '<w:hyperlink r:id="rId4"><w:r><w:t>x</w:t></w:r></w:hyperlink>', "<w:ins><w:r><w:t>x</w:t></w:r></w:ins>",
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', "<w:r><w:br/></w:r>", '<w:commentRangeStart w:id="1"/>', "<w:r><w:rPr><w:b/><w:rPrChange/></w:rPr><w:t>x</w:t></w:r>", "<w:sdt/>"]) assert.match(why(...three(extra)), /in the list/, extra);
  assert.match(why("<w:tbl/>", ...three("")), /w:tbl in the list/);
  assert.match(why(...three("").slice(1)), /another text/);
  assert.match(onePiece("", old, want).why, /without a text/);

  // What stands in an entry beside its text: a style on a few words goes with them, and a page break stays with the first entry.
  const [strong, there] = ['<w:rStyle w:val="Strong"/><w:sz w:val="20"/>', '<w:pStyle w:val="Bibliography"/>'];
  const all = xml(p(r("Kim"), `${there}<w:pageBreakBefore/>`), p(r("Lee, B.", strong) + r(" Oil.", '<w:sz w:val="20"/>')), p(r("Moss")), p(r("Nash")));
  const piece = (texts) => onePiece(all, "Kim\rLee, B. Oil.\rMoss\rNash", [{ text: texts.join("\n") }], { all: true }).xml;
  assert.equal(piece(["Kim", "Lee, B. Oil.", "Moss", "Nash"]), xml(p('<w:r><w:t xml:space="preserve">Kim</w:t></w:r>', `${there}<w:pageBreakBefore/>`),
    p('<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">Lee, B. Oil.</w:t></w:r>'), ...["Moss", "Nash"].map((x) => p(`<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`))));
  for (const texts of [["K", "L", "M", "N", "O"], ["Adams", "Kim", "Moss", "Nash"]]) {
    assert.deepEqual([...piece(texts).matchAll(/<w:pPr>(.*?)<\/w:pPr>/g)].map((m) => m[1].includes("pageBreakBefore")), texts.map((_, i) => i === 0), texts.join());
  }
});

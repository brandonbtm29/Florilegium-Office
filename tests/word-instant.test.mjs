// Instant Formatting: when it looks, when it updates, and when it keeps still.
import { test } from "node:test";
import assert from "node:assert/strict";
import { createInstant, signatureOf } from "../word/instant.js";
import { ITEM_URI, citationCode, newCitation } from "../word/zotero.js";

// A document that is a line of letters (citations) and markers, a clock that only moves when told, and a list of what happened.
// "[[X]]" is a marker that can't become a citation.
function setup({ slow = 0, ...more } = {}) {
  const s = { doc: "A B", now: 0, timers: [], done: [], fail: false, back: [], halfway: [], unsure: [], zotero: 0, offline: false };
  const cites = () => s.doc.replace(/ *\[\[.\]\]/g, "");
  s.instant = createInstant({
    look: async () => {
      s.done.push("look"); s.now += slow;
      return { cites: cites(), markers: s.doc.match(/\[\[.\]\]/g) || [], back: s.back, halfway: s.halfway, unsure: s.unsure, zotero: s.zotero };
    },
    update: async () => {
      s.done.push("update");
      if (s.fail) throw new Error("closed");
      if (!s.offline) s.doc = s.doc.replace(/\[\[([^X])\]\]/g, (all, x) => (s.back.includes(all) ? all : x));
      const left = (s.doc.match(/\[\[.\]\]/g) || []).map((text) => ({ text, [s.again ? "again" : "offline"]: s.offline }));
      const done = { cites: cites(), markers: { left } };
      if (s.meanwhile) { s.doc += s.meanwhile; s.meanwhile = ""; }
      return done;
    },
    clock: () => s.now,
    later: (f, ms) => { const t = { f, at: s.now + ms }; s.timers.push(t); return t; },
    forget: (t) => { s.timers = s.timers.filter((x) => x !== t); }, ...more });
  s.wait = async (ms) => {
    s.now += ms;
    const due = s.timers.filter((t) => t.at <= s.now);
    s.timers = s.timers.filter((t) => t.at > s.now);
    due.forEach((t) => t.f());
    for (let i = 0; i < 20; i += 1) await null;
  };
  s.told = () => s.done.splice(0).join(" ");
  return s;
}

test("a typed marker becomes a citation once it is quiet", async () => {
  const s = setup();
  await s.instant.set(true);
  assert.equal(s.told(), "look");                      // what is there counts as seen
  s.doc = "A [[C]] B"; s.instant.touched();
  await s.wait(1500); s.instant.touched();             // still typing
  await s.wait(1500);
  assert.equal(s.told(), "");
  await s.wait(500);
  assert.equal(s.told(), "look update");               // what it wrote it knows
  assert.equal(s.doc, "A C B");
  s.instant.touched();                                 // Word reports its own changes too
  await s.wait(2000);
  assert.equal(s.told(), "look");
  assert.equal(s.timers.length, 0);                    // and then it is still
});

test("a marker that an Undo has brought back waits; the same words typed elsewhere don't", async () => {
  const s = setup();
  await s.instant.set(true);
  s.back = ["[[C]]"]; s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look look");
  s.doc = "A [[C]] B [[C]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
});

test("words that change are no reason to update, citations that move are", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc = "B A"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
});

test("a marker that can't become a citation is tried once, one typed during an update is not missed", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[X]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc += " B"; s.meanwhile = " [[C]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  assert.equal(s.doc, "A [[X]] B [[C]]");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  assert.equal(s.doc, "A [[X]] B C");
});

test("a marker the person was still changing: it is tried again", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[C]] B"; s.offline = true; s.again = true; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  s.offline = false; s.instant.touched(); await s.wait(4000);
  assert.deepEqual([s.told(), s.doc], ["look update", "A C B"]);
});

test("typed while Florilegium is closed: it is tried again when something changes, also after many times", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.offline = true; s.doc = "A [[C]] B";
  for (let i = 0; i < 8; i += 1) { s.instant.touched(); await s.wait(30000); }
  assert.equal(s.told(), Array(8).fill("look update").join(" "));
  assert.match(s.instant.times(), /Florilegium isn't running/);
  assert.equal(s.timers.length, 0);
  s.offline = false; s.instant.touched(); await s.wait(30000);
  assert.equal(s.doc, "A C B");
});

test("Undo stays undone", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.doc, "A C B"); s.told();
  s.back = ["[[C]]"]; s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);      // Undo
  assert.equal(s.told(), "look");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc = "A [[C]] B [[D]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.doc, "A [[C]] B D");                  // the next one counts again, and the first stays undone
  s.instant.touched(); await s.wait(2000); s.told();
  s.doc = "[[C]] D"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");               // as does a citation that is deleted
});

test("several markers converted at once: wherever Undo stops, it stays undone", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[C]] [[D]] B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.doc, "A C D B"); s.told();
  for (const [doc, back] of [["A [[C]] D B", ["[[C]]"]], ["A [[C]] [[D]] B", ["[[C]]", "[[D]]"]]]) {
    Object.assign(s, { doc, back }); s.instant.touched(); await s.wait(9000);
    assert.deepEqual([s.told(), s.doc], ["look", doc]);
  }
});

test("off, it does nothing", async () => {
  const s = setup();
  s.doc = "[[C]]"; s.instant.touched(); await s.wait(9000);
  assert.equal(s.told(), "");
  await s.instant.set(true); s.told();
  s.doc = "B A"; s.instant.touched();
  await s.instant.set(false); await s.wait(9000);
  assert.equal(s.told(), "");
  assert.equal(s.instant.isOn(), false);
});

test("a slow document is looked at less often", async () => {
  const s = setup({ slow: 1500 });
  await s.instant.set(true); s.told();
  s.instant.touched(); await s.wait(5000);
  assert.equal(s.told(), "");
  await s.wait(1000);
  assert.equal(s.told(), "look");
  assert.equal(s.instant.times(), "the last look took 1500 ms; it waits 6000 ms after a change");
  const slower = setup({ slow: 30000 });
  await slower.instant.set(true); slower.told();
  slower.instant.touched(); await slower.wait(30000);
  assert.equal(slower.told(), "look");
});

test("in a slow document a new marker doesn't wait: what changed is read first", async () => {
  const s = setup({ slow: 5000, peek: async (paragraphs) => { s.done.push(`peek ${paragraphs}`); return s.peeked; } });
  await s.instant.set(true); s.told();
  s.peeked = [];
  s.instant.touched(["P1"]); s.instant.touched(["P2", "P1"]); await s.wait(2000);
  assert.equal(s.told(), "peek P1,P2");                // only words
  await s.wait(18000);
  assert.equal(s.told(), "look");
  s.doc = "A [[C]] B"; s.peeked = ["[[C]]"];
  s.instant.touched(["P1"]); await s.wait(2000);
  assert.equal(s.told(), "peek P1 look update");
  assert.equal(s.timers.length, 0);
  s.doc += " [[X]]"; s.peeked = ["[[X]]"];             // one that has to stay is no news the second time
  s.instant.touched(["P1"]); await s.wait(2000);
  assert.equal(s.told(), "peek P1 look update");
  s.instant.touched(["P1"]); await s.wait(2000);
  assert.equal(s.told(), "peek P1");
  s.peeked = null; s.instant.touched(["P3"]); await s.wait(2000);          // a paragraph that is gone, and is forgotten
  s.peeked = []; s.instant.touched(["P1"]); await s.wait(2000);
  assert.equal(s.told(), "peek P1,P3 peek P1");
});

test("a marker typed while it peeked waits for its own quiet moment, and after an error it doesn't hurry", async () => {
  let answer;
  const s = setup({ slow: 5000, peek: () => new Promise((r) => { s.done.push("peek"); answer = r; }) });
  await s.instant.set(true); s.told();
  s.doc = "A [[C]] B";
  s.instant.touched(["P1"]); await s.wait(2000);
  s.instant.touched(["P1"]); answer(["[[C]]"]); await s.wait(0);
  assert.equal(s.told(), "peek");
  s.fail = true;
  await s.wait(2000); answer(["[[C]]"]); await s.wait(0);
  assert.equal(s.told(), "peek look update");
  s.instant.touched(["P1"]); await s.wait(29000);
  assert.equal(s.told(), "");
});

test("in the middle of an Undo it leaves the document alone, and looks again when it changes", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.halfway = ["[[C]]"]; s.back = ["[[C]]"]; s.doc = "A [[C]] C B"; s.instant.touched(); await s.wait(9000);
  assert.equal(s.told(), "look");
  s.instant.touched(); await s.wait(9000);
  assert.equal(s.told(), "look");
  s.halfway = []; s.doc = "A C B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
});

test("an Undo that stops halfway, and the person goes on writing: it works again, and leaves that place alone", async () => {
  for (const [next, then] of [["A [[C]] C B [[D]]", "A [[C]] C B D"], ["A [[C]] C", "A [[C]] C"]]) {       // a new marker, a citation deleted
    const s = setup();
    await s.instant.set(true); s.told();
    s.halfway = ["[[C]]"]; s.back = ["[[C]]"]; s.doc = "A [[C]] C B"; s.instant.touched(); await s.wait(9000);
    s.doc = next; s.instant.touched(); await s.wait(9000);
    assert.deepEqual([s.told(), s.doc], ["look look update", then]);
    s.instant.touched(); await s.wait(9000);
    assert.equal(s.told(), "look");
  }
});

test("a marker that may be there by an Undo: it waits for Update, and once Update has left it there it is in the way no longer", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.unsure = ["[[X]]"]; s.doc = "A [[X]] B"; s.instant.touched(); await s.wait(9000);
  s.instant.touched(); await s.wait(9000);
  assert.equal(s.told(), "look look");
  await s.instant.during(async () => ({ cites: "A B", markers: { left: [{ text: "[[X]]" }] } }));
  assert.equal(s.told(), "");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");                      // nothing new
  s.doc = "A [[X]] B [[D]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  assert.equal(s.doc, "A [[X]] B D");
});

test("while Zotero is at work it waits", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.zotero = 1; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.zotero = 0; s.doc = "A Z B"; await s.wait(4000);   // it looks again by itself
  assert.equal(s.told(), "look update");
});

test("a field Zotero left for good, in an insert that was cut short: it doesn't wait for ever, nor look for ever", async () => {
  const s = setup();
  s.zotero = 1;
  await s.instant.set(true); s.told();                 // there before: it is in nobody's way
  s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);
  assert.deepEqual([s.told(), s.doc], ["look update", "A C B"]);
  s.zotero = 2; s.doc = "A C B [[D]]"; s.instant.touched();
  for (let i = 0; i < 20; i += 1) await s.wait(30000);
  assert.deepEqual([s.told(), s.doc], ["look look look look look look update", "A C B D"]);
  assert.equal(s.timers.length, 0);
});

test("an update that writes a little and fails each time doesn't go on for ever", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.fail = true; s.doc = "A [[C]] B";
  for (let i = 0; i < 20; i += 1) { s.instant.touched(); await s.wait(30000); }          // Word reports what it wrote
  assert.equal(s.told().match(/update/g).length, 5);
  assert.match(s.instant.times(), /the last one didn't work \(5\): closed/);
  s.fail = false; s.doc = "A [[C]] B!"; s.instant.touched(); await s.wait(30000);
  assert.equal(s.doc, "A C B!");
});

test("what fails is tried again at the next change, more and more seldom", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.fail = true; s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update");
  await s.wait(60000);
  assert.equal(s.told(), "");                          // not by itself
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "");
  s.fail = false; await s.wait(2000);
  assert.equal(s.told(), "look update");
});

test("never at the same time as a button, and what a button did counts as seen", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  let finish;
  const button = s.instant.during(async () => { s.done.push("button"); await new Promise((r) => { finish = r; }); s.doc = "A B C"; s.done.push("done"); return 7; });
  await s.wait(0);
  s.instant.touched(); await s.wait(5000);
  assert.equal(s.told(), "button");
  finish();
  assert.equal(await button, 7);
  await s.wait(0);
  assert.equal(s.told(), "done look look");            // the look that waited sees nothing new
  await assert.rejects(s.instant.during(async () => { throw new Error("no style"); }), /no style/);
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
});

test("a marker typed while a button works, or just before one that doesn't take markers, is new at the next look", async () => {
  for (const result of [{ cites: "A B C", markers: { left: [] } }, { cites: "A B C" }]) {
    const s = setup();
    await s.instant.set(true); s.told();
    await s.instant.during(async () => { s.doc = "A B C [[D]]"; return result; });
    assert.equal(s.told(), "");
    s.instant.touched(); await s.wait(2000);
    assert.deepEqual([s.told(), s.doc], ["look update", "A B C D"]);
  }
});

test("what counts as a change", () => {
  const code = (id, how = {}, more = {}) => citationCode(Object.assign(newCitation([{ id, uris: [ITEM_URI + id], itemData: { id } }]), more,
    { citationItems: [{ id, uris: [ITEM_URI + id], itemData: { id, title: "x" }, ...how }] }));
  const d = (raws, markers = [], more = {}) => signatureOf({ citations: raws.map((raw) => ({ raw, text: "x" })), other: { temp: 0 }, unfinished: 0,
    markers: markers.map((text) => ({ text })), ...more });
  const [a, b] = [code("RA"), code("RB")];
  const known = d([a, b]);
  assert.deepEqual(d([code("RA", {}, { citationID: "other" }), b]), known);              // only written differently
  for (const other of [d([b, a]), d([a]), d([a, b, b]), d([a, b], ["[[flor: x]]"]), d([code("RA", { locator: "3" }), b]),
    d([a, " ADDIN ZOTERO_ITEM {"])]) assert.notDeepEqual(other, known);
  // An update may change the places of papers in a citation: Undo of that isn't a change, unless the person has put them in order.
  const both = (ids, unsorted) => citationCode(Object.assign(newCitation([]), { properties: { unsorted }, citationItems: ids.map((id) => ({ id, uris: [ITEM_URI + id], itemData: { id } })) }));
  assert.deepEqual(d([both(["RA", "RB"])]), d([both(["RB", "RA"])]));
  assert.notDeepEqual(d([both(["RA", "RB"], true)]), d([both(["RB", "RA"], true)]));
  assert.equal(d([a], [], { other: { temp: 1 } }).zotero, 1);
  assert.deepEqual(d([]), { cites: "", markers: [], back: [], halfway: [], unsure: [], zotero: 0 });
  const undone = (how) => d([a, b], [], { markers: [{ text: "[[flor: x]]", ...how }] });
  assert.deepEqual(undone({ back: true }), { ...known, markers: ["[[flor: x]]"], back: ["[[flor: x]]"] });
  assert.deepEqual(undone({ isHalfway: true }), { ...known, markers: ["[[flor: x]]"], halfway: ["[[flor: x]]"] });
  assert.equal(d([a], [], { unfinished: 1 }).halfway.length, 0);   // left by an Undo of Cite: it waits for a click, and is in nobody's way
  assert.deepEqual(undone({ twin: "undone" }), { ...known, halfway: ["[[flor: x]]"] });
  assert.deepEqual(d([a, b], [], { markers: [{ text: "[[flor: x]]", twin: "unsure" }] }), { ...known, markers: ["[[flor: x]]"], unsure: ["[[flor: x]]"] });
});

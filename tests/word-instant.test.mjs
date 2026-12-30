// Instant Formatting: when it looks, when it updates, and when it keeps still.
import { test } from "node:test";
import assert from "node:assert/strict";
import { createInstant, signatureOf } from "../word/instant.js";

// A document that is a line of letters (citations) and markers, a clock that only moves when told, and a list of what happened.
// "[[X]]" is a marker that can't become a citation.
function setup({ slow = 0, ...more } = {}) {
  const s = { doc: "A B", now: 0, timers: [], done: [], fail: false };
  s.instant = createInstant({
    look: async () => {
      s.done.push("look"); s.now += slow;
      return s.doc && { cites: s.doc.replace(/ *\[\[.\]\]/g, ""), markers: s.doc.match(/\[\[.\]\]/g) || [] };
    },
    update: async () => {
      s.done.push("update");
      if (s.fail) throw new Error("closed");
      s.doc = s.doc.replace(/\[\[([^X])\]\]/g, "$1");
      const left = (s.doc.match(/\[\[X\]\]/g) || []).map((text) => ({ text }));
      if (s.meanwhile) { s.doc += s.meanwhile; s.meanwhile = ""; }
      return { markers: { left } };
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
  assert.equal(s.told(), "look update look");
  assert.equal(s.doc, "A C B");
  s.instant.touched();                                 // Word reports its own changes too
  await s.wait(2000);
  assert.equal(s.told(), "look");
  assert.equal(s.timers.length, 0);                    // and then it is still
});

test("words that change are no reason to update, citations that move are", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc = "B A"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update look");
});

test("a marker that can't become a citation is tried once, one typed during an update is not missed", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[X]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update look");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc += " B"; s.meanwhile = " [[C]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update look");
  assert.equal(s.doc, "A [[X]] B [[C]]");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look update look");
  assert.equal(s.doc, "A [[X]] B C");
});

test("Undo stays undone", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.doc, "A C B"); s.told();
  s.doc = "A [[C]] B"; s.instant.touched(); await s.wait(2000);      // Undo
  assert.equal(s.told(), "look");
  s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc = "A [[C]] B [[D]]"; s.instant.touched(); await s.wait(2000);
  assert.equal(s.doc, "A C B D");                      // the next change counts again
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
  s.instant.touched(); await s.wait(14000);
  assert.equal(s.told(), "");
  await s.wait(1000);
  assert.equal(s.told(), "look");
  const slower = setup({ slow: 30000 });
  await slower.instant.set(true); slower.told();
  slower.instant.touched(); await slower.wait(60000);
  assert.equal(slower.told(), "look");
});

test("while Zotero is at work it waits", async () => {
  const s = setup();
  await s.instant.set(true); s.told();
  s.doc = null; s.instant.touched(); await s.wait(2000);
  assert.equal(s.told(), "look");
  s.doc = "A Z B"; await s.wait(2000);                 // it looks again by itself
  assert.equal(s.told(), "look update look");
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
  assert.equal(s.told(), "look update look");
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

test("what counts as a change", () => {
  const d = (...raws) => ({ citations: raws.map((raw) => ({ raw, text: "x" })), other: { temp: 0 } });
  const same = signatureOf(d("a", "b"), []);
  assert.deepEqual(signatureOf({ ...d("a", "b"), citations: [{ raw: "a", text: "by hand" }, { raw: "b" }] }, []), same);
  for (const other of [signatureOf(d("b", "a"), []), signatureOf(d("a"), []), signatureOf(d("a", "b", "b"), []),
    signatureOf(d("a", "b"), [{ text: "[[flor: x]]" }]), signatureOf(d("a"), [{ text: "b" }])]) assert.notDeepEqual(other, same);
  assert.equal(signatureOf({ ...d("a"), other: { temp: 1 } }, []), null);
  assert.deepEqual(signatureOf(d(), []), { cites: "", markers: [] });
});

// The PowerPoint side (powerpoint/deck.js) against a small stand-in for PowerPoint's object model.
// The stand-in applies changes at once instead of at context.sync(), so it checks the logic (where markers go,
// what Refresh writes), not Office.js's loading rules; those need real PowerPoint.
import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";

class Tags {
  constructor() { this.m = new Map(); }
  add(k, v) { this.m.set(k.toUpperCase(), String(v)); }
  delete(k) { this.m.delete(k.toUpperCase()); }
  getItemOrNullObject(k) { const v = this.m.get(k.toUpperCase()); return { isNullObject: v === undefined, value: v, load() {} }; }
  load() {}
  get items() { return [...this.m].map(([key, value]) => ({ key, value })); }
}
class Frame {
  constructor(shape, text) { this.shape = shape; this.text = text; this.links = []; }
  get textRange() { return new Range(this, null, null); }
  getParentShape() { return this.shape; }
}
class Range {
  constructor(frame, start, length) { this.frame = frame; this.start = start; this.length = length; this.font = {}; }
  get text() { return this.start === null ? this.frame.text : this.frame.text.substr(this.start, this.length); }
  set text(v) {
    const f = this.frame;
    writes += 1;
    if (this.start === null) f.text = v;
    else f.text = f.text.slice(0, this.start) + v + f.text.slice(this.start + this.length);
    drawnOnTheOpenSlide(f);
  }
  getSubstring(s, l) { return new Range(this.frame, (this.start || 0) + s, l); }
  setHyperlink(o) { this.frame.links.push({ start: this.start, length: this.length, ...o }); }
  getParentTextFrame() { return this.frame; }
  load() {}
}
let nextId = 1;
let writes = 0;                 // text changes made through the API
let openId = null;              // PowerPoint for the web: the open slide (null: desktop PowerPoint)
const opened = [];              // the slides Refresh opened, in order

// What PowerPoint for the web did on 2026-12-22: a change to a text box of a slide that isn't open replaced the open
// slide's text box with the same ID.
function drawnOnTheOpenSlide(frame) {
  if (openId === null || frame.shape.slide.id === openId) return;
  const open = pres.slides.items.find((s) => s.id === openId);
  const twin = open.shapes.items.find((s) => s.id === frame.shape.id);
  if (twin) twin.textFrame.text = frame.text;
}
class Shape {
  constructor(slide, text, top = 100, left = 50) {
    this.slide = slide; this.id = String(nextId++); this.name = "TextBox " + this.id; this.top = top; this.left = left;
    this.tags = new Tags(); this.textFrame = new Frame(this, text);
  }
  delete() { this.slide.shapes.items.splice(this.slide.shapes.items.indexOf(this), 1); }
  load() {}
}
class Slide {
  load() {}
  constructor(id) { this.id = id; this.tags = new Tags(); const slide = this;
    this.shapes = { items: [], load() {}, addTextBox(text, pos) {
      const s = new Shape(slide, text, pos.top, pos.left); s.box = pos; this.items.push(s); return s; } };
  }
}

let pres, cursor;
function setup(texts) {
  nextId = 1; writes = 0; openId = null; opened.length = 0;
  const slides = texts.map((t, i) => { const s = new Slide(`25${i}#1`); s.shapes.items.push(new Shape(s, t)); return s; });
  pres = {
    tags: new Tags(),
    slides: { items: slides, load() {}, add() { this.items.push(new Slide("new#" + this.items.length)); } },
    getSelectedSlides: () => ({ load() {}, items: pres.slides.items.filter((s) => s.id === openId) }),
    setSelectedSlides([id]) { openId = id; opened.push(id); },
    slideMasters: { getItemAt: () => ({ layouts: { items: [{ id: "L9", name: "Blank" }], load() {} } }) },
    getSelectedTextRange() {   // like real PowerPoint: the word around the cursor, not the cursor
      const t = cursor.shape.textFrame.text;
      let a = cursor.pos; let b = cursor.pos;
      while (a > 0 && /\w/.test(t[a - 1])) a--;
      while (b < t.length && /\w/.test(t[b])) b++;
      return new Range(cursor.shape.textFrame, a, b - a);
    },
  };
  globalThis.PowerPoint = { run: async (fn) => fn({ presentation: pres, sync: async () => {} }) };
  globalThis.Office = {
    AsyncResultStatus: { Succeeded: "ok" }, CoercionType: { Text: "text" },
    context: {
      requirements: { isSetSupported: () => true },
      document: {
        getSelectedDataAsync(_t, cb) { cb({ status: "ok", value: "" }); },
        setSelectedDataAsync(text, _o, cb) {
          const f = cursor.shape.textFrame;
          f.text = f.text.slice(0, cursor.pos) + text + f.text.slice(cursor.pos);
          cursor.pos += text.length;
          cb({ status: "ok" });
        },
      },
    },
  };
}
const box = (i) => pres.slides.items[i].shapes.items[0];
const at = (i, after) => { const s = box(i); cursor = { shape: s, pos: s.textFrame.text.indexOf(after) + after.length }; };
const footers = (i) => pres.slides.items[i].shapes.items.filter((s) => s.tags.getItemOrNullObject("FLOR_FOOTER").value);

const deck = await import("../powerpoint/deck.js");
const ITEMS = { A: { DOI: "10.1/a" }, B: { DOI: "10.1/b" }, C: {} };
const opts = { items: ITEMS, numeric: true,
  footerEntries: (ids) => Object.fromEntries(ids.map((id) => [id, "short " + id])),
  listEntries: (ids) => Object.fromEntries(ids.map((id, k) => [id, `${k + 1}. full ${id}`])) };

// The same presentation in PowerPoint for the web, slide `open` (from 0) in front; text box IDs repeat on every slide.
function onTheWeb(open) {
  globalThis.Office.PlatformType = { OfficeOnline: "OfficeOnline" };
  globalThis.Office.context.platform = "OfficeOnline";
  pres.slides.items.forEach((s) => s.shapes.items.forEach((x, k) => { x.id = String(k + 2); }));
  openId = pres.slides.items[open].id;
}
Object.assign(deck.timing, { settle: 0, wait: 0 });

beforeEach(() => setup(["PFAS sorb onto carbon.", "Gels work too.", "A third slide."]));

test("citations go in at the cursor, with spaces, and Refresh numbers them by first use", async () => {
  at(1, "Gels");
  await deck.insertCitation(["B", "A"]);
  assert.equal(box(1).textFrame.text, "Gels [?] work too.");
  at(0, "carbon");
  await deck.insertCitation(["A"]);
  at(0, "PFAS");
  await deck.insertCitation(["C"]);
  assert.equal(box(0).textFrame.text, "PFAS [?] sorb onto carbon [?].");
  assert.equal(box(0).tags.getItemOrNullObject("FLOR_CITES").value, '[["C"],["A"]]');

  const r = await deck.refresh(opts);
  assert.equal(box(0).textFrame.text, "PFAS [1] sorb onto carbon [2].");
  assert.equal(box(1).textFrame.text, "Gels [2, 3] work too.");
  assert.deepEqual([r.references, r.slides, r.mismatches.length, r.missing], [3, 2, 0, []]);
  assert.deepEqual(footers(0).map((f) => f.textFrame.text), ["[1] short C\n[2] short A"]);
  assert.deepEqual(footers(1).map((f) => f.textFrame.text), ["[2] short A\n[3] short B"]);
  assert.equal(footers(2).length, 0);
  assert.ok(footers(0)[0].box.top > 450, "footer at the bottom of a 16:9 slide");
  const links = box(1).textFrame.links.map((l) => l.address);
  assert.deepEqual(links, ["https://doi.org/10.1/b#florilegium=B,A"]);
});

test("a second Refresh replaces the footers instead of adding more, and follows moved slides", async () => {
  at(0, "PFAS"); await deck.insertCitation(["A"]);
  at(2, "third"); await deck.insertCitation(["B"]);
  await deck.refresh(opts);
  pres.slides.items.reverse();                       // the slide with B now comes first
  await deck.refresh(opts);
  assert.equal(pres.slides.items[0].shapes.items[0].textFrame.text, "A third [1] slide.");
  assert.equal(pres.slides.items[2].shapes.items[0].textFrame.text, "PFAS [2] sorb onto carbon.");
  assert.equal(pres.slides.items[0].shapes.items.filter((s) => s.tags.getItemOrNullObject("FLOR_FOOTER").value).length, 1);
});

test("the References slide lists everything with the deck's numbers", async () => {
  at(0, "carbon"); await deck.insertCitation(["B"]);
  at(1, "Gels"); await deck.insertCitation(["A"]);
  await deck.addReferencesSlide();
  const r = await deck.refresh(opts);
  const last = pres.slides.items[pres.slides.items.length - 1];
  assert.equal(last.tags.getItemOrNullObject("FLOR_REFSLIDE").value, "1");
  assert.equal(last.shapes.items[0].textFrame.text, "References\n[1] full B\n[2] full A");
  assert.equal(r.hasList, true);
  await assert.rejects(deck.addReferencesSlide(), /already has a References slide/);
});

test("a marker deleted by hand is reported, and links can be left off", async () => {
  at(0, "PFAS"); await deck.insertCitation(["A"]);
  at(0, "carbon"); await deck.insertCitation(["B"]);
  box(0).textFrame.text = box(0).textFrame.text.replace("[?]", "");
  const r = await deck.refresh({ ...opts, links: false });
  assert.deepEqual(r.mismatches.map((m) => [m.slide, m.markers, m.stored]), [[1, 1, 2]]);
  assert.equal(box(0).textFrame.links.length, 0);
});

test("deck data round-trips through the presentation's tags", async () => {
  await deck.writeDeckData({ items: ITEMS, style: { id: "apa", xml: "<style/>" }, locale: null });
  const d = await deck.readDeckData();
  assert.deepEqual(d.items, ITEMS);
  assert.equal(d.style.id, "apa");
  assert.equal(d.locale, null);
  assert.deepEqual(await deck.citedIds(), []);
});

test("PowerPoint for the web: citing on one slide leaves the text of the others alone, and comes back to it", async () => {
  onTheWeb(0);
  at(0, "carbon"); await deck.insertCitation(["A"]); await deck.refresh(opts);
  openId = pres.slides.items[2].id;
  at(2, "third"); await deck.insertCitation(["B"]); await deck.refresh(opts);
  assert.equal(box(0).textFrame.text, "PFAS sorb onto carbon [1].");
  assert.equal(box(2).textFrame.text, "A third [2] slide.");
  assert.deepEqual(opened, []);                                  // only the open slide had something new

  pres.slides.items.unshift(pres.slides.items.pop());            // the third slide goes first: both renumber
  openId = box(2).slide.id;                                      // "Gels work too.", which cites nothing
  await deck.refresh(opts);
  assert.equal(box(0).textFrame.text, "A third [1] slide.");
  assert.equal(box(1).textFrame.text, "PFAS sorb onto carbon [2].");
  assert.equal(box(2).textFrame.text, "Gels work too.");
  assert.equal(openId, box(2).slide.id);
  assert.deepEqual(opened, [box(0).slide.id, box(1).slide.id, box(2).slide.id]);
});

test("a Refresh with nothing new writes nothing: no text, no links, the same footers", async () => {
  at(0, "PFAS"); await deck.insertCitation(["A"]);
  at(1, "Gels"); await deck.insertCitation(["B", "A"]);
  await deck.addReferencesSlide();
  await deck.refresh(opts);
  const foot = footers(0)[0];
  const list = pres.slides.items[3].shapes.items[0];
  list.textFrame.text = list.textFrame.text.replaceAll("\n", "\r");      // as PowerPoint gives it back
  const links = box(1).textFrame.links.length;
  writes = 0;
  const r = await deck.refresh(opts);
  assert.equal(writes, 0);
  assert.equal(footers(0)[0], foot);
  assert.equal(box(1).textFrame.links.length, links);
  assert.deepEqual([r.references, r.linked, r.changedMeanwhile], [2, 0, []]);
});

test("links stay on their markers when an earlier number gets longer", async () => {
  at(0, "PFAS"); await deck.insertCitation(["A"]);
  at(0, "carbon"); await deck.insertCitation(["B"]);
  await deck.refresh(opts);
  box(0).textFrame.links.length = 0;
  box(0).tags.add("FLOR_CITES", '[["A","C"],["B"]]');            // the first citation now has two references
  await deck.refresh(opts);
  const text = box(0).textFrame.text;
  assert.equal(text, "PFAS [1, 2] sorb onto carbon [3].");
  assert.deepEqual(box(0).textFrame.links.map((l) => text.substr(l.start, l.length)), ["[1, 2]", "[3]"]);
});

test("a text box that changes while Refresh runs is left alone and reported", async () => {
  onTheWeb(1);
  at(1, "Gels"); await deck.insertCitation(["A"]);
  const open = pres.setSelectedSlides;
  at(0, "PFAS"); openId = pres.slides.items[0].id; await deck.insertCitation(["B"]);
  openId = pres.slides.items[1].id;
  pres.setSelectedSlides = (ids) => { open(ids); if (ids[0] === box(0).slide.id) box(0).textFrame.text = "Rewritten [?]"; };
  const r = await deck.refresh(opts);
  assert.deepEqual(r.changedMeanwhile, [1]);
  assert.equal(box(0).textFrame.text, "Rewritten [?]");
  assert.equal(box(1).textFrame.text, "Gels [2] work too.");
});

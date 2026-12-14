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
    if (this.start === null) { f.text = v; return; }
    f.text = f.text.slice(0, this.start) + v + f.text.slice(this.start + this.length);
  }
  getSubstring(s, l) { return new Range(this.frame, (this.start || 0) + s, l); }
  setHyperlink(o) { this.frame.links.push({ start: this.start, length: this.length, ...o }); }
  getParentTextFrame() { return this.frame; }
  load() {}
}
let nextId = 1;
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
  nextId = 1;
  const slides = texts.map((t, i) => { const s = new Slide(`25${i}#1`); s.shapes.items.push(new Shape(s, t)); return s; });
  pres = {
    tags: new Tags(),
    slides: { items: slides, load() {}, add() { this.items.push(new Slide("new#" + this.items.length)); } },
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

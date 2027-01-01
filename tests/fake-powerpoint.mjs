// A stand-in for PowerPoint, for the tests of powerpoint/deck.js.
//
// It follows Office.js's own rules: reads and writes wait for context.sync(), a property that wasn't loaded can't be
// read, a call that the PowerPoint in question doesn't have fails at sync, and a link or a look (italic, bold...)
// belongs to letters, so it moves with them. It is not PowerPoint: what the real one does with these calls needs the
// checklist in CLAUDE.md.
//
// `doc` is the presentation itself, for the tests to look at and to edit "by hand".

import { lineCount } from "../shared/fit.js";

const LOOK = ["italic", "bold", "subscript", "superscript"];

export class Text {
  constructor(text, newline = "\r") { this.newline = newline; this.chars = []; this.replace(0, 0, text); }
  toString() { return this.chars.map((c) => c.c).join(""); }

  // New letters take the look and the link of the first letter they replace, or of the letter before them.
  replace(start, length, text) {
    const like = (length ? this.chars[start] : this.chars[start - 1]) || {};
    const added = String(text).replace(/\r\n|[\r\n]/g, this.newline).split("").map((c) => ({ ...like, c }));
    this.chars.splice(start, length, ...added);
  }

  // Runs of letters with the same link object: [{start, length, address, text}].
  get links() {
    const out = [];
    this.chars.forEach((c, i) => {
      const last = out[out.length - 1];
      if (!c.link) return;
      if (last && last.link === c.link && last.start + last.length === i) { last.length += 1; last.text += c.c; } else {
        out.push({ link: c.link, start: i, length: 1, address: c.link.address, text: c.c });
      }
    });
    return out;
  }

  look(name, start = 0, length = this.chars.length) {
    const seen = new Set(this.chars.slice(start, start + length).map((c) => (name === "size" ? c.size || 18 : Boolean(c[name]))));
    return seen.size === 1 ? [...seen][0] : name === "size" || seen.size ? null : false;
  }

  // The letters with a look, joined: what is italic, what is bold (line ends left out).
  with(name) {
    const out = [];
    let on = false;
    for (const c of this.chars) {
      if (/[\r\n\v]/.test(c.c)) { on = false; continue; }
      if (c[name] && !on) out.push("");
      on = Boolean(c[name]);
      if (on) out[out.length - 1] += c.c;
    }
    return out;
  }
}

// Every shape of a slide, what is inside groups included.
export const allOf = (slide) => (slide.shapes || []).flatMap(function walk(s) { return [s, ...s.inside.flatMap(walk)]; });

export class Shape {
  constructor(doc, slide, text, { top = 100, left = 50, width = 400, height = 100, type = "TextBox" } = {}) {
    const taken = new Set(allOf(slide).map((s) => s.id));
    while (taken.has(String(doc.nextId))) doc.nextId += 1;
    this.doc = doc; this.slide = slide; this.id = String(doc.nextId++); this.name = "TextBox " + this.id;
    this.top = top; this.left = left; this.width = width; this.height = height; this.type = type; this.tags = new Map(); this.inside = [];
    this.text = text === null ? null : new Text(text, doc.newline);
    this.fit();
  }
  // "Resize shape to fit text", for a document made with `grows`: the box keeps its top and is as high as its lines. For one
  // box: `auto`: another setting than the others have, `dense`: closer lines, or columns.
  fit() {
    if (!this.doc.grows || !this.text || this.auto) return;
    const { chars } = this.text;
    const paragraphs = [[]];
    for (const c of chars) { paragraphs[paragraphs.length - 1].push(c); if (/[\r\n\v]/.test(c.c)) paragraphs.push([]); }
    const high = paragraphs.reduce((sum, p) => {
      const size = Math.max(...(p.length ? p : chars.slice(-1)).map((c) => c.size || 18), chars.length ? 0 : 18);
      return sum + lineCount(p.map((c) => c.c).join("").replace(/[\r\n\v]/, ""), this.width - 14.4, { size, font: this.doc.font }) * size * 1.2;
    }, 7.2);
    this.height = high / (this.dense || 1);
  }
  get string() { return this.text.toString().replace(/\r\n|[\r\v]/g, "\n"); }
  copy(slide) {                                             // as copy and paste, or Duplicate, does
    const s = new Shape(this.doc, slide, this.text ? "" : null, this);
    s.tags = new Map(this.tags);
    if (this.text) s.text.chars = this.text.chars.map((c) => ({ ...c }));
    s.inside = this.inside.map((x) => Object.assign(x.copy({ shapes: [] }), { slide }));
    slide.shapes.push(s);
    return s;
  }
  // Cutting text out, and pasting it after `after` in another text box (or this one).
  cut(what) {
    const at = this.text.toString().indexOf(what);
    return this.text.chars.splice(at, what.length);
  }
  paste(chars, after, { link = true } = {}) {
    const at = this.text.toString().indexOf(after) + after.length;
    this.text.chars.splice(at, 0, ...chars.map((c) => ({ ...c, link: link ? c.link : undefined })));
  }
  // Typing by hand: `old` becomes `text`. `link` false: as "Remove link" or "Keep text only" leaves it.
  edit(old, text, { link = true } = {}) {
    const at = this.text.toString().indexOf(old);
    if (at < 0) throw new Error(`"${old}" isn't in "${this.text}"`);
    this.text.replace(at, old.length, text);
    if (!link) for (let i = at; i < at + text.length; i++) delete this.text.chars[i].link;
    return this;
  }
}

export class Doc {
  // `newline`: how line breaks read back ("\r", "\n", "\v" or "\r\n"; versions of PowerPoint differ).
  // `grows`: text boxes are as high as their text.
  constructor(texts, { version = 10, web = false, newline = "\r", grows = false } = {}) {
    Object.assign(this, { nextId: 2, version, newline, selected: null, web, tags: new Map(), slides: [], open: null, opened: [], syncs: 0,
      writes: [], tagWrites: [], stray: [], fail: null, failAt: 0, onSync: null, noSlides: false, onOpen: null, stuck: false, shortLinks: false, ignoresLook: null,
      grows, made: 0, moved: [], font: "Calibri", selection: null, hangs: false, size: [960, 540], places: [], master: [] });
    texts.forEach((t) => this.addSlide(t));
    this.open = this.slides[0].id;
    this.cursor = { shape: null, pos: 0 };
  }
  // `failAt`: the round trip that fails, counted in `syncs`; `onSync(n)`: called at each of them. `noSlides`: no slide can be added.
  // `selection`: the slides selected in the list on the left, if they are more than the open one. `hangs`: setSelectedSlides never
  // answers. `places`: what the layout of a new slide brings, [{kind, text}]; `master`: the shapes on the slide master.
  addSlide(text) {
    const s = { id: `${256 + this.made}#${1000 + this.made}`, tags: new Map(), shapes: [], master: "M1" };
    this.made += 1;
    this.slides.push(s);
    if (this.web) this.nextId = 2;                           // shape IDs start again on every slide
    if (text !== undefined) s.shapes.push(new Shape(this, s, text));
    return s;
  }
  duplicate(i) {
    const s = { id: `9${i}#${2000 + this.slides.length}`, tags: new Map(this.slides[i].tags), shapes: [] };
    this.slides[i].shapes.forEach((x) => { const id = x.id; x.copy(s).id = id; });
    this.slides.splice(i + 1, 0, s);
    return s;
  }
  at(shape, after) { this.cursor = { shape, pos: shape.text.toString().indexOf(after) + after.length }; }

  // What PowerPoint for the web did on 2026-12-22: a change to a text box of a slide that isn't open was drawn on the
  // open slide's text box with the same ID, and could be saved there. Every such change is kept in `stray`.
  changed(shape, what) {
    this.writes.push(what);
    if (shape.fit) shape.fit();
    if (!this.web || shape.slide.id === this.open) return;
    this.stray.push(`${what} on ${shape.slide.id}`);
    const twin = this.slides.find((s) => s.id === this.open)?.shapes.find((s) => s.id === shape.id);
    if (twin && twin.text) twin.text.chars = shape.text.chars.map((c) => ({ ...c }));
  }

  install(target = globalThis) {
    const doc = this;
    target.PowerPoint = { run: async (fn) => {
      const context = new Context(doc);
      const result = await fn(context);
      await context.sync();                                  // PowerPoint.run ends with one
      return result;
    } };
    const done = (cb, value) => cb({ status: "succeeded", value });
    target.Office = {
      AsyncResultStatus: { Succeeded: "succeeded" }, CoercionType: { Text: "text" }, PlatformType: { OfficeOnline: "OfficeOnline" },
      GoToType: { Index: "index" },
      context: {
        platform: doc.web ? "OfficeOnline" : "Mac",
        requirements: { isSetSupported: (_set, v) => Number(v.split(".")[1]) <= doc.version },
        document: {
          getSelectedDataAsync: (_type, cb) => done(cb, ""),
          goToByIdAsync: (n, _type, cb) => {
            if (doc.stuck) { cb({ status: "failed", error: new Error("not there") }); return; }
            doc.opened.push(doc.slides[n - 1].id); doc.open = doc.slides[n - 1].id; doc.selection = null; done(cb);
          },
          setSelectedDataAsync: (text, _options, cb) => {
            doc.cursor.shape.text.replace(doc.cursor.pos, 0, text);
            doc.cursor.pos += text.length;
            done(cb);
          },
        },
      },
    };
    return this;
  }
}

// ------------------------------------------------------------------ Office.js: queue now, do at sync()
class Context {
  constructor(doc) { this.doc = doc; this.queue = []; this.presentation = new Presentation(this); }
  async sync() {
    const todo = this.queue;
    this.queue = [];
    this.doc.syncs += 1;
    await null;
    if (this.doc.onSync) this.doc.onSync(this.doc.syncs);
    if (this.doc.syncs === this.doc.failAt) throw new Error("GeneralException");
    if (this.waits) await new Promise(() => {});
    for (const f of todo) f();                               // one that fails stops the rest, and the caller hears it
  }
}

// `get` maps each property to how it is read. Loading copies the values at sync; reading anything else throws.
// `exists`: for the "OrNullObject" calls, whether there is anything; isNullObject is known after a load and a sync.
class Proxy_ {
  constructor(context, get = {}, exists = null) {
    this.context = context;
    this.loaded = {};
    this.exists = exists;
    for (const name of Object.keys(get)) {
      Object.defineProperty(this, name, { configurable: true, enumerable: true, get: () => {
        if (!(name in this.loaded)) throw new Error(`The property '${name}' is not available. Load it and sync first.`);
        return this.loaded[name];
      }, set: (v) => this.context.queue.push(() => this.write(name, v)) });
    }
    this.readers = get;
  }
  write(name) { throw new Error(`'${name}' is read-only`); }
  load(names) {
    const list = names.split(",").map((n) => n.trim());
    for (const n of list) if (!(n in this.readers)) throw new Error(`No property '${n}' to load`);
    this.context.queue.push(() => {
      this.there = this.exists ? this.exists() : true;
      if (this.there) for (const n of list) this.loaded[n] = this.readers[n]();
    });
  }
  get isNullObject() {
    if (this.there === undefined) throw new Error("isNullObject isn't known before a load and a sync");
    return !this.there;
  }
}
const need = (doc, version, what) => {
  if (doc.version < version) throw new Error(`ApiNotFound: ${what} needs PowerPointApi 1.${version}`);
};

// A list: load("items/id,items/name") fills `items` with proxies that have those properties loaded.
class List {
  constructor(context, read) { this.context = context; this.read = read; }
  load(names) {
    const list = names.split(",").map((n) => n.trim().replace(/^items\/?/, "")).filter(Boolean);
    this.context.queue.push(() => {
      this.loadedItems = this.read();
      for (const it of this.loadedItems) for (const n of list.length ? list : Object.keys(it.readers)) {   // "items": all
        if (!(n in it.readers)) throw new Error(`No property '${n}' to load`);
        it.loaded[n] = it.readers[n]();
      }
    });
  }
  get items() {
    if (!this.loadedItems) throw new Error("The property 'items' is not available. Load it and sync first.");
    return this.loadedItems;
  }
}

class Tags extends List {
  constructor(context, map) {
    super(context, () => [...map()].map(([key, value]) => new Proxy_(context, { key: () => key, value: () => value })));
    this.map = map;
  }
  add(key, value) { this.change(key, () => this.map().set(key.toUpperCase(), String(value))); }
  delete(key) { this.change(key, () => this.map().delete(key.toUpperCase())); }
  change(key, how) { this.context.queue.push(() => { how(); this.context.doc.tagWrites.push(key); }); }
  getItemOrNullObject(key) {
    const k = key.toUpperCase();
    return new Proxy_(this.context, { value: () => this.map().get(k) }, () => this.map().has(k));
  }
}

class Range extends Proxy_ {
  // `where()` gives {shape, start, length} when the queue runs, so a range is read in the text as it is then.
  constructor(context, where) {
    const text = () => { const w = where(); return w.shape.text.toString().substr(w.start, w.length); };
    super(context, { text, start: () => where().start, length: () => where().length });
    this.where = where;
  }
  write(name, value) {
    if (name !== "text") throw new Error(`'${name}' isn't written here`);
    const w = this.where();
    w.shape.text.replace(w.start, w.length, value);
    this.context.doc.changed(w.shape, "text");
  }
  getSubstring(start, length) {
    return new Range(this.context, () => { const w = this.where();
      // Whether PowerPoint takes an empty range at the very end isn't known, so here it doesn't.
      if (start < 0 || start + length > w.length || (start === w.length && !length)) throw new Error(`InvalidArgument: ${start}+${length} in ${w.length} letters`);
      return { shape: w.shape, start: w.start + start, length }; });
  }
  setSelected() {
    this.context.queue.push(() => { const w = this.where(); this.context.doc.selected = { ...w, open: this.context.doc.open }; });
  }
  getParentTextFrame() { return new Frame(this.context, () => this.where().shape); }
  get font() {
    if (this.fontProxy) return this.fontProxy;
    const { context, where } = this;
    const { doc } = context;
    const read = (n) => () => { if (n.endsWith("script")) need(doc, 8, n); const w = where(); return w.shape.text.look(n, w.start, w.length); };
    const f = new Proxy_(context, { ...Object.fromEntries(LOOK.map((n) => [n, read(n)])), size: read("size"),
      color: () => { const w = where(); const all = new Set(w.shape.text.chars.slice(w.start, w.start + w.length).map((c) => c.color || "#000000")); return all.size > 1 ? "" : [...all][0]; },
      name: () => doc.font });
    f.write = (name, value) => {
      if (name.endsWith("script")) need(doc, 8, name);
      const w = where();
      if (name === "color") { w.shape.text.chars.slice(w.start, w.start + w.length).forEach((c) => { c.color = value; }); return; }
      if (doc.ignoresLook === name) { doc.changed(w.shape, name); return; }
      w.shape.text.chars.slice(w.start, w.start + w.length).forEach((c) => {
        c[name] = value;
        if (value && name === "subscript") c.superscript = false;
        if (value && name === "superscript") c.subscript = false;
      });
      doc.changed(w.shape, name);
    };
    this.fontProxy = f;
    return f;
  }
  get hyperlinks() {
    const { context, where } = this;
    const mine = () => { need(context.doc, 10, "hyperlinks"); if (context.doc.fail === "links") throw new Error("GeneralException");
      const w = where();
      return w.shape.text.links.filter((l) => l.start < w.start + w.length && l.start + l.length > w.start); };
    return new List(context, () => mine().map((_l, at) => {
      const now = () => mine()[at];
      const link = new Proxy_(context, { address: () => (context.doc.shortLinks ? now().address.split("#")[0] : now().address) });
      link.delete = () => context.queue.push(() => { const l = now(); const s = where().shape;
        s.text.chars.slice(l.start, l.start + l.length).forEach((c) => { delete c.link; }); context.doc.changed(s, "link"); });
      link.getLinkedTextRangeOrNullObject = () => new Range(context, () => {
        const l = now();
        return { shape: where().shape, start: l.start, length: l.length };
      });
      return link;
    }));
  }
  setHyperlink({ address }) {
    this.context.queue.push(() => { need(this.context.doc, 10, "setHyperlink");
      const w = this.where();
      const link = { address };
      w.shape.text.chars.slice(w.start, w.start + w.length).forEach((c) => { c.link = link; });
      this.context.doc.changed(w.shape, "link"); });
  }
}

class Frame extends Proxy_ {
  constructor(context, shape, exists = null) {
    super(context, { hasText: () => Boolean(shape().text.toString()),
      autoSizeSetting: () => shape().auto || (context.doc.grows ? "AutoSizeShapeToFitText" : "AutoSizeNone") }, exists);
    this.shape = shape;
    this.textRange = new Range(context, () => {
      const s = shape();
      if (!s || !s.text) throw new Error("InvalidArgument: no text there");
      return { shape: s, start: 0, length: s.text.chars.length };
    });
  }
  getParentShape() { return new ShapeProxy(this.context, this.shape); }
}

class ShapeProxy extends Proxy_ {
  constructor(context, shape) {
    super(context, Object.fromEntries(["id", "name", "type", "top", "left", "width", "height"].map((n) => [n, () => shape()[n]])));
    this.shape = shape;
    this.placeholderFormat = new Proxy_(context, { type: () => { need(context.doc, 8, "placeholderFormat"); return shape().kind; } });
    this.tags = new Tags(context, () => shape().tags);
    this.textFrame = new Frame(context, shape);
  }
  write(name, value) {
    if (name === "height" && value < 0) throw new Error("InvalidArgument: a height below 0");         // as Microsoft's page on Shape says
    this.shape()[name] = value;
    if (name !== "name") this.context.doc.changed(this.shape(), "place");
  }
  getTextFrameOrNullObject() {
    return new Frame(this.context, this.shape, () => {
      need(this.context.doc, 10, "getTextFrameOrNullObject");
      return Boolean(this.shape().text);
    });
  }
  get group() {
    return { shapes: new List(this.context, () => { need(this.context.doc, 8, "group");
      return this.shape().inside.map((s) => new ShapeProxy(this.context, () => s)); }) };
  }
  delete() {
    this.context.queue.push(() => { const s = this.shape();
      const list = [s.slide.shapes, ...allOf(s.slide).map((x) => x.inside)].find((l) => l.includes(s));
      list.splice(list.indexOf(s), 1);
      this.context.doc.changed({ slide: s.slide, id: null, text: s.text }, "delete"); });
  }
}

class SlideProxy extends Proxy_ {
  constructor(context, slide) {
    super(context, { id: () => slide().id });
    this.slide = slide;
    this.slideMaster = Object.assign(new Proxy_(context, { id: () => slide().master }), layoutsOf(context, () => slide().master));
    this.tags = new Tags(context, () => slide().tags);
    this.shapes = new List(context, () => slide().shapes.map((s) => new ShapeProxy(context, () => s)));
    this.shapes.getItem = (id) => new ShapeProxy(context, () => {
      const found = slide().shapes.find((s) => s.id === id);
      if (!found) throw new Error(`ItemNotFound: ${id}`);
      return found;
    });
    this.moveTo = (index) => context.queue.push(() => {
      need(context.doc, 8, "moveTo");
      const { slides } = context.doc;
      if (!(index >= 0 && index < slides.length)) throw new Error(`InvalidArgument: moveTo(${index}) of ${slides.length} slides`);
      const [s] = slides.splice(slides.indexOf(slide()), 1);
      slides.splice(index, 0, s);
      context.doc.moved.push([s.id, index]);
    });
    this.delete = () => context.queue.push(() => {
      const { doc } = context;
      const at = doc.slides.indexOf(slide());
      const [s] = doc.slides.splice(at, 1);
      doc.writes.push("delete slide");
      if (doc.open === s.id) doc.open = (doc.slides[at] || doc.slides[at - 1]).id;
    });
    this.shapes.addTextBox = (text, box) => {
      let made;
      context.queue.push(() => { made = new Shape(context.doc, slide(), text, box); made.box = box; slide().shapes.push(made);
        context.doc.changed(made, "text"); });
      return new ShapeProxy(context, () => made);
    };
  }
}

const layoutsOf = (context, master) => ({ layouts: new List(context, () => [new Proxy_(context, { id: () => `L9 of ${master()}`, name: () => "Blank" })]) });

class Presentation {
  constructor(context) {
    const { doc } = context;
    this.context = context;
    this.tags = new Tags(context, () => doc.tags);
    this.slides = new List(context, () => doc.slides.map((s) => new SlideProxy(context, () => s)));
    this.slides.getItem = (id) => new SlideProxy(context, () => doc.slides.find((s) => s.id === id));
    // As Office's documentation has it: without a slideMasterId the last slide's master is used, and the layout must be one of its own.
    this.slides.add = ({ layoutId, slideMasterId } = {}) => context.queue.push(() => {
      if (doc.noSlides) throw new Error("GeneralException");
      const master = slideMasterId || (doc.slides[doc.slides.length - 1] || { master: "M1" }).master;
      if (layoutId && layoutId !== `L9 of ${master}`) throw new Error(`InvalidArgument: layout ${layoutId} isn't one of master ${master}`);
      const slide = doc.addSlide();
      slide.master = master;
      doc.places.forEach(({ kind, text = "" }) => {
        const place = new Shape(doc, slide, text, { type: "Placeholder", top: 20 });
        slide.shapes.push(Object.assign(place, { kind }));
      });
    });
    this.pageSetup = new Proxy_(context, { slideWidth: () => { need(doc, 10, "pageSetup"); return doc.size[0]; }, slideHeight: () => doc.size[1] });
    const masterShapes = () => new List(context, () => doc.master.map((s) => new ShapeProxy(context, () => s)));
    this.slideMasters = { getItemAt: () => Object.assign(new Proxy_(context, { id: () => "M1" }), layoutsOf(context, () => "M1"), { shapes: masterShapes() }) };
  }
  getSelectedSlides() {
    const { doc } = this.context;
    // With several selected the open one comes last on the web (office-js #3618), and first elsewhere.
    const open = (s) => (s.id === doc.open ? 1 : 0);
    return new List(this.context, () => doc.slides.filter((s) => open(s) || (doc.selection || []).includes(s.id))
      .sort((a, b) => (doc.web ? open(a) - open(b) : open(b) - open(a))).map((s) => new SlideProxy(this.context, () => s)));
  }
  setSelectedSlides([id]) {
    const { doc } = this.context;
    if (doc.hangs) this.context.waits = true;
    this.context.queue.push(() => { doc.opened.push(id); doc.selection = null; if (doc.stuck) return; doc.open = id; if (doc.onOpen) doc.onOpen(id); });
  }
  getSelectedTextRange() {                                   // as in PowerPoint: the word around the cursor
    const { doc } = this.context;
    return new Range(this.context, () => {
      const { shape, pos } = doc.cursor;
      if (!shape) throw new Error("GeneralException: nothing is selected");
      const t = shape.text.toString();
      let [a, b] = [pos, pos];
      while (a > 0 && /\w/.test(t[a - 1])) a--;
      while (b < t.length && /\w/.test(t[b])) b++;
      return { shape, start: a, length: b - a };
    });
  }
}

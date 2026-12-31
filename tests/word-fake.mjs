// A small stand-in for Word's object model, for the tests of word/document.js.
//
// It keeps Office.js's loading rules: nothing happens before context.sync(), and reading a property that wasn't loaded
// throws. A document is a list of nodes per story (the text, each footnote): characters with their format, paragraph marks
// with their style, field marks (begin, separate, end), and note numbers. Whether real Word does the same is for word/CHECK.md.

const FONT_ITSELF = { name: "Times New Roman", size: 12 };
const FORMATS = ["italic", "bold", "superscript", "subscript", "smallCaps", "underline"];
const RAISED = ["superscript", "subscript"];           // one thing in Word's file: whichever of them is set, the other one is off then

export class FakeWord {
  constructor({ platform = "Mac", wordApi = 1.9, desktop = 1.4 } = {}) {
    this.platform = platform;
    this.can = { WordApi: wordApi, WordApiDesktop: platform === "OfficeOnline" ? 0 : desktop };
    this.body = new Story(this, "MainDoc");
    this.notes = { Footnote: [], Endnote: [] };
    this.properties = new Map();
    this.xmlParts = [];
    this.tracking = "Off";
    this.styles = { Bibliography: {} };
    this.selection = null;
    this.saves = [];                                   // [what `save` was given, the text then]
    this.url = "";                                     // where the file is; a new document has none. Office's `document.url` is what it
                                                       // was at `install`, as in Office.js; `getFilePropertiesAsync` tells how it is now
    this.log = { writes: 0, tracked: 0, syncs: 0, modes: [], stretched: 0, asked: 0 };
    this.beforeSync = null;                            // hook: the person types while the add-in works
    this.changeText = (t) => t;                        // hook: Word alters what is written
    this.refuseIntersect = false;                      // hook: Word doesn't tell what two ranges have in common
    this.keepsParagraphs = false;                      // hook: a paragraph that is deleted stays (true, or so many of them), or its mark does ("empty")
    this.endsOutside = false;                          // hook: text added at the end of a field lands behind the field
    this.hidesEdges = true;                            // Word for Mac 16.121: a cursor at the edge of a field counts as beside it
    this.refuseFont = false;                           // hook: Word doesn't tell the formats of a range
    this.refuseStyle = false;                          // hook: Word doesn't take a paragraph's style
    this.refuseLayout = false;                         // hook: Word doesn't take a style's indents and spacing
    this.refuseOutline = false;                        // hook: Word doesn't tell which paragraphs are headings
    this.refuseSearch = false;                         // hook: Word doesn't search
    this.refuseXml = false;                            // hook: Word doesn't give a range as XML
    this.badXml = null;                                // hook: what goes wrong when it takes one back ("line", "lost", "text", "look", "error", "accepted": the tracked changes), or what it gives ("unstyled")
    this.pieces = 0;                                   // how often it did
    this.refuseUnlink = null;                          // hook: a field stays one ("quietly", or an error's message)
    this.equation = "\u222b";                          // stands for an equation (Word for Mac 16.121): what is typed right behind it
                                                       // is in it too, and no field goes there
    this.noFieldBehind = "";                           // hook: no field goes behind these words
    this.refuseStretch = false;                        // hook: Word doesn't make one range of two that ends in a field
    this.listeners = [];                               // who wants to know about changed paragraphs
    this.balloons = false;                             // hook: a range's text is without the letters that Track Changes has deleted
    this.hung = "";                                    // why Word never answers again
    this.tellsCodes = false;                           // hook: a range's text has the codes of the fields in it, and a paragraph's too
    this.local = {};                                   // hook: Word's names of its own styles in the person's language, {Bibliography: "Literaturverzeichnis"}. Its XML has the English ones
    this.past = null;                                  // [] to be able to undo: the document before each change
    this.next = [];                                    // and what was undone, for redo
    this.keepsMark = true;                             // as seen in Word for Mac 16.121 (Dec 2026): a paragraph mark at the
  }                                                    // end of a range stays when its text is replaced or added to

  // Nothing the add-in can catch: every later round trip waits for good.
  hang(why) { this.hung = why; throw new Error(`Word hangs for good: ${why}`); }

  // Where a range ends for writing: in front of the paragraph mark it ends with, if Word leaves that alone.
  writeEnd(story, i, j) {
    let k = j;
    while (k > i && story.nodes[k - 1].t === "a") k -= 1;
    const last = story.nodes[k - 1];
    return this.keepsMark && k > i && last.t === "ch" && last.c === "\r" ? k - 1 : j;
  }

  install() {
    const fake = this;
    globalThis.Word = { run: async (...args) => {      // with a context in front, that one is used (to stop listening)
      const work = args.pop();
      const c = args[0] || new Context(fake);
      const r = await work(c);
      await c.sync();
      return r;
    } };
    globalThis.Office = {
      PlatformType: { PC: "PC", Mac: "Mac", OfficeOnline: "OfficeOnline", iOS: "iOS" },
      EventType: { DocumentSelectionChanged: "moved" },
      context: { platform: this.platform, requirements: { isSetSupported: (set, v) => Number(v) <= (this.can[set] || 0) }, document: {
        url: this.url,
        getFilePropertiesAsync: (done) => done(this.refuseFile ? { status: "failed", error: { code: 5001 } } : { status: "succeeded", value: { url: this.url } }),
        addHandlerAsync: (type, f) => this.listeners.push(f),
        removeHandlerAsync: (type, { handler }) => { this.listeners = this.listeners.filter((f) => f !== handler); },
      } },
    };
    return this;
  }

  // A paragraph from strings, citations {code, text} or {code, runs: [{text, i, ...}]}, and notes {note: [parts]}.
  paragraph(parts, style = "Normal") { this.body.add([].concat(parts), style); return this; }
  // Word tells who listens that something changed, in the paragraphs with these words.
  touch(...words) {
    const uniqueLocalIds = words.map((w) => this.idOf(this.body.markAt(this.body.find(w))));
    return Promise.all(this.listeners.map((f) => f({ uniqueLocalIds })));
  }
  idOf(mark) {                                         // Word's own name for a paragraph
    if (!this.names.has(mark)) this.names.set(mark, `P${this.names.size}`);
    return this.names.get(mark);
  }
  names = new Map();
  onSelect = () => {};                                 // something was selected, or the window brought to the front
  onActivate = () => {};
  get stories() { return [this.body, ...this.notes.Footnote.concat(this.notes.Endnote).map((n) => n.story)]; }
  // Every write is a step of its own for Undo, as in Word: Office.js can't join them.
  keep() { if (this.past) { this.past.push(this.asItIs()); this.next = []; } }
  asItIs() { return this.stories.map((story) => ({ story, nodes: story.nodes.map((n) => [n, { ...n }, n.f && n.f.code]) })); }
  undo(times = 1, [from, to] = [this.past, this.next]) {
    for (let i = 0; i < times; i += 1) {
      to.push(this.asItIs());
      for (const { story, nodes } of from.pop()) {
        story.nodes = nodes.map(([n]) => n);
        nodes.forEach(([n, was, code]) => { Object.assign(n, was); if (n.f) n.f.code = code; });
      }
    }
  }
  redo(times = 1) { this.undo(Math.min(times, this.next.length), [this.next, this.past]); }
  get fields() { return [...this.body.fields(), ...this.notes.Footnote.concat(this.notes.Endnote).flatMap((n) => n.story.fields())]; }
  text(story = this.body) { return story.text(0, story.nodes.length); }
  // Puts the cursor behind `after`, or selects `selected`.
  cursor(after, story = this.body) { const i = story.find(after) + 1; this.selection = story.range(i, i); }
  // Puts the cursor inside a field's text: after its first character, or at its very `edge` ("end": the one behind it).
  cursorIn(f, edge = false) {
    const { nodes } = f.story;
    const start = nodes.findIndex((n) => n.t === "sep" && n.f === f);
    const i = edge === "end" ? nodes.findIndex((n) => n.t === "end" && n.f === f)
      : edge ? start + 1 : nodes.findIndex((n, k) => k > start && n.t === "ch") + 1;
    this.selection = f.story.range(i, i);
  }
  // Puts the cursor just before or behind a field, outside it.
  cursorBeside(f, behind = true) {
    const i = f.story.nodes.findIndex((n) => n.t === (behind ? "end" : "begin") && n.f === f) + (behind ? 1 : 0);
    this.selection = f.story.range(i, i);
  }
}

const unknown = () => Object.assign(new Error("ItemNotFound"), { code: "ItemNotFound" });

class Story {
  constructor(word, type) { this.word = word; this.type = type; this.nodes = []; }

  add(parts, style) {
    for (const p of parts) {
      if (typeof p === "string") this.nodes.push(...chars(p, {}, style));
      else if (p.code !== undefined) {
        const f = { code: p.code, story: this };
        const runs = p.runs || [{ text: p.text }];
        this.nodes.push({ t: "begin", f }, { t: "sep", f }, ...runs.flatMap((r) => chars(r.text, fromFlags(r), style)), { t: "end", f });
      } else if (p.note) {
        const kind = p.kind || "Footnote";
        const note = { kind, story: new Story(this.word, kind) };
        note.story.add([].concat(p.note), "Footnote Text");
        this.word.notes[kind].push(note);
        this.nodes.push({ t: "note", note });
      }
    }
    this.nodes.push({ t: "ch", c: "\r", style });
  }

  fields(i = 0, j = this.nodes.length) { return this.nodes.slice(i, j).filter((n) => n.t === "begin").map((n) => n.f); }
  text(i, j) { return this.nodes.slice(i, j).filter((n) => n.t === "ch").map((n) => n.c).join(""); }
  // The index of the last character of `text`.
  find(text) {
    const at = this.nodes.map((n, i) => ({ n, i })).filter((x) => x.n.t === "ch");
    const k = at.map((x) => x.n.c).join("").indexOf(text);
    if (k < 0) throw new Error(`not in the text: ${text}`);
    return at[k + text.length - 1].i;
  }

  inEquation(i) {
    const before = this.nodes.slice(0, i).filter((n) => n.t !== "a").pop();
    return Boolean(before && (before.math || before.c === this.word.equation));
  }

  // A range is a pair of anchors in the node list, so it moves with the text around it.
  range(i, j) {
    const r = { story: this, a: { t: "a" }, b: { t: "a" } };
    this.nodes.splice(j, 0, r.b);
    this.nodes.splice(i, 0, r.a);
    return r;
  }
  // An Undo may take away what a range stands in: then Word doesn't know the range anymore.
  at(anchor) {
    const i = this.nodes.indexOf(anchor);
    if (i < 0) throw unknown();
    return i;
  }
  place(anchor) { let n = 0; for (const x of this.nodes) { if (x === anchor) return n; if (x.t !== "a") n += 1; } return -1; }
  // An Addin field Word made itself has no place for text: what is written to its result lands behind it.
  result(f) {
    if (!this.nodes.some((n) => n.f === f)) throw unknown();              // an Undo has taken it away
    if (!this.nodes.some((n) => n.t === "sep" && n.f === f)) {
      const i = this.nodes.findIndex((n) => n.t === "end" && n.f === f) + 1;
      return this.range(i, i);
    }
    return this.range(this.nodes.findIndex((n) => n.t === "sep" && n.f === f) + 1, this.nodes.findIndex((n) => n.t === "end" && n.f === f));
  }
  markAt(i) { return this.nodes.slice(i).find((n) => n.t === "ch" && n.c === "\r") || { style: "Normal" }; }
  marks(r) {                                           // the paragraph marks of the paragraphs a range touches
    const out = [];
    const b = this.at(r.b);
    this.nodes.forEach((n, i) => {
      if (n.t !== "ch" || n.c !== "\r" || i < this.at(r.a)) return;
      if (i < b || !out.some((m) => this.at(m) >= b)) out.push(n);
    });
    return out;
  }
}

// `own`: the indents and spacing a paragraph has itself, beside those of its style. A new paragraph takes both from the one it is in.
const chars = (text, fmt, style, own = {}) => [...text].map((c) => (c === "\n" || c === "\r" ? { t: "ch", c: "\r", style, own: { ...own }, fmt } : { t: "ch", c, fmt: { ...fmt } }));
const fromFlags = (r) => ({ ...(r.i ? { italic: true } : {}), ...(r.b ? { bold: true } : {}), ...(r.sup ? { superscript: true } : {}),
  ...(r.sub ? { subscript: true } : {}), ...(r.u ? { underline: "Single" } : {}) });

class Context {
  constructor(word) { this.word = word; this.queue = []; this.document = new DocumentP(this); }
  async sync() {
    const { word } = this;
    if (word.hung) word.hang(word.hung);
    word.log.syncs += 1;
    if (word.beforeSync) word.beforeSync(word.log.syncs);
    const queue = this.queue;
    this.queue = [];
    for (const job of queue) job();
  }
  change(job) { this.queue.push(() => { this.word.keep(); this.word.log.writes += 1; if (this.word.tracking !== "Off") this.word.log.tracked += 1; job(); }); }
}

// A proxy object: `find()` gives the real thing when the queue runs; loaded values are kept in `values`.
// `isGone`: Word doesn't know the object anymore (see List); what was loaded from it can still be read.
class P {
  constructor(context, find) { this.context = context; this.findIt = find; this.values = {}; this.isGone = false; }
  get real() {
    if (this.isGone) {
      throw Object.assign(new Error("GeneralException"), { code: "GeneralException", debugInfo: { errorLocation: "Document._GetObjectByReferenceId" } });
    }
    return this.findIt();
  }
  load(what) {
    this.context.queue.push(() => {
      for (const name of String(what).split(",").map((s) => s.trim())) this.fill(name);
    });
  }
  fill(name) { this.values[name] = this.read(name); }
  loaded(name) {
    if (!(name in this.values)) throw new Error(`PropertyNotLoaded: ${this.constructor.name}.${name}`);
    return this.values[name];
  }
}
class List extends P {
  constructor(context, find, make) { super(context, find); this.make = make; }
  get items() { return this.loaded("items"); }
  // New objects every time, as in Office.js. Word forgets those from the time before (Word for Mac 16.121), and may keep all the others for
  // good then (inTurns in document.js): nothing may load a collection twice in one Word.run.
  load(what) {
    this.context.queue.push(() => {
      if (this.values.items) this.context.word.hang(`a collection of ${this.values.items.length} was loaded twice in one Word.run`);
      this.values.items = this.real.map((x) => this.make(this.context, () => x));
      for (const name of String(what).split(",").map((s) => s.trim().split("/")[1]).filter(Boolean)) {
        this.values.items.forEach((p) => p.fill(name));
      }
    });
  }
  getFirst() { return this.make(this.context, () => this.real[0]); }
  getLast() { return this.make(this.context, () => this.real[this.real.length - 1]); }
  getFirstOrNullObject() {                             // Word says whether there is one once something of it was loaded
    const p = this.make(this.context, () => this.real[0]);
    p.load = (what) => this.context.queue.push(() => {
      p.isNullObject = !this.real.length;
      if (!p.isNullObject) String(what).split(",").forEach((name) => p.fill(name.trim()));
    });
    return p;
  }
}

class DocumentP extends P {
  constructor(context) { super(context, () => context.word); this.body = new BodyP(context, () => context.word.body); }
  read(name) { return name === "changeTrackingMode" ? this.real.tracking : name === "saved" ? this.real.isSaved : undefined; }
  get saved() { return this.loaded("saved"); }
  get changeTrackingMode() { return this.loaded("changeTrackingMode"); }
  set changeTrackingMode(v) { this.context.queue.push(() => { this.real.tracking = v; this.real.log.modes.push(v); }); }
  activeWindow = { activate: () => this.context.queue.push(() => this.context.word.onActivate()), setFocus: () => {} };
  // `cancelsSave`: the person clicks Cancel where Word asks for a name. `savesLate`: that window is still open when Word answers, "error": and the answer is
  // one, as in Word for Mac. `onSave`: called at that moment. Asked to ask, Word saves nothing if there is a file already (one way to read what Microsoft says of it), and without being asked to it takes a name of its own.
  save(behavior) {
    this.context.queue.push(() => {
      const word = this.real;
      if (word.refuseSave) throw word.refuseSave;
      if (word.onSave) word.onSave(behavior);
      const asks = behavior === "Prompt";
      if (asks && word.savesLate === "error" && !word.url) throw Object.assign(new Error("GeneralException"), { code: "GeneralException", debugInfo: { errorLocation: "Document.save" } });
      word.isSaved = asks ? !word.cancelsSave && !word.savesLate && !word.url : !word.isReadOnly;
      if (!word.isSaved) return;
      word.saves.push([behavior, word.body.text()]);
      word.url = word.url || (asks ? "/Papers/Carbon.docx" : "/Documents/Document1.docx");
    });
  }
  undo(times) { this.context.queue.push(() => { if (!this.real.past) throw new Error("the test keeps no steps: word.past = []"); this.real.undo(times); }); }
  redo(times) { this.context.queue.push(() => { this.real.redo(times); }); }
  getSelection() { return new RangeP(this.context, () => this.context.word.selection); }
  getParagraphByUniqueLocalId(id) {
    return new ParagraphP(this.context, () => {
      for (const story of this.context.word.stories) {
        const mark = story.nodes.find((n) => n.c === "\r" && this.context.word.idOf(n) === id);
        if (mark) return { story, mark };
      }
      throw Object.assign(new Error("ItemNotFound"), { code: "ItemNotFound" });
    });
  }
  get changes() {
    const { context } = this;
    return { add: (f) => {
      context.queue.push(() => context.word.listeners.push(f));
      return { context, remove: () => context.queue.push(() => {
        if (!context.word.listeners.includes(f)) throw new Error("ItemNotFound");
        context.word.listeners = context.word.listeners.filter((x) => x !== f);
      }) };
    } };
  }
  get onParagraphChanged() { return this.changes; }
  get onParagraphAdded() { return { add: () => ({ context: this.context, remove() {} }) }; }
  get onParagraphDeleted() { return this.onParagraphAdded; }
  getStyles() {
    return { getByNameOrNullObject: (given) => {
      const name = named(this.context.word, given);
      const p = new P(this.context, () => this.context.word.styles[name]);
      p.read = () => name;
      p.fill = () => { p.isNullObject = !p.real; if (p.real) { p.type = p.real.type || "Paragraph"; p.nameLocal = this.context.word.local[name] || name; } };
      const format = new P(this.context, () => this.context.word.styles[name] || {});
      format.read = (k) => ({ ...LAYOUT, ...format.real })[k];
      p.paragraphFormat = new Proxy(format, { get: (_t, k) => (k in LAYOUT ? format.loaded(k) : typeof format[k] === "function" ? format[k].bind(format) : format[k]), set: (_t, k, v) => {
        this.context.queue.push(() => {
          if (this.context.word.refuseLayout) {
            throw Object.assign(new Error("InvalidArgument"), { code: "InvalidArgument", debugInfo: { errorLocation: "Style.paragraphFormat" } });
          }
          p.real[k] = v;
        });
        return true;
      } });
      return p;
    } };
  }
  get properties() {
    const { context } = this;
    const { word } = context;
    const custom = new List(context, () => [...word.properties.keys()], (c, find) => {
      const p = new P(c, find);
      p.read = (name) => (name === "key" ? p.real : word.properties.get(p.real));
      Object.defineProperties(p, { key: { get: () => p.loaded("key") }, value: { get: () => p.loaded("value") } });
      p.delete = () => { const key = p.values.key; c.queue.push(() => word.properties.delete(key)); };
      return p;
    });
    custom.add = (key, value) => context.queue.push(() => word.properties.set(key, value));
    return { customProperties: custom };
  }
  get customXmlParts() {
    const { context } = this;
    const { word } = context;
    return {
      add: (xml) => context.queue.push(() => word.xmlParts.push({ xml })),
      getByNamespace: (ns) => new List(context, () => word.xmlParts.filter((x) => x.xml.includes(`xmlns="${ns}"`)), (c, find) => {
        const p = new P(c, find);
        p.read = () => "id";
        p.getXml = () => later(c, () => p.real.xml);
        p.setXml = (xml) => c.queue.push(() => { p.real.xml = xml; });
        p.delete = () => c.queue.push(() => word.xmlParts.splice(word.xmlParts.indexOf(p.real), 1));
        return p;
      }),
    };
  }
}

function later(context, find) {
  const out = {};
  let ready = false;
  let v;
  context.queue.push(() => { v = find(); ready = true; });
  Object.defineProperty(out, "value", { get() { if (!ready) throw new Error("ValueNotLoaded"); return v; } });
  return out;
}

class BodyP extends P {
  constructor(context, find) {
    super(context, find);
    this.fields = new List(context, () => this.real.fields(), (c, f) => new FieldP(c, f));
    this.footnotes = new List(context, () => context.word.notes.Footnote, (c, f) => new NoteP(c, f));
    this.endnotes = new List(context, () => context.word.notes.Endnote, (c, f) => new NoteP(c, f));
  }
  get paragraphs() { return this.ps || (this.ps = new List(this.context, () => this.real.nodes.filter((n) => n.t === "ch" && n.c === "\r").map((mark) => ({ mark, story: this.real })), (c, f) => new ParagraphP(c, f))); }
  getRange(where) {                                    // as good as the body itself, with collections of its own
    if (where !== "Whole") throw new Error("InvalidArgument");
    return new BodyP(this.context, () => this.real);
  }
  get type() { return this.loaded("type"); }
  get text() { return this.loaded("text"); }
  read(name) { return name === "text" ? this.context.word.text(this.real) : this.real[name]; }
  search(pattern, options) { return searchIn(this.context, () => ({ story: this.real, i: 0, j: this.real.nodes.length }), pattern, options); }
}
// Word's search for plain text. It doesn't mind capitals, and doesn't find what is in an equation (Word for Mac 16.121). With wildcards Word
// for Mac may never come back when letters were deleted with Track Changes, so nothing may ask for that.
function searchIn(context, where, pattern, { matchWildcards = false } = {}) {
  if (matchWildcards) context.word.hang("a search with wildcards");
  if (!pattern || pattern.includes("^")) throw new Error("InvalidArgument");
  const wanted = new RegExp(pattern.replace(/[^\w\s]/g, "\\$&"), "gi");
  return new List(context, () => {
    if (context.word.refuseSearch) throw new Error("InvalidArgument");
    const { story, i, j } = where();
    const at = story.nodes.slice(i, j).filter((n) => n.t === "ch" && !n.math);
    return [...at.map((n) => n.c).join("").matchAll(wanted)].map((m) => {
      const [first, last] = [at[m.index], at[m.index + m[0].length - 1]];
      const r = story.range(story.at(first), story.at(last) + 1);
      return r;
    });
  }, (c, f) => new RangeP(c, f));
}
class NoteP extends P {
  get type() { return this.loaded("type"); }
  read() { return this.real.kind; }
  get body() { return this.own || (this.own = new BodyP(this.context, () => this.real.story)); }
  get reference() {
    return new RangeP(this.context, () => {
      const story = this.context.word.body;
      const i = story.nodes.findIndex((n) => n.t === "note" && n.note === this.real);
      return story.range(i, i + 1);
    });
  }
}

class FieldP extends P {
  get code() { return this.loaded("code"); }
  set code(v) { this.values.code = v; this.context.change(() => { this.real.code = v; }); }
  read(name) { return this.real[name]; }
  // One and the same range for as long as this object lives: it doesn't look at the field again.
  get result() {
    let range = null;
    return this.own || (this.own = new RangeP(this.context, () => { const f = this.real; return range || (range = f.story.result(f)); }, true, () => this.real));
  }
  unlink() {
    if (this.context.word.can.WordApiDesktop < 1.4) throw new Error("ApiNotFound");
    this.context.change(() => {
      const { refuseUnlink } = this.context.word;
      if (refuseUnlink && refuseUnlink !== "quietly") throw Object.assign(new Error(refuseUnlink), { code: refuseUnlink });
      const s = this.real.story;
      if (!refuseUnlink) s.nodes = s.nodes.filter((n) => n.f !== this.real);
    });
  }
  select(mode = "Select") {
    this.context.queue.push(() => {
      const s = this.real.story;
      const [a, b] = ["begin", "end"].map((t) => s.nodes.findIndex((n) => n.t === t && n.f === this.real));
      this.context.word.selection = s.range(...{ Select: [a, b + 1], Start: [a, a], End: [b + 1, b + 1] }[mode]);
    });
  }
  delete() {
    this.context.change(() => {
      const s = this.real.story;
      const a = s.nodes.findIndex((n) => n.t === "begin" && n.f === this.real);
      if (a < 0) throw unknown();
      const b = s.nodes.findIndex((n) => n.t === "end" && n.f === this.real);
      s.nodes.splice(a, b - a + 1, ...s.nodes.slice(a, b + 1).filter((n) => n.t === "a"));
    });
  }
}

const withCodes = (some) => {
  const mark = { begin: (n) => `\u0013${n.f.code}`, sep: () => "\u0014", end: () => "\u0015", ch: (n) => n.c };
  return some.map((n) => (mark[n.t] ? mark[n.t](n) : "")).join("");
};
// Whether a field starts or ends in here that doesn't do both: Word gives no style ("") for such a paragraph (Word for Mac 16.121, Word for Windows).
const isEdge = (some) => some.some((n) => ["begin", "end"].includes(n.t) && !some.some((m) => m.t !== n.t && m.t !== "sep" && m.f === n.f));

class RangeP extends P {
  constructor(context, find, inField = false, field = null) { super(context, find); this.inField = inField; this.field = field; }
  get text() { return this.loaded("text"); }
  get style() { return this.loaded("style"); }
  read(name) {
    const r = this.real;
    if (name === "text" && this.context.word.tellsCodes) {
      return withCodes(r.story.nodes.slice(r.story.at(r.a), r.story.at(r.b)));
    }
    if (name === "text" && this.context.word.balloons) return this.letters((n) => !n.gone);
    if (name === "text") return this.letters();
    if (name === "style") {                            // of a place: that of its paragraph; "" for several, and for a whole one as for a paragraph
      this.context.word.log.asked += 1;
      const [i, j] = [r.story.at(r.a), r.story.at(r.b)];
      const some = r.story.nodes.slice(i, j).filter((n) => n.t !== "a");
      const styles = new Set([...some.filter((n) => n.c === "\r"), ...(some.length && some[some.length - 1].c === "\r" ? [] : [r.story.markAt(j)])].map((n) => n.style));
      const { local } = this.context.word;
      const marked = !some.length && r.story.nodes.slice(j).find((n) => n.t === "ch");      // a style of letters, `letters` (as Word's own macros tell it; not measured with an add-in)
      return styles.size > 1 || isEdge(some) ? "" : (marked && marked.letters) || local[[...styles][0]] || [...styles][0];
    }
    throw new Error(`can't load ${name}`);
  }
  letters(keep = () => true) { const { story, a, b } = this.real; return story.nodes.slice(story.at(a), story.at(b)).filter((n) => n.t === "ch" && keep(n)).map((n) => n.c).join(""); }
  // Without what Track Changes has deleted (a letter with `gone`; one it has put in has `isNew`).
  getReviewedText(version) {
    if (!["Current", "Original"].includes(version)) throw new Error("InvalidArgument");
    if (version === "Original") this.context.word.hang("the original text, with a form field in the document (a crash)");
    return later(this.context, () => {
      const { story, a, b } = this.real;
      if (story.nodes.slice(story.at(a), story.at(b)).some((n) => n.f)) this.context.word.hang("the reviewed text of a field");
      return this.letters((n) => !n.gone);
    });
  }
  getRange(where) {
    if (!["Whole", "End"].includes(where)) throw new Error("InvalidArgument");
    return new RangeP(this.context, () => { const { story, a, b } = this.real; const j = story.at(b); return story.range(where === "End" ? j : story.at(a), j); }, where === "Whole" && this.inField);
  }
  get parentBody() { return new BodyP(this.context, () => this.real.story); }
  // The same collection for as long as this object lives, as in Office.js.
  get paragraphs() { return this.ps || (this.ps = new List(this.context, () => this.real.story.marks(this.real).map((mark) => ({ mark, story: this.real.story })), (c, f) => new ParagraphP(c, f))); }
  get fields() { return this.fs || (this.fs = new List(this.context, () => { const r = this.real; return r.story.fields(r.story.at(r.a), r.story.at(r.b)); }, (c, f) => new FieldP(c, f))); }
  get font() {
    if (this.fontP) return this.fontP;
    // What a range has only in a part of it is null, and "Mixed" for underlines.
    const load = (names) => this.context.queue.push(() => {
      const all = this.real.story.nodes.slice(this.real.story.at(this.real.a), this.real.story.at(this.real.b)).filter((n) => n.t === "ch" && n.c !== "\r");
      for (const name of names.split(",")) {
        if (name in FONT_ITSELF) { this.values[`font.${name}`] = FONT_ITSELF[name]; continue; }
        if (!FORMATS.includes(name) || this.context.word.refuseFont) throw new Error(`no font property ${name}`);
        const of = (n) => (n.fmt || {})[name] || (name === "underline" ? "None" : false);
        this.values[`font.${name}`] = all.every((n) => of(n) === of(all[0])) ? (all.length ? of(all[0]) : null) : name === "underline" ? "Mixed" : null;
      }
    });
    this.fontP = new Proxy({}, { get: (_t, name) => (name === "load" ? load : this.loaded(`font.${name}`)), set: (_t, name, v) => {
      if (!FORMATS.includes(name)) throw new Error(`no font property ${name}`);
      this.context.change(() => { const r = this.real; r.story.nodes.slice(r.story.at(r.a), r.story.at(r.b)).forEach((n) => { if (n.t === "ch") n.fmt = { ...n.fmt, ...(RAISED.includes(name) ? { superscript: false, subscript: false } : {}), [name]: v }; }); });
      return true;
    } });
    return this.fontP;
  }
  select(mode = "Select") {
    this.context.queue.push(() => {
      const { story, a, b } = this.real;
      const at = story.at(mode === "Start" ? a : b);
      this.context.word.selection = mode === "Select" ? this.real : story.range(at, at);
      this.context.word.onSelect();
    });
  }
  delete() {
    this.context.change(() => {
      const { story, a, b } = this.real;
      const [i, j] = [story.at(a), story.at(b)];
      story.nodes.splice(i, j - i, ...story.nodes.slice(i, j).filter((n) => n.t === "a"));
    });
  }
  insertText(text, where) {
    const { word } = this.context;
    if (word.platform === "OfficeOnline" && this.inField) throw new Error("office-js #4891: the editor froze");
    let made = null;
    const p = new RangeP(this.context, () => made, this.inField);
    this.context.change(() => {
      const { story, a, b } = this.real;
      const i = story.at(a);
      const j = story.at(b);
      const inside = story.nodes.slice(i, j).filter((n) => n.t === "ch");
      const mark = story.markAt(j);
      const stop = word.writeEnd(story, i, j);
      const kept = stop < j;
      const model = where === "End" ? inside[inside.length - 1] : inside[0];
      if (where === "Replace") story.nodes.splice(i, stop - i, ...story.nodes.slice(i, stop).filter((n) => n.t === "a"));
      let at = where === "Start" ? i : kept ? story.nodes.indexOf(inside[inside.length - 1]) : story.at(b);
      // Text added at the very end of a range belongs to that range from then on, and to no other that ended there (Word for Mac 16.121).
      while (!kept && where === "End" && story.nodes[at] && story.nodes[at].t === "a") at += 1;
      while (where === "Start" && at > 0 && story.nodes[at - 1].t === "a") at -= 1;
      const grows = !kept && where !== "Replace" && !word.endsOutside;
      if (word.endsOutside && where === "End") {
        const next = story.nodes.findIndex((n, k) => k >= at && n.t !== "a");
        if (next >= 0 && story.nodes[next].t === "end") at = next + 1;
      }
      const near = model || (this.inField ? null : story.nodes.slice(0, at).filter((n) => n.t === "ch").pop());      // as when you type there
      const nodes = chars(this.field && this.field().locked ? "" : word.changeText(text), near && near.fmt && near.c !== "\r" ? near.fmt : {}, mark.style, mark.own);
      if (story.inEquation(at)) nodes.forEach((n) => { n.math = true; });
      story.nodes.splice(at, 0, ...nodes);
      made = story.range(at, at + nodes.length);
      if (grows) {
        const own = where === "End" ? b : a;
        story.nodes.splice(story.at(own), 1);
        story.nodes.splice(where === "End" ? story.at(made.b) + 1 : story.at(made.a), 0, own);
      }
    });
    return p;
  }
  insertField(where, type, text = "") {
    if (!["End", "After"].includes(where) || !["Addin", "Quote"].includes(type)) throw new Error("InvalidArgument");
    const f = { code: type === "Quote" ? ` QUOTE ${text} \\* MERGEFORMAT ` : " ADDIN ", story: null };
    const inside = type === "Quote" ? [{ t: "sep", f }, ...chars(this.context.word.changeText(text.replace(/"/g, "")), {}, "Normal")] : [];
    this.context.change(() => {
      const { story, b } = this.real;
      f.story = story;
      const { noFieldBehind } = this.context.word;
      f.locked = story.inEquation(story.at(b)) || Boolean(noFieldBehind && story.text(0, story.at(b)).endsWith(noFieldBehind));
      story.nodes.splice(story.at(b) + (where === "After" ? 1 : 0), 0, { t: "begin", f }, ...inside, { t: "end", f });
    });
    return new FieldP(this.context, () => f);
  }
  // The paragraphs of the range as Word's own XML, in a package, and back. The last paragraph has no mark of its own then, unless the range has.
  getOoxml() {
    return later(this.context, () => {
      if (this.context.word.refuseXml) throw Object.assign(new Error("GeneralException"), { code: "GeneralException" });
      const { story, a, b } = this.real;
      const all = packageOf(story, story.at(a), story.at(b));
      return this.context.word.badXml === "unstyled" ? all.replace(/<w:pStyle[^>]*>/g, "") : all;
    });
  }
  insertOoxml(xml, where) {
    if (where !== "Replace") throw new Error("InvalidArgument");
    this.context.change(() => {
      const { word } = this.context;
      const { story, a, b } = this.real;
      const [i, j] = [story.at(a), story.at(b)];
      const old = story.nodes.slice(i, j);
      const last = old.filter((n) => n.t === "ch").pop();
      if (word.badXml === "error") throw Object.assign(new Error("GeneralException"), { code: "GeneralException" });
      word.pieces += 1;
      const nodes = nodesOf(word.badXml === "text" ? xml.replace("Journal", "Jornal") : xml, Boolean(last && last.c === "\r") || word.badXml === "line");
      if (word.badXml === "accepted") nodes.forEach((n) => { delete n.isNew; });
      if (word.badXml === "look") nodes.forEach((n) => { if (n.own) n.own = { leftIndent: 0, firstLineIndent: 0 }; });
      story.nodes.splice(i, j - i, ...old.filter((n) => n.t === "a"), ...nodes);
      story.nodes.splice(story.at(b), 1);
      story.nodes.splice(story.nodes.indexOf(nodes[nodes.length - 1]) + 1, 0, b);
      if (word.badXml === "lost") story.nodes = story.nodes.filter((n) => !n.f || !/BIBL/.test(n.f.code));
    });
  }
  search(pattern, options) { return searchIn(this.context, () => { const { story, a, b } = this.real; return { story, i: story.at(a), j: story.at(b) }; }, pattern, options); }
  // What both have, or an error if that is nothing.
  intersectWith(other) {
    return new RangeP(this.context, () => {
      const [x, y] = [this.real, other.real];
      const [i, j] = [Math.max(x.story.at(x.a), y.story.at(y.a)), Math.min(x.story.at(x.b), y.story.at(y.b))];
      if (this.context.word.refuseIntersect || x.story !== y.story || i > j) throw unknown();
      return x.story.range(i, j);
    }, this.inField || other.inField);
  }
  // From the start of the one to the end of the other, whichever comes first.
  expandTo(other) {
    this.context.word.log.stretched += 1;              // Word for the web makes an Undo step of each (office-js 5715)
    return new RangeP(this.context, () => {
      const [x, y] = [this.real, other.real];
      const { story } = x;
      const inField = (at) => story.nodes.slice(0, at).filter((n) => n.t === "begin").length > story.nodes.slice(0, at).filter((n) => n.t === "end").length;
      if (story !== y.story || (this.context.word.refuseStretch && inField(story.at(y.b)))) throw new Error("InvalidArgument");
      return story.range(Math.min(story.at(x.a), story.at(y.a)), Math.max(story.at(x.b), story.at(y.b)));
    });
  }
  compareLocationWith(other) {
    return later(this.context, () => {
      const x = this.real;
      const y = other.real;
      if (x.story !== y.story) return "Unrelated";
      const [a, b, c, d] = [x.a, x.b, y.a, y.b].map((n) => x.story.place(n));
      if (this.context.word.hidesEdges && this.inField && c === d && (c === a || c === b)) return c === a ? "After" : "Before";
      if (a === c && b === d) return "Equal";
      if (a <= c && b >= d) return a === c ? "ContainsStart" : b === d ? "ContainsEnd" : "Contains";
      if (a >= c && b <= d) return a === c ? "InsideStart" : b === d ? "InsideEnd" : "Inside";
      if (b <= c) return b === c ? "AdjacentBefore" : "Before";
      if (a >= d) return a === d ? "AdjacentAfter" : "After";
      return a < c ? "OverlapsBefore" : "OverlapsAfter";
    });
  }
}

export const LAYOUT = { leftIndent: 0, firstLineIndent: 0, lineSpacing: 12, spaceAfter: 0, spaceBefore: 0, rightIndent: 0 };
const named = ({ local }, name) => Object.keys(local).find((x) => local[x] === name) || name;
class ParagraphP extends P {
  get style() { return this.loaded("style"); }
  set style(name) {
    const v = named(this.context.word, name);
    this.values.style = name;
    this.context.change(() => {
      if (this.context.word.refuseStyle || !v) {
        throw Object.assign(new Error("InvalidArgument"), { code: "InvalidArgument", debugInfo: { errorLocation: "Paragraph.style" } });
      }
      this.real.mark.style = v;
    });
  }
  set styleBuiltIn(v) { this.context.change(() => { this.real.mark.style = v; }); }
  get text() { return this.loaded("text"); }
  get outlineLevel() { return this.loaded("outlineLevel"); }      // 10 is body text
  // The paragraph before or behind this one. It is null if there is none, which Word says once something of it was loaded.
  beside(step) {
    const find = () => { const { story, mark } = this.real; const marks = story.nodes.filter((n) => n.t === "ch" && n.c === "\r"); return { story, mark: marks[marks.indexOf(mark) + step] }; };
    const p = new ParagraphP(this.context, find);
    p.load = (what) => this.context.queue.push(() => {
      p.isNullObject = !find().mark;
      if (!p.isNullObject) String(what).split(",").forEach((name) => p.fill(name.trim()));
    });
    return p;
  }
  getNextOrNullObject() { return this.beside(1); }
  getPreviousOrNullObject() { return this.beside(-1); }
  whole() {
    const { story, mark } = this.real;
    const j = story.at(mark);
    let i = j;
    while (i > 0 && !(story.nodes[i - 1].t === "ch" && story.nodes[i - 1].c === "\r")) i -= 1;
    return { story, i, j: j + 1 };
  }
  read(name) {
    const { story, i, j } = this.whole();
    if (name === "style" || name in LAYOUT) this.context.word.log.asked += 1;                 // each takes Word for Windows about 10 ms (2026-12-31)
    if (name === "style") return isEdge(story.nodes.slice(i, j)) ? "" : this.context.word.local[this.real.mark.style] || this.real.mark.style;
    if (name === "outlineLevel") {
      if (this.context.word.refuseOutline) throw new Error("GeneralException");
      return Number((/^Heading ?(\d)$/.exec(this.real.mark.style) || [])[1]) || 10;
    }
    if (name in LAYOUT) return { ...LAYOUT, ...this.context.word.styles[this.real.mark.style], ...this.real.mark.own }[name];
    return this.context.word.tellsCodes ? withCodes(story.nodes.slice(i, j - 1)) : story.text(i, j - 1);
  }
  search(pattern, options) { return searchIn(this.context, () => this.whole(), pattern, options); }
  // "Content" is without the mark at its end, and "End" is in front of that mark.
  getRange(where = "Whole") {
    if (!["Whole", "Start", "Content", "End"].includes(where)) throw new Error("InvalidArgument");
    return new RangeP(this.context, () => {
      const { story, i, j } = this.whole();
      return story.range(where === "End" ? j - 1 : i, where === "Start" ? i : where === "Whole" ? j : j - 1);
    });
  }
  delete() {
    this.context.change(() => {
      const { story, i, j } = this.whole();
      const { word } = this.context;
      const { keepsParagraphs } = word;
      if (keepsParagraphs > 0 && keepsParagraphs !== true) word.keepsParagraphs -= 1;
      if (keepsParagraphs === "empty") story.nodes.splice(i, j - 1 - i, ...story.nodes.slice(i, j - 1).filter((n) => n.t === "a"));
      else if (!keepsParagraphs) story.nodes.splice(i, j - i, ...story.nodes.slice(i, j).filter((n) => n.t === "a"));
    });
  }
}

for (const name of Object.keys(LAYOUT)) {
  Object.defineProperty(ParagraphP.prototype, name, {
    get() { return this.loaded(name); },
    set(v) { this.values[name] = v; this.context.change(() => { this.real.mark.own = { ...this.real.mark.own, [name]: v }; }); },
  });
}

// ------------------------------------------------------------------ looking at a document
export const shown = (f) => { const s = f.story; const r = s.result(f); return s.text(s.at(r.a), s.at(r.b)); };
// A field's text with its formats: "[1]", "<sup>1</sup>", "<i>Water</i> <b>3</b>".
export function look(f) {
  const s = f.story;
  const r = s.result(f);
  const tags = [["italic", "i"], ["bold", "b"], ["superscript", "sup"], ["subscript", "sub"]];
  let out = "";
  let open = [];
  for (const n of [...s.nodes.slice(s.at(r.a), s.at(r.b)).filter((x) => x.t === "ch"), { c: "", fmt: {} }]) {
    const want = tags.filter(([k]) => n.fmt && n.fmt[k]).map(([, t]) => t);
    if (want.join() !== open.join()) { out += open.reverse().map((t) => `</${t}>`).join("") + want.map((t) => `<${t}>`).join(""); open = want; }
    out += n.c;
  }
  return out;
}

// ------------------------------------------------------------------ .docx parts in and out (word/document.xml)
const unxml = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
const xml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export function loadDocumentXml(word, text) {
  const { body } = word;
  for (const p of text.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)) {
    const style = (/<w:pStyle w:val="([^"]+)"/.exec(p[0]) || [])[1] || "Normal";
    for (const [run] of p[0].matchAll(/<w:r[ >][\s\S]*?<\/w:r>/g)) {
      const fmt = { ...(/<w:i\/>/.test(run) ? { italic: true } : {}), ...(/<w:b\/>/.test(run) ? { bold: true } : {}),
        ...(/"superscript"/.test(run) ? { superscript: true } : {}), ...(/"subscript"/.test(run) ? { subscript: true } : {}) };
      const mark = (/<w:fldChar w:fldCharType="(\w+)"/.exec(run) || [])[1];
      const open = body.nodes.filter((n) => n.t === "begin" && !body.nodes.some((m) => m.t === "end" && m.f === n.f)).pop();
      if (mark === "begin") body.nodes.push({ t: "begin", f: { code: "", story: body } });
      else if (mark) body.nodes.push({ t: mark === "separate" ? "sep" : "end", f: open.f });
      for (const m of run.matchAll(/<w:(instrText|t)(?: [^>]*)?>([^<]*)<|<w:(tab)\/>/g)) {
        if (m[1] === "instrText") open.f.code += unxml(m[2]);
        else body.nodes.push(...chars(m[3] ? "\t" : unxml(m[2]), fmt, style));
      }
    }
    body.nodes.push({ t: "ch", c: "\r", style });
  }
  return word;
}

// The IDs of styles are other than their names, as in Word. In the stand-in's paragraphs `style` is the name.
const idOfStyle = (name) => name.replace(/ /g, "");
const STYLES_XML = ["Normal", "Bibliography", "EndNote Bibliography"].map((name) => `<w:style w:type="paragraph"${name === "Normal" ? ' w:default="1"' : ""} w:styleId="${idOfStyle(name)}">` +
  `<w:name w:val="${name}"/>${name === "Normal" ? "" : '<w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>'}</w:style>`).join("");
const styleOfId = (id) => (/<w:name w:val="([^"]+)"/.exec(STYLES_XML.split('<w:style ').find((s) => s.includes(`w:styleId="${id}"`)) || "") || [, id])[1];       // eslint-disable-line no-sparse-arrays
// A part of a story as `getOoxml` gives it: with the marks that Word sprinkles in (rsid, proofErr), and a number cut into two runs.
function packageOf(story, i, j) {
  const props = (f) => `<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>${f.bold ? "<w:b/><w:bCs/>" : ""}${f.italic ? "<w:i/><w:iCs/>" : ""}` +
    `${f.smallCaps ? "<w:smallCaps/>" : ""}<w:color w:val="000000"/><w:sz w:val="24"/>${f.highlight ? '<w:highlight w:val="yellow"/>' : ""}${f.underline && f.underline !== "None" ? '<w:u w:val="single"/>' : ""}` +
    `${f.superscript ? '<w:vertAlign w:val="superscript"/>' : f.subscript ? '<w:vertAlign w:val="subscript"/>' : ""}<w:lang w:val="en-US"/></w:rPr>`;
  const twips = (n) => Math.round(20 * n);
  const some = (o, tag, names) => { const all = names.flatMap(([k, at]) => (o[k] === undefined ? [] : [` w:${o[k] < 0 ? "hanging" : at}="${twips(Math.abs(o[k]))}"`])); return all.length ? `<w:${tag}${all.join("")}/>` : ""; };
  const own = (o = {}) => some(o, "spacing", [["spaceBefore", "before"], ["spaceAfter", "after"], ["lineSpacing", "line"]]) +
    some(o, "ind", [["leftIndent", "left"], ["rightIndent", "right"], ["firstLineIndent", "firstLine"]]);
  const open = (mark, k) => `<w:p w14:paraId="0000000${k}" w14:textId="77777777" w:rsidR="00AB12CD"><w:pPr>${mark.style ? `<w:pStyle w:val="${idOfStyle(mark.style)}"/>` : ""}<w:tabs><w:tab w:val="left" w:pos="360"/></w:tabs>${own(mark.own)}<w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>`;
  let out = "";
  let p = "";
  let count = 0;
  let last = null;
  for (let at = i; at < j; at += 1) {
    const n = story.nodes[at];
    if (n.t === "a") continue;
    if (n.t !== "ch") { p += n.t === "note" ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : `<w:r><w:fldChar w:fldCharType="${n.t === "sep" ? "separate" : n.t}"/></w:r>`; continue; }
    if (n.c === "\r") { out += `${open(n, count += 1)}${p}</w:p>`; p = ""; last = at; continue; }
    const piece = `<w:r w:rsidRPr="00CD34EF">${props(n.fmt || {})}${n.c === "\t" ? "<w:tab/>" : n.c === "\v" ? "<w:br/>" : `<w:t xml:space="preserve">${xml(n.c)}</w:t>`}</w:r>`;
    p += n.gone ? `<w:del w:id="1" w:author="x">${piece.replace(/w:t\b/g, "w:delText")}</w:del>` : n.isNew ? `<w:ins w:id="2" w:author="x">${piece}</w:ins>`
      : `${p ? "" : '<w:proofErr w:type="spellStart"/>'}${piece}`;
  }
  // The last paragraph without its mark comes without a style (Word for Mac 16.121).
  if (p || last === null) out += `${open({}, count + 1)}${p}</w:p>`;
  return '<?xml version="1.0" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml"><pkg:xmlData>' +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${out}<w:sectPr w:rsidR="00AB12CD"><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>` +
    `</pkg:xmlData></pkg:part><pkg:part pkg:name="/word/styles.xml"><pkg:xmlData><w:styles xmlns:w="x">${STYLES_XML}</w:styles></pkg:xmlData></pkg:part></pkg:package>`;
}
function nodesOf(text, hasMark) {
  const nodes = [];
  const body = /<w:body>([\s\S]*)<\/w:body>/.exec(text)[1];
  const all = [...body.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  all.forEach((p, k) => {
    const [, props = ""] = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(p) || [];
    const value = (rx) => { const m = rx.exec(props); return m ? Number(m[1]) / 20 : undefined; };
    const [hanging, first] = [value(/w:hanging="(\d+)"/), value(/w:firstLine="(\d+)"/)];
    const own = Object.fromEntries(Object.entries({ leftIndent: value(/w:left="(\d+)"/), firstLineIndent: hanging !== undefined ? -hanging : first,
      lineSpacing: value(/w:line="(\d+)"/), spaceAfter: value(/w:after="(\d+)"/),
      spaceBefore: value(/w:before="(\d+)"/), rightIndent: value(/w:right="(\d+)"/) }).filter(([, v]) => v !== undefined));
    const style = styleOfId((/<w:pStyle w:val="([^"]+)"/.exec(props) || [])[1] || "Normal");
    let how = {};                                      // tracked changes: letters put in, and letters deleted
    for (const [run, end, tag] of p.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, "").matchAll(/<(\/?)w:(ins|del)\b[^>]*>|<w:r[ >][\s\S]*?<\/w:r>/g)) {
      if (tag) { how = end ? {} : { [tag === "ins" ? "isNew" : "gone"]: true }; continue; }
      const has = (rx) => rx.test(run);
      const fmt = { ...(has(/<w:i\/>/) ? { italic: true } : {}), ...(has(/<w:b\/>/) ? { bold: true } : {}), ...(has(/"superscript"/) ? { superscript: true } : {}),
        ...(has(/"subscript"/) ? { subscript: true } : {}), ...(has(/<w:smallCaps\/>/) ? { smallCaps: true } : {}), ...(has(/<w:u /) ? { underline: "Single" } : {}),
        ...(has(/<w:highlight /) ? { highlight: true } : {}) };
      for (const m of run.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)<|<w:tab\/>/g)) nodes.push(...chars(m[1] === undefined ? "\t" : unxml(m[1]), fmt).map((n) => ({ ...n, ...how })));
    }
    if (k < all.length - 1 || hasMark) nodes.push({ t: "ch", c: "\r", style, own });
  });
  return nodes;
}

export function documentXml(word) {
  const run = (inner, fmt = {}) => {
    const props = (fmt.bold ? "<w:b/>" : "") + (fmt.italic ? "<w:i/>" : "") +
      (fmt.superscript ? '<w:vertAlign w:val="superscript"/>' : fmt.subscript ? '<w:vertAlign w:val="subscript"/>' : "");
    return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ""}${inner}</w:r>`;
  };
  let out = "";
  let p = "";
  for (const n of word.body.nodes) {
    if (n.t === "begin") p += run('<w:fldChar w:fldCharType="begin"/>') + run(`<w:instrText xml:space="preserve">${xml(n.f.code)}</w:instrText>`);
    else if (n.t === "sep" || n.t === "end") p += run(`<w:fldChar w:fldCharType="${n.t === "sep" ? "separate" : "end"}"/>`);
    else if (n.t === "ch" && n.c === "\r") { out += `<w:p><w:pPr><w:pStyle w:val="${n.style}"/></w:pPr>${p}</w:p>`; p = ""; }
    else if (n.t === "ch") p += run(n.c === "\t" ? "<w:tab/>" : n.c === "\v" ? "<w:br/>" : `<w:t xml:space="preserve">${xml(n.c)}</w:t>`, n.fmt);
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/' +
    `wordprocessingml/2006/main"><w:body>${out}</w:body></w:document>`;
}

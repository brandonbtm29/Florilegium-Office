// Reads and changes the open presentation (PowerPoint JavaScript API, plus the older Common API for typing at
// the cursor). The rules live in shared/: citations.js (what a citation is), markers.js (finding citations again after
// hand edits) and rich.js (italics and bold).
//
// What the PowerPoint check (Nov 2026, Mac and Windows) found, and this file relies on:
// - The PowerPoint API can't see a plain cursor: getSelectedTextRange() reports the word around it, and setting
//   its text replaces that word. setSelectedDataAsync (Common API) types at the real cursor, so markers go in that
//   way and are found by comparing the text box before and after.
// - Shape IDs repeat across slides; slide IDs don't. Footers are found by their tag, never by ID.
// - PowerPoint for the web draws changes to another slide on the open one: see openSlide.
// - Tags hold at least 1 MB, survive saving, reopening and the other computer, and are copied with a slide.
//
// What each PowerPointApi version adds here: 1.4 italic and bold, 1.5 the least the add-in needs, 1.8 subscript,
// superscript and what is inside a group, 1.10 links on text (setting and reading them).

import { TAGS, parseClusters, markerText, referenceLines, linkFor, sameText } from "../shared/citations.js?v=0.8.0";
import { NEW_MARKER, matchBox, planDeck, boxWork, placeForNew, parseTexts } from "../shared/markers.js?v=0.8.0";
import { itemForDocument, itemsForDocument } from "../shared/private.js?v=0.8.0";
import { flatten, placeRuns, signature } from "../shared/rich.js?v=0.8.0";
import { SOURCES, LINES, PLACE, footTag, parseFoot, parsePlace, placeTag, isInPlace, readFoot, writeFoot, footIds, footLines } from "../shared/foot.js?v=0.8.0";
import { talksOf, talkAt, numbersOf } from "../shared/talks.js?v=0.8.0";
import { lineCount } from "../shared/fit.js?v=0.8.0";
import { GONE, LINE, footEntries, footPlace, listHeight, listPapers, listPages, listText, roomIn } from "./slide-styles.js?v=0.8.0";

/* global Office, PowerPoint */

function commonApi(fn, ...args) {
  return new Promise((resolve, reject) => {
    fn.call(Office.context.document, ...args, (r) => {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value); else reject(r.error);
    });
  });
}
const getSelectedText = () => commonApi(Office.context.document.getSelectedDataAsync, Office.CoercionType.Text);
const setSelectedText = (t) => commonApi(Office.context.document.setSelectedDataAsync, t,
  { coercionType: Office.CoercionType.Text });

const has = (version) => Office.context.requirements.isSetSupported("PowerPointApi", version);

export function supported() {
  return ["1.3", "1.4", "1.5"].every(has);
}

// ------------------------------------------------------------------ data the deck carries
export async function readDeckData() {
  return PowerPoint.run(async (context) => {
    const t = context.presentation.tags;
    const tags = {};
    for (const key of [TAGS.ITEMS, TAGS.STYLE, TAGS.LOCALE, TAGS.MARKERS]) {
      tags[key] = t.getItemOrNullObject(key);
      tags[key].load("value");
    }
    await context.sync();
    const parse = (key, fallback) => {
      if (tags[key].isNullObject) return fallback;
      try { return JSON.parse(tags[key].value); } catch { return fallback; }
    };
    return { items: itemsForDocument(parse(TAGS.ITEMS, {})), style: parse(TAGS.STYLE, null), locale: parse(TAGS.LOCALE, null),
      markers: tags[TAGS.MARKERS].isNullObject ? null : tags[TAGS.MARKERS].value };
  });
}

// The same, for a pane that has just opened: PowerPoint for the web can still be opening the file then, and refuse.
export async function firstDeckData(waits = [500, 1500, 4000]) {
  for (const ms of waits) {
    try { return await readDeckData(); } catch (err) { console.warn(err); }
    await new Promise((resolve) => { setTimeout(resolve, ms); });
  }
  return readDeckData();
}

export async function writeDeckData({ items, style, locale, markers } = {}) {
  await PowerPoint.run(async (context) => {
    const t = context.presentation.tags;
    if (items !== undefined) t.add(TAGS.ITEMS, JSON.stringify(itemsForDocument(items)));
    if (style !== undefined) t.add(TAGS.STYLE, JSON.stringify(style));
    if (locale !== undefined) t.add(TAGS.LOCALE, JSON.stringify(locale || null));
    if (markers) t.add(TAGS.MARKERS, markers);
    await context.sync();
  });
}

// ------------------------------------------------------------------ inserting at the cursor
async function selectedBox(context) {
  const shape = context.presentation.getSelectedTextRange().getParentTextFrame().getParentShape();
  shape.load("id,name");
  const all = shape.textFrame.textRange;
  all.load("text");
  try {
    await context.sync();
  } catch (err) {
    throw new Error("Click inside a text box on a slide first, where the citation should go.");
  }
  return { shape, all };
}

// Types `text` at the cursor and returns where it went (a selection is kept; the text goes after it).
async function insertAtCursor(text) {
  let shapeId = "";
  let before = "";
  await PowerPoint.run(async (context) => {
    const { shape, all } = await selectedBox(context);
    shapeId = shape.id;
    before = all.text;
  });
  const sel = String(await getSelectedText());
  await setSelectedText(sel + text);
  let where = -1;
  await PowerPoint.run(async (context) => {
    const { shape, all } = await selectedBox(context);
    if (shape.id !== shapeId) throw new Error("The cursor moved to another text box. Try again.");
    const after = all.text;
    let i = 0;
    while (i < before.length && before.charAt(i) === after.charAt(i)) i++;
    for (let s = Math.max(0, i - text.length + 1); s <= i + 2; s++) {   // PowerPoint may add a space first
      if (after.substr(s, text.length) === text) { where = s; break; }
    }
    if (where < 0) throw new Error("Couldn't find the inserted citation in the text box.");
    // A space on each side, unless there is one already or punctuation follows (the Mac adds none).
    const next = after.charAt(where + text.length);
    if (next && !/[\s.,;:!?)\]]/.test(next)) all.getSubstring(where + text.length, 0).text = " ";
    if (where > 0 && !/[\s([]/.test(after.charAt(where - 1))) {
      all.getSubstring(where, 0).text = " ";
      where += 1;
    }
    await context.sync();
  });
  return where;
}

// A citation of `ids` at the cursor, as "[?]" until the next Refresh. It gets its link at once, so it can't be mixed
// up even if something stops before that Refresh. Returns where it is, for cursorAfter.
export async function insertCitation(ids, { items = {}, links = false } = {}) {
  let where = await insertAtCursor(NEW_MARKER);
  const n = NEW_MARKER.length;
  return PowerPoint.run(async (context) => {
    const { shape, all } = await selectedBox(context);
    shape.tags.load("items/key,items/value");
    const slide = await openSlideId(context, true);
    const box = { ...stored(shape), text: all.text, links: null };
    if (has("1.10")) {
      try { [box.links] = await readLinks(context, [{ range: all, tagged: true }]); } catch { box.links = null; }
    }
    // Typed right before a marker that wasn't refreshed yet, it can't be told from one typed right after: the one with a
    // link of its own is the older.
    const linked = (i) => (box.links || []).some((l) => l.start === i && l.length === n);
    const before = [where - n - 1, where - n].find((i) => i >= 0 && box.text.substr(i, n) === NEW_MARKER);
    if (before !== undefined && linked(where) && !linked(before)) where = before;
    // The box's other citations, as if the new marker weren't there (it can take over the link it was typed after).
    const cut = (box.links || []).flatMap((l) => [[l.start, Math.min(l.start + l.length, where)],
      [Math.max(l.start, where + n), l.start + l.length]].filter(([a, b]) => b > a)
      .map(([a, b]) => ({ ...l, start: a, length: b - a, text: undefined })));
    const rest = matchBox({ ...box, text: box.text.slice(0, where) + "\0".repeat(n) + box.text.slice(where + n),
      links: box.links && cut });
    const k = placeForNew(rest, where);
    const clusters = box.clusters.slice();
    const texts = clusters.map((_c, i) => box.texts[i] ?? null);
    const addresses = clusters.map((_c, i) => box.addresses[i] ?? null);
    rest.marks.forEach((m) => { if (m.k !== null && m.length && !texts[m.k]) texts[m.k] = box.text.substr(m.index, m.length); });
    clusters.splice(k, 0, [...new Set(ids)]);
    texts.splice(k, 0, NEW_MARKER);
    addresses.splice(k, 0, null);
    const write = () => {
      const tags = tagValues(clusters.map((c, i) => ({ ids: c, text: texts[i], address: addresses[i] })), box.others);
      for (const key of Object.keys(tags)) if (tags[key] !== null) shape.tags.add(key, tags[key]);
    };
    write();
    await context.sync();
    const place = { slide, shape: shape.id, nth: rest.marks.filter((m) => m.index < where).length };
    if (!links || !has("1.10")) return place;
    try {
      const address = linkFor(ids, items);
      all.getSubstring(where, n).setHyperlink({ address, screenTip: LINK_TIP });
      await context.sync();
      addresses[k] = address;
      write();
      await context.sync();
    } catch { /* no links there: the tags hold the citation */ }
    return place;
  });
}

// Puts the cursor right after a new citation, which PowerPoint leaves selected: typing on would replace it. `place`: from
// insertCitation. Only on the slide it was typed on, if that is the open one, and never at the price of an error.
export async function cursorAfter(place) {
  try {
    await PowerPoint.run(async (context) => {
      if (!place || !place.slide || await openSlideId(context) !== place.slide) return;
      const shape = context.presentation.slides.getItem(place.slide).shapes.getItem(place.shape);
      const range = shape.textFrame.textRange;
      range.load("text");
      shape.tags.load("items/key,items/value");
      await context.sync();
      const links = has("1.10") ? (await readLinks(context, [{ range, tagged: true }]))[0] : null;
      const m = matchBox({ ...stored(shape), text: range.text, links }).marks[place.nth];
      if (!m) return;
      range.getSubstring(m.index + m.length, 0).setSelected();
      await context.sync();
    });
  } catch { /* the marker stays selected, as PowerPoint left it */ }
}

// ------------------------------------------------------------------ the deck as a whole
async function slideSize(context) {
  try {
    const ps = context.presentation.pageSetup;     // newer PowerPoint only
    ps.load("slideWidth,slideHeight");
    await context.sync();
    if (ps.slideWidth > 0 && ps.slideHeight > 0) return { width: ps.slideWidth, height: ps.slideHeight };
  } catch { /* older PowerPoint */ }
  // The usual size that is nearest to what stands on the slide master: its margins are the same left and right, and the date
  // and the slide's number end 2% above the lower edge. `isGuess`: it is like none of them, so no list is cut to fit the slide.
  const [usual, ...others] = [[960, 540], [720, 540], [720, 405], [720, 450]].map(([width, height]) => ({ width, height }));
  try {
    const { shapes } = context.presentation.slideMasters.getItemAt(0);
    shapes.load("items/left,items/top,items/width,items/height");
    await context.sync();
    const all = shapes.items;
    if (!all.length) return usual;
    const across = Math.min(...all.map((s) => s.left)) + Math.max(...all.map((s) => s.left + s.width));
    const down = Math.max(...all.map((s) => s.top + s.height)) / 0.98;
    const off = (s) => Math.abs(s.width - across) + Math.abs(s.height - down);
    const near = others.reduce((best, s) => (off(s) < off(best) ? s : best), usual);
    return { ...near, isGuess: off(near) > 40 };
  } catch { return usual; }
}

// Every ID cited in the text of the deck, from the shape tags and the links; `atFoot`: those of the lines at the foot instead.
export async function citedIds({ atFoot = false } = {}) {
  const found = await PowerPoint.run((context) => collect(context, atFoot));
  const { order } = planCitations(found, atFoot ? {} : null);
  return atFoot ? [...new Set(found.feet.flatMap((f) => footIds(f.read)))] : order;
}

const LINK_TIP = "Florilegium citation";
const HEADING = "References";
const FOOT_NAME = "Florilegium sources";                     // of a slide style's box, in PowerPoint's list of what is on a slide
const FITS = "AutoSizeShapeToFitText";
const SHRINKS = "AutoSizeTextToFitShape";
const SHAPE_FIELDS = "items/id,items/name,items/type,items/top,items/left,items/width,items/height";

function parseList(value) {
  try { const v = JSON.parse(value || "[]"); return Array.isArray(v) ? v : []; } catch { return []; }
}

// What a text box's tags say about its citations (its tags must be loaded).
function stored(shape) {
  const raw = {};
  for (const t of shape.tags.items) raw[t.key] = t.value;
  return { raw, clusters: parseClusters(raw[TAGS.CITES]), addresses: parseList(raw[TAGS.LINKS]), ...parseTexts(raw[TAGS.TEXTS]) };
}

// The tags for a box's citations [{ids, text, address}]; null: no such tag.
function tagValues(after, others) {
  const some = after.length > 0;
  return {
    [TAGS.CITES]: some ? JSON.stringify(after.map((c) => c.ids)) : null,
    [TAGS.TEXTS]: some ? JSON.stringify({ texts: after.map((c) => c.text), ...(others.length ? { others } : {}) }) : null,
    [TAGS.LINKS]: after.some((c) => c.address) ? JSON.stringify(after.map((c) => c.address)) : null,
  };
}

// The links in some text boxes: [{start, length, text, address, at}] for each. `recs`: [{range, tagged}]; in a box
// without citation tags only links that carry reference IDs are looked at.
async function readLinks(context, recs) {
  const lists = recs.map((r) => { const h = r.range.hyperlinks; h.load("items/address"); return h; });
  await context.sync();
  const out = recs.map(() => []);
  const wanted = [];
  lists.forEach((h, i) => h.items.forEach((link, at) => {
    if (!link.address || (!recs[i].tagged && !/#florilegium=/.test(link.address))) return;
    const range = link.getLinkedTextRangeOrNullObject();
    range.load("start,length,text");
    wanted.push({ i, at, address: link.address, range });
  }));
  if (wanted.length) await context.sync();
  for (const w of wanted) {
    if (w.range.isNullObject) continue;
    out[w.i].push({ start: w.range.start, length: w.range.length, text: w.range.text, address: w.address, at: w.at });
  }
  return out;
}

// Every shape of every slide with its tags, what is inside groups included.
async function allShapes(context, slides) {
  const lists = slides.items.map((s) => { s.tags.load("items/key,items/value"); s.shapes.load(SHAPE_FIELDS); return s.shapes; });
  await context.sync();
  const recs = lists.flatMap((l, slide) => l.items.map((shape) => ({ slide, shape })));
  recs.forEach((r) => r.shape.tags.load("items/key,items/value"));
  await context.sync();
  let groups = has("1.8") ? recs.filter((r) => r.shape.type === "Group") : [];
  while (groups.length) {
    try {
      const inside = groups.map((g) => { const s = g.shape.group.shapes; s.load(SHAPE_FIELDS); return s; });
      await context.sync();
      const more = inside.flatMap((l, i) => l.items.map((shape) => ({ slide: groups[i].slide, shape })));
      more.forEach((r) => r.shape.tags.load("items/key,items/value"));
      await context.sync();
      recs.push(...more);
      groups = more.filter((r) => r.shape.type === "Group");
    } catch { groups = []; }                                 // that PowerPoint can't look inside
  }
  return recs;
}

// `atFoot`: the presentation has a slide style, so the lines in its boxes at the foot are the citations.
async function collect(context, atFoot = false) {
  const slides = context.presentation.slides;
  slides.load("items/id");
  const before = context.presentation.tags.getItemOrNullObject(LINES);
  before.load("value");
  await context.sync();
  const recs = await allShapes(context, slides);
  recs.forEach((r) => {
    Object.assign(r, stored(r.shape));
    r.tagged = TAGS.CITES in r.raw;
    r.foot = TAGS.FOOTER in r.raw;
    r.list = TAGS.REFLIST in r.raw;
    r.sources = atFoot && SOURCES in r.raw;
    r.other = !atFoot && SOURCES in r.raw;                     // the box of a slide style, and the presentation has another
    if (r.tagged || r.foot || r.list || r.sources || r.other) { r.range = r.shape.textFrame.textRange; r.range.load("text"); }
    if (r.sources) { r.lines = parseFoot(r.raw[SOURCES]); r.place = parsePlace(r.raw[PLACE]); r.font = fontOf(r.range); }
  });
  await context.sync();

  // Links, in every text box: a citation pasted into another box brings its link, not the box's tags.
  if (has("1.10")) {
    const other = recs.filter((r) => !r.range);
    const read = async (list) => { const links = await readLinks(context, list); list.forEach((r, i) => { r.links = links[i]; }); };
    try {
      other.forEach((r) => { r.frame = r.shape.getTextFrameOrNullObject(); r.frame.load("hasText"); });
      if (other.length) await context.sync();
      const texts = other.filter((r) => !r.frame.isNullObject && r.frame.hasText);
      texts.forEach((r) => { r.range = r.frame.textRange; r.range.load("text"); if (atFoot) r.font = fontOf(r.range); });
      await read(recs.filter((r) => r.range && !r.foot && !r.list && !r.sources));
    } catch {
      recs.unread = true;
      other.forEach((r) => { delete r.range; });
      try { await read(recs.filter((r) => r.tagged)); } catch { recs.forEach((r) => { delete r.links; }); }
    }
  }
  const boxes = recs.filter((r) => r.range && !r.foot && !r.list && !r.sources && (r.tagged || (r.links || []).length))
    .map((r) => ({ slide: r.slide, top: r.shape.top, left: r.shape.left, text: r.range.text, clusters: r.clusters,
      texts: r.texts, others: r.others, addresses: r.addresses, links: r.links || null, raw: r.raw, range: r.range,
      shape: r.shape }));
  const byPlace = (a, b) => a.slide - b.slide || a.shape.top - b.shape.top || a.shape.left - b.shape.left;
  const lists = recs.filter((r) => r.list).sort(byPlace);
  const feet = recs.filter((r) => r.sources).sort((a, b) => a.slide - b.slide);      // on one slide the oldest first
  // Boxes with a slide style's citations in a presentation that has another style: slides from another file, for example. Without
  // any of its lines such a box is one like any other.
  const others = recs.filter((r) => r.other).map((r) => ({ ...r, ids: footIds(readFoot(r.range.text, parseFoot(r.raw[SOURCES]))) }));
  const strange = others.filter((r) => r.ids.length);
  // The slides that Refresh made for a list that goes on (tag REFSLIDE "2:" and the ID of the list's first slide), and what
  // keeps the slides of a list together, for talksOf.
  const tagOf = (s) => (s.tags.items.find((t) => t.key === TAGS.REFSLIDE) || { value: "" }).value;
  const more = slides.items.flatMap((s, i) => (tagOf(s).startsWith("2:") ? [i] : []));
  const keys = Object.fromEntries(slides.items.map((s, i) => [i, more.includes(i) ? tagOf(s).slice(2) : shortId(s.id)]));
  return { slides, recs, boxes, lists, feet, more, keys, strange, plain: others.filter((r) => !r.ids.length),
    before: atFoot && !before.isNullObject ? parseFoot(before.value) : [] };
}

const fontOf = (range) => { const { font } = range; font.load("size,name"); return font; };
const shortId = (id) => String(id).split("#")[0];            // the rest isn't the same everywhere

// ------------------------------------------------------------------ italics and bold
const LOOKS = () => (has("1.8") ? { italic: "italic", bold: "bold", sup: "superscript", sub: "subscript" }
  : { italic: "italic", bold: "bold" });

// What differs from the wanted look. `jobs`: [{range, runs, only}] with the range's text loaded; `only`: look just at
// what should be formatted, so what someone made bold themselves stays. Returns [{job, run, look}] with the run's font.
async function wrongLooks(context, jobs) {
  const looks = LOOKS();
  const names = Object.values(looks);
  const checks = jobs.flatMap((job) => placeRuns(job.range.text, job.runs)
    .filter((r) => !job.only || Object.keys(looks).some((k) => r[k]))
    .map((run) => {
      const { font } = job.range.getSubstring(run.start, run.length);
      font.load(names.join(","));
      return { job, run, font };
    }));
  if (checks.length) await context.sync();
  return checks.flatMap((c) => Object.keys(looks).filter((k) => c.font[looks[k]] !== c.run[k] && (c.run[k] || !c.job.only))
    .map((k) => ({ ...c, look: looks[k], on: c.run[k] })));
}

// Formats footers and lists on the open slide, and remembers those that came out right (with the next sync).
async function applyLooks(context, jobs) {
  if (!jobs.length) return;
  for (const j of jobs.filter((x) => x.heading)) {
    try {
      const { font } = j.range.getSubstring(0, HEADING.length);
      if (j.heading.look) { font.bold = true; font.size = j.heading.look; }
      j.shape.tags.add(TAGS.REFLIST, "2");
      await context.sync();
    } catch { /* a plain heading, then */ }
  }
  for (const j of jobs.filter((x) => x.sizes && x.sizes.length)) {
    try {
      placeRuns(j.range.text, j.sizes).forEach((z) => {
        const { font } = j.range.getSubstring(z.start, z.length);
        font.size = z.size;
      });
      await context.sync();
      j.sized = "s";
    } catch { if (j.again) j.sized = "s"; }                  // all lines in one size, then; the next Refresh tries it once more
  }
  try {
    const wrong = await wrongLooks(context, jobs);
    // Off before on: PowerPoint may drop one of superscript and subscript when the other is set.
    [false, true].forEach((on) => wrong.filter((w) => w.on === on).forEach((w) => { w.font[w.look] = on; }));
    if (wrong.length) await context.sync();
    const still = wrong.length ? new Set((await wrongLooks(context, jobs)).map((w) => w.job)) : new Set();
    // "s": the sizes are done. "?" marks a try that reads back wrong. After two of those the box is left alone until its text
    // changes, so a PowerPoint that can't do it, or can't tell, isn't asked on every Refresh.
    jobs.forEach((j) => j.shape.tags.add(TAGS.FORMAT, signature(j.runs) + (j.sized || "") + (still.has(j) ? (j.tried ? "??" : "?") : "")));
  } catch { /* the words are right; only their look isn't */ }
}

// ------------------------------------------------------------------ changing a slide that isn't open
// PowerPoint for the web (Dec 2026) draws a change to a text box of another slide on the open slide, in the box with
// the same ID (IDs repeat on every slide), and a later edit can save it there. So there, a slide is opened before
// anything on it is changed. Desktop PowerPoint changes the right slide either way.
export const timing = { settle: 400, wait: 100, tries: 30, answer: 5000 };       // ms, ms, times, ms
const pause = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

function onTheWeb() {
  const web = Office.PlatformType ? Office.PlatformType.OfficeOnline : "OfficeOnline";
  return Office.context.platform === web;
}

// null: none, or several are selected and nobody can tell which one is open: the first by Microsoft's description, but the
// last on the web (office-js #3618). `likely`: the last one will do there, because nothing is written on the strength of it.
async function openSlideId(context, likely = false) {
  const sel = context.presentation.getSelectedSlides();
  sel.load("items/id");
  await context.sync();
  const ids = sel.items.map((s) => s.id);
  if (ids.length > 1 && onTheWeb()) return likely ? ids[ids.length - 1] : null;
  return ids.length ? ids[0] : null;
}

// In a run of its own, and not waited for longer than `timing.answer`: in some builds of PowerPoint for the web (December 2026,
// office-js #7111) it never answers, and the older way to go to a slide still works.
let isDeaf = false;
async function select(id) {
  if (!isDeaf) {
    let timer;
    const late = new Promise((resolve) => { timer = setTimeout(resolve, timing.answer, "late"); });
    const run = PowerPoint.run(async (own) => { own.presentation.setSelectedSlides([id]); await own.sync(); });
    run.catch(() => {});                                     // when it comes too late, nobody listens any more
    const first = await Promise.race([run, late]).finally(() => clearTimeout(timer));
    if (first !== "late") return;
    isDeaf = true;
  }
  await PowerPoint.run(async (own) => {
    const { slides } = own.presentation;
    slides.load("items/id");
    await own.sync();
    const at = slides.items.findIndex((s) => s.id === id);
    if (at >= 0) await commonApi(Office.context.document.goToByIdAsync, at + 1, Office.GoToType.Index).catch(() => {});        // openSlide looks
  });
}

async function openSlide(context, id) {
  if (await openSlideId(context) === id) return;
  await select(id);
  for (let n = 0; n < timing.tries; n++) {
    if (await openSlideId(context) === id) { await pause(timing.settle); return; }
    await pause(timing.wait);
  }
  throw new Error("PowerPoint didn't open the slide to update. Nothing on it was changed: click Update Citations and References again.");
}

// Finds every citation again, writes its marker, rebuilds each slide's footer and the References slide. Only what
// differs is written, one slide at a time.
//   items          CSL-JSON by ID; `fill(ids)` may return more for cited references that aren't in it
//   footerEntries(ids), listEntries(ids)   each reference's text or pieces (rich.js) by ID
//   numeric        the list style numbers its own entries (the deck's number takes that place)
//   links          link each marker to its paper
//   authorYear     null for numbers, or {cite(clusters, ids) -> [text or null], order(ids) -> the style's order}
//   slideStyle     {style (slide-styles.js), foot: formatter of its foot CSL}: no markers, the lines at the foot of a slide are
//                  its citations; `add`: IDs to cite on the slide with the ID `on`, or on the open one
export async function refresh({ items, footerEntries, listEntries, numeric, links = true, authorYear = null, fill = null,
  slideStyle = null, add = [], on = null }) {
  const repairs = [];                                        // goes with an error too: what was changed by then has to be told
  return PowerPoint.run(async (context) => {
    const cited = context.presentation.tags.getItemOrNullObject(TAGS.CITED);
    cited.load("value");
    const parted = context.presentation.tags.getItemOrNullObject(TAGS.TALKS);
    parted.load("value");
    const carried = context.presentation.tags.getItemOrNullObject(TAGS.ITEMS);
    carried.load("value");
    let deck = await collect(context, Boolean(slideStyle));
    await dropRemarks(context, carried);
    const size = await slideSize(context);
    const target = slideStyle && add.length ? on || await openSlideId(context) : null;
    const plan = () => planCitations(deck, slideStyle ? { add, at: citingSlide(deck, target, add) } : null);
    let { found, perSlide, order, already } = plan();

    const lacking = order.filter((id) => !items[id]);
    if (fill && lacking.length) {
      try {
        const more = await fill(lacking);
        more.forEach((it) => { items[it.id] = itemForDocument(it); });
        if (more.length) context.presentation.tags.add(TAGS.ITEMS, JSON.stringify(itemsForDocument(items)));
        await context.sync();
      } catch { /* refresh with what the deck has */ }
    }

    const options = { scripts: has("1.8") };
    const web = onTheWeb();
    let start = null;                                        // the slide to come back to, on the web
    const place = (ids) => (authorYear ? { order: authorYear.order(ids) } : { number: numbersOf({ ids }) });
    // The papers of a talk's list, each with its lines (slide-styles.js). `body`: the size of the list's letters.
    const papersOf = (ids, body) => {
      if (!ids.length) return [];
      const entries = listEntries(ids);
      if (!slideStyle) return referenceLines(ids, entries, { ...place(ids), numeric }).map((pieces) => ({ lines: [{ pieces, size: body }] }));
      const { list } = slideStyle.style;
      const known = authorYear.order(ids);                   // without those whose data is missing: they go last
      const said = Object.fromEntries(deck.feet.flatMap((f) => f.lines).map((l) => [l.id, l.text]));     // their line is all the file has
      return listPapers([...known, ...ids.filter((id) => !known.includes(id))], entries, items,
        { ...list, size: body, small: Math.round((list.small * body) / list.size) }, said);
    };
    const look = slideStyle ? slideStyle.style.list : { size: 12, gap: 0 };

    // A list that is too long for its slides gets more of them, right behind, before anything else is written.
    const arrange = () => planTalks(context, deck, perSlide, { papersOf, look, size });
    let { talks, lists, spare } = await arrange();
    const short = lists.filter((l) => l.lacks);
    let isFull = false;                                      // a list goes on, and PowerPoint gave it no slide
    if (short.length) {
      if (web) start = await openSlideId(context, true);
      try {
        for (const l of short.reverse()) {                   // the last talk first, so the others keep their places
          for (let n = 0; n < l.lacks; n++) {
            await addListSlide(context, { behind: l.last + n, like: l.first, size, body: l.boxes[0].body, more: deck.keys[l.first.slide] });
          }
        }
      } catch (err) { console.warn(err); isFull = true; }    // the citations go in all the same
      deck = await collect(context, Boolean(slideStyle));
      ({ found, perSlide, order } = plan());
      ({ talks, lists, spare } = await arrange());
    }
    const { slides, recs, boxes, feet } = deck;

    // What each slide needs.
    const work = new Map();
    const need = (i) => {
      if (!work.has(i)) work.set(i, { boxes: [], feet: [], lists: [], looks: [], plain: [], repairs: [] });
      return work.get(i);
    };
    // The numbers start at 1 in every talk, and so do the letters after a year.
    const foundIn = (b, f, w, repairs) => [
      ...f.dropped.map((d) => ({ kind: "dropped", ids: d.ids, was: d.text })),
      ...repairs,
      ...f.unsure.map((u) => ({ kind: "unsure", ids: [...new Set(u.clusters.flat())], was: u.texts.join(" ") })),
      ...w.extra.map((t) => ({ kind: "extra", was: t, ids: [] })),
    ].map((r) => ({ ...r, slide: b.slide + 1 }));
    const textIn = new Map(talks.map((t) => [t, slideStyle ? null
      : markerTexts(found.filter((_f, i) => talkAt([t], boxes[i].slide)), t.ids, numbersOf(t), authorYear)]));
    const addressFor = links && has("1.10") ? (ids) => linkFor(ids, items) : null;
    if (!slideStyle) boxes.forEach((b, i) => {
      const w = boxWork(b, found[i], textIn.get(talkAt(talks, b.slide)) || (() => null), addressFor);
      const linkAt = new Map(w.links.map((l) => [l.n, l.address]));
      const goal = tagValues(w.after.map((c, n) => ({ ...c, address: linkAt.get(n) || c.address })), w.others);
      const repairs = foundIn(b, found[i], w, w.repairs);
      const tagsDiffer = Object.keys(goal).some((key) => (b.raw[key] ?? null) !== goal[key]);
      if (w.texts.length || w.links.length || w.unlink.length || tagsDiffer) need(b.slide).boxes.push({ ...b, ...w });
      if (repairs.length) need(b.slide).repairs.push(...repairs);
    });
    const looksToCheck = [];
    const check = (rec, runs, sizes = []) => {
      const [was, now] = [rec.raw[TAGS.FORMAT], signature(runs) + (sizes.length ? "s" : "")];
      if (sizes.length && ![now, now + "?", now + "??"].includes(was)) {       // PowerPoint stopped before the sizes were set
        need(rec.slide).looks.push({ shape: rec.shape, range: rec.range, runs, sizes, again: (was || "").startsWith(signature(runs)) });
        return;
      }
      if (was === now + "??") return;
      looksToCheck.push({ slide: rec.slide, shape: rec.shape, range: rec.range, runs, sizes, again: sizes.length > 0, only: was === now, tried: was === now + "?" });
    };

    deck.plain.forEach((r) => need(r.slide).plain.push(r.shape));      // without a line it is no slide style's box any more

    // A slide style's boxes: the lines in them are the citations.
    const waiting = new Set();                               // slides on which a marker stays
    const lines = [];                                        // of all boxes at the foot, once this is done
    // For a paper without data: the line it has in another box is all that is known.
    const lineOf = new Map(feet.flatMap((f) => f.lines).map((l) => [l.id, l.text]));
    const said = (id) => lineOf.get(id) || GONE;
    if (slideStyle) {
      const at = citingSlide(deck, target, add);
      const adds = {};                                       // by slide: what its box still has to get
      const put = (i, ids) => { adds[i] = [...(adds[i] || []), ...ids]; };
      if (at >= 0) put(at, add);
      // Markers go out of the text, and their papers to the foot. Those that can't be told apart stay, and those with a paper
      // whose data isn't here, because nobody could say any more which one it was.
      const goes = (ids) => ids.every((id) => items[id]);
      boxes.forEach((b, i) => {
        const w = boxWork(b, found[i], (ids) => (goes(ids) ? "" : null), null);
        // One that stays keeps what the tag says of it, or nobody could tell later that the person has typed into it.
        w.after.forEach((c, n) => {
          const m = found[i].marks[n];
          if (m.state === "edited" && m.k !== null && !goes(m.ids)) c.text = b.texts[m.k] || c.text;
        });
        const texts = withSpaces(b.text, w.texts);
        const [gone, stays] = [true, false].map((yes) => found[i].marks.filter((m) => goes(m.ids) === yes));
        const goal = tagValues(w.after.filter((c) => !goes(c.ids)), []);
        if (texts.length || w.unlink.length || Object.keys(goal).some((key) => (b.raw[key] ?? null) !== goal[key])) {
          need(b.slide).boxes.push({ ...b, ...w, texts, links: [], after: w.after.filter((c) => !goes(c.ids)), others: [] });
        }
        if (stays.length) waiting.add(b.slide);
        const ids = gone.flatMap((m) => m.ids);
        // What the person had typed into a marker goes with it: they have to know.
        const typed = w.repairs.filter((r) => r.kind === "restored" && !r.now && /\p{L}/u.test(r.was)).map((r) => ({ ...r, kind: "went" }));
        need(b.slide).repairs.push(...foundIn(b, found[i], w, [...(ids.length ? [{ kind: "moved", ids }] : []), ...typed,
          ...stays.map((m) => ({ kind: "stays", ids: m.ids, was: b.text.substr(m.index, m.length) || NEW_MARKER }))]));
        put(b.slide, ids);
      });
      const firsts = new Map();
      feet.forEach((f) => { if (!firsts.has(f.slide)) firsts.set(f.slide, f); });
      // Where the last Refresh had the box counts for the slide's own one. Another one may be a copy, pasted over it or beside it.
      feet.filter((f) => firsts.get(f.slide) !== f).forEach((f) => { f.place = null; });
      const done = new Map();                                // where to cut all those titles takes a while: once for each box
      const workOn = (f, more = firsts.get(f.slide) === f ? adds[f.slide] || [] : []) => {
        const had = done.get(f);
        if (had && had.key === more.join()) return had.w;
        const w = footWork(f, { slideStyle, items, add: more, options, said });
        done.set(f, { key: more.join(), w });
        return w;
      };
      // Papers that a box has got since the last Refresh: a line that is gone elsewhere was moved there. And a line that stands in
      // another box of the slide isn't gone.
      const arrived = new Set([...add, ...feet.flatMap((f) => footIds(f.read).filter((id) => f.isNew || !f.lines.some((l) => l.id === id)))]);
      const told = (f, list) => list.filter((r) => r.kind !== "dropped" || r.ids.some((id) => !(perSlide[f.slide] || []).includes(id))).forEach((r) => {
        need(f.slide).repairs.push({ ...r, foot: true, slide: f.slide + 1, wasMoved: r.ids.every((id) => arrived.has(id)) });
      });
      // A box over the slide's own becomes part of it, unless the person has written in it: one that was pasted there, or one that
      // the slide's own reaches when it gets its new lines.
      const over = [];
      await findPlaces(context, feet, (f) => workOn(f, []));
      await findFitted(context, feet.map((f) => ({ f, w: workOn(f) })), size);
      const isOver = (f) => overlap(f.shape, landing(firsts.get(f.slide), workOn(firsts.get(f.slide)).more)) > 0.5;
      const others = feet.filter((f) => firsts.get(f.slide) !== f && f.read.rows.every((r) => r.parts.every((p) => p.id || !p.own.trim())));
      for (let f; (f = others.find((x) => !over.includes(x) && isOver(x)));) {
        over.push(f);
        put(f.slide, footIds(f.read));
        need(f.slide).feet.push({ ...f, was: f.range.text, text: "", edits: [] });
        told(f, workOn(f, []).repairs);
      }
      feet.filter((f) => !over.includes(f)).forEach((f) => {
        const w = workOn(f);
        const goal = footTag(w.lines, w.text);     // a box with only the person's words stays the slide's box
        lines.push(...w.lines);
        if (w.edits.length || !w.text || f.raw[SOURCES] !== goal) need(f.slide).feet.push({ ...f, ...w, goal });
        else {
          if (f.hasSunk) need(f.slide).feet.push({ ...f, ...w, goal, onlyPlace: true });
          check(f, w.runs);
        }
        told(f, [...w.repairs, ...tooTall(w, size, f.dense)]);
      });
      Object.keys(adds).map(Number).filter((i) => adds[i].length && !firsts.has(i)).forEach((i) => need(i).feet.push({ fresh: true, add: adds[i],
        around: recs.filter((r) => r.slide === i && !r.foot && !r.list).map((r) => r.shape) }));
    }

    const fEntries = new Map();                              // by talk: the letter after a year is the talk's own
    const entriesOf = (t) => { if (!fEntries.has(t)) fEntries.set(t, footerEntries(t.ids)); return fEntries.get(t); };
    slides.items.forEach((_s, i) => {
      const old = recs.filter((x) => x.slide === i && x.foot);
      const talk = talkAt(talks, i);
      const entries = perSlide[i] && !slideStyle ? referenceLines(perSlide[i], entriesOf(talk), place(talk.ids)) : [];
      if ((!old.length && !entries.length) || waiting.has(i)) return;      // a marker that stays keeps its line at the foot
      const footer = flatten(entries, options);
      if (old.length === 1 && entries.length && sameText(old[0].range.text, footer.text)) { check(old[0], footer.runs); return; }
      Object.assign(need(i), { oldFooters: old, footer: { ...footer, count: entries.length } });
    });
    const empty = [];                                        // slides with a second list, for which nothing is left
    let isSplit = false;                                     // from before 0.9.0, when every References slide had all papers
    for (const l of lists) {
      if (l.isLong) need(l.last).repairs.push({ kind: "long", ids: [], slide: l.last + 1 });
      l.boxes.forEach(({ rec: x, page, sizes: had, body }) => {
        const entries = x.range.text.trim().split(/[\r\n\v]+/).length - 1;
        if (!page.length && x.slide !== l.first.slide) {
          if (entries) need(x.slide).repairs.push({ kind: "empty", slide: x.slide + 1, ids: [] }); else empty.push(x.slide);
        }
        if (parted.isNullObject && !slideStyle && page.length < entries && lists.some((o) => o !== l && o.boxes.some((b) => sameText(b.rec.range.text, x.range.text)))) {
          isSplit = true;
        }
        // A talk that was copied: its list's further slides belong to the first one also when something comes in between.
        const key = deck.keys[l.first.slide];
        if (deck.more.includes(x.slide) && deck.keys[x.slide] !== key) slides.items[x.slide].tags.add(TAGS.REFSLIDE, `2:${key}`);
        const t = listText(page, { size: body, gap: look.gap }, options);
        const [move, text] = [HEADING.length + 1, t.text ? `${HEADING}\n${t.text}` : HEADING];
        const runs = t.runs.map((r) => ({ ...r, start: r.start + move }));       // the heading has its own look, once
        const small = t.sizes.map((r) => ({ ...r, start: r.start + move }));
        const heading = headingLook(x.raw[TAGS.REFLIST], had, look);
        if (!sameText(x.range.text, text)) need(x.slide).lists.push({ ...x, text, runs, sizes: small, heading, size: had });
        else if (heading) need(x.slide).looks.push({ shape: x.shape, range: x.range, runs, sizes: small, heading });
        else check(x, runs, small);
      });
    }
    try {
      new Set((await wrongLooks(context, looksToCheck)).map((w) => w.job)).forEach((job) => need(job.slide).looks.push(job));
    } catch { /* fonts can't be read there */ }

    // One slide at a time; the open one first, so often no other has to be opened. A slide that only has something to
    // report isn't opened.
    const writes = (i) => { const w = work.get(i); return w.boxes.length || w.feet.length || w.footer || w.lists.length || w.looks.length || w.plain.length; };
    if (web && !start && [...work.keys()].some(writes)) start = await openSlideId(context, true);
    const isStart = (i) => (slides.items[i].id === start ? 0 : 1);
    let linked = 0;
    const changedMeanwhile = [];
    const typedIn = [];                                      // the same, but the papers are in
    for (const i of [...work.keys()].sort((x, y) => isStart(x) - isStart(y) || x - y)) {
      const w = work.get(i);
      if (!writes(i)) { repairs.push(...w.repairs); continue; }
      if (web) await openSlide(context, slides.items[i].id);
      const same = [...w.boxes.map((b) => [b.range, b.text]), ...w.looks.map((x) => [x.range, x.range.text]),
        ...w.feet.filter((f) => !f.fresh).map((f) => [f.range, f.was])];
      same.forEach(([range]) => range.load("text"));
      w.lists.forEach((x) => x.range.load("text"));
      await context.sync();
      if (same.some(([range, text]) => range.text !== text)) { changedMeanwhile.push(i + 1); continue; }

      repairs.push(...w.repairs);
      // The lines at the foot come first: if PowerPoint stops in between, a paper stands there twice, and the next Refresh sees to it.
      const looks = w.looks.slice();
      looks.push(...await writeFeet(context, w.feet, slides.items[i], { slideStyle, items, options, size, said, lines, stays: () => typedIn.push(i + 1),
        tell: (list) => repairs.push(...list.map((r) => ({ ...r, foot: true, slide: i + 1 }))) }));
      linked += await writeBoxes(context, w.boxes);
      w.plain.forEach((shape) => shape.tags.delete(SOURCES));
      if (w.footer) {
        w.oldFooters.forEach((x) => x.shape.delete());
        if (w.footer.count) {
          const shape = addFooter(slides.items[i], w.footer, size);
          looks.push({ shape, range: shape.textFrame.textRange, runs: w.footer.runs });
        }
      }
      w.lists.forEach((x) => {
        writeList(x);
        looks.push({ shape: x.shape, range: x.range, runs: x.runs, sizes: x.sizes, heading: x.heading });
      });
      looks.forEach((x) => x.range.load("text"));
      await context.sync();
      await applyLooks(context, looks);
    }
    // Slides that a shorter list leaves behind, if nothing has come onto them in the meantime.
    const kept = [];
    for (const i of spare) if (!await hasOnlyList(context, slides.items[i])) kept.push(i);
    spare = spare.filter((i) => !kept.includes(i));
    spare.forEach((i) => slides.items[i].delete());
    await context.sync();
    const nowAt = (n) => n - spare.filter((i) => i < n - 1).length;      // a slide's number (from 1) without those
    if (web && start && !spare.some((i) => slides.items[i].id === start) && await openSlideId(context) !== start) {
      await select(start);
    }

    // The slide to cite on was left alone: the papers stand nowhere.
    const missed = target && already.length < add.length && changedMeanwhile.includes(slides.items.findIndex((s) => s.id === target) + 1) ? target : null;
    if (missed) ({ perSlide, order } = planCitations(deck, {}));
    changedMeanwhile.push(...new Set(typedIn));

    // References that left the deck in a way no text box can tell, such as a deleted slide.
    const before = cited.isNullObject ? [] : parseList(cited.value);
    const named = new Set(repairs.filter((r) => r.kind === "dropped").flatMap((r) => r.ids));
    const gone = before.filter((id) => !order.includes(id) && !named.has(id));
    if (cited.isNullObject || before.length !== order.length || before.some((id) => !order.includes(id))) context.presentation.tags.add(TAGS.CITED, JSON.stringify(order));
    if (slideStyle) {
      // Of a slide left alone what its boxes show and what their tags say; and what was there, if not every text box could be read.
      const leftAlone = feet.filter((f) => changedMeanwhile.includes(f.slide + 1)).flatMap((f) => [...f.lines, ...footLines(f.read)]);
      const all = new Map([...lines, ...leftAlone, ...(recs.unread ? deck.before : [])].map((l) => [JSON.stringify([l.id, l.text]), l]));
      const goal = footTag([...all.keys()].sort().map((k) => all.get(k)), "-");
      if (goal !== footTag(deck.before, "-")) context.presentation.tags.add(LINES, goal);
    }
    if (lists.length > 1 && parted.isNullObject) context.presentation.tags.add(TAGS.TALKS, "1");
    await context.sync();
    return { references: order.length, slides: Object.keys(perSlide).length, missing: order.filter((id) => !items[id]),
      cited: order, linked, changedMeanwhile: changedMeanwhile.map(nowAt), hasList: lists.length > 0, lists: lists.length, numbered: !authorYear,
      unlisted: lists.length > 1 ? unlisted(talks[talks.length - 1], perSlide, nowAt) : null, already, missed, gone, isFull, isSplit,
      strange: [...new Set(deck.strange.filter((r) => r.ids.some((id) => !(perSlide[r.slide] || []).includes(id))).map((r) => nowAt(r.slide + 1)))],
      empty: [...empty, ...kept].sort((x, y) => x - y).map((i) => nowAt(i + 1)), removed: spare.length,
      repairs: repairs.map((r) => ({ ...r, slide: nowAt(r.slide) })).sort((x, y) => x.slide - y.slide) };
  }).catch((err) => { throw Object.assign(err, { repairs }); });
}

// What is cited behind the last of several lists: {references, from, to} (slides from 1), or null.
function unlisted(talk, perSlide, nowAt) {
  if (talk.lists.length || !talk.ids.length) return null;
  const slides = Object.keys(perSlide).map(Number).filter((s) => s >= talk.from);
  return { references: talk.ids.length, from: nowAt(Math.min(...slides) + 1), to: nowAt(Math.max(...slides) + 1) };
}

// The talks and their lists: {talks, lists (planLists), spare}. `spare`: the slides that Refresh once made for the rest of a list and
// that nobody needs now. They count for nothing, so what stands between the pages of a list belongs to the next talk then.
async function planTalks(context, deck, perSlide, how) {
  const spare = new Set();
  for (;;) {
    const talks = talksOf(perSlide, deck.lists.map((x) => x.slide), deck.keys, spare);
    const lists = await planLists(context, { ...deck, lists: deck.lists.filter((x) => !spare.has(x.slide)) }, talks, how);
    const free = lists.flatMap((l) => l.boxes.filter((b) => !b.page.length && b.rec.slide !== l.first.slide && deck.more.includes(b.rec.slide)))
      .map((b) => b.rec.slide);
    let n = 0;
    for (const i of free) if (await hasOnlyList(context, deck.slides.items[i])) { spare.add(i); n += 1; }
    if (!n) return { talks, lists, spare: [...spare].sort((a, b) => a - b) };
  }
}

// Whether a slide has nothing on it but a reference list. What its layout brings doesn't count: an empty place for a title, the date,
// the number.
async function hasOnlyList(context, slide) {
  try {
    slide.shapes.load("items/id,items/type");
    await context.sync();
    const all = slide.shapes.items;
    all.forEach((s) => s.tags.load("items/key"));
    const places = all.filter((s) => s.type === "Placeholder");
    places.forEach((s) => { s.textFrame.load("hasText"); if (has("1.8")) s.placeholderFormat.load("type"); });
    await context.sync();
    const free = places.filter((s) => !s.textFrame.hasText || (has("1.8") && /^(Date|Footer|Header|SlideNumber)$/.test(s.placeholderFormat.type)));
    return all.every((s) => free.includes(s) || s.tags.items.some((t) => t.key === TAGS.REFLIST));
  } catch { return false; }
}

// Who is cited where: {found: planDeck's work for each box, perSlide, order}. `cite`: for a slide style, {add, at}: the papers
// to add and the index of the slide they go on; `already`: those of them that stand there.
function planCitations({ recs, boxes, feet, before }, cite) {
  const { boxes: found, perSlide: marked, order: numbered } = planDeck(boxes);
  if (!cite) return { found, perSlide: marked, order: numbered, already: [] };
  const { add = [], at = -1 } = cite;
  const perSlide = {};
  // A line pasted where there was no box makes a text box without our tag, and PowerPoint for the web can lose the tag of a box
  // that is cut and pasted (office-js #3784): known by its text. `before`: the line it was cut from may be gone.
  const known = [...feet.flatMap((f) => f.lines), ...before];
  const words = (s) => s.replace(/\s+/g, " ").trim();
  const texts = [...new Set(known.map((l) => words(l.text)))];
  const held = new Set(feet.flatMap((f) => f.lines).map((l) => words(l.text)));
  const orphans = before.filter((l) => !held.has(words(l.text)));       // of boxes that are gone, tag and all
  const shown = feet.filter((f) => !f.isNew).map((f) => ({ text: words(f.range.text), width: f.shape.width }));
  const isOwn = (part) => !part.id && /[\p{L}\p{N}]/u.test(part.own);
  // Such a box can also be the person's own: a caption that quotes a line ("Figure from: …"), or a label with the same few words
  // as a web page's line. It counts as one at the foot if it still has the name of one, or if a line in it is an orphan. With nothing
  // but lines in it, or all the words of another one and its width, it counts too; with words of its own, or very short, only if one of
  // the lines isn't in the box it came from any more.
  const isFoot = ({ name, width }, text, { rows }) => {
    const some = rows.flatMap((row) => row.parts.filter((p) => p.id));
    if (!some.length) return false;
    const isLong = text.split(" ").length >= 8;
    if (name === FOOT_NAME || (isLong && shown.some((s) => s.text === text && Math.abs(s.width - width) < 1)) || some.some((p) => orphans.some((l) => words(l.text) === words(p.text)))) return true;
    if (rows.some((row) => row.parts.some(isOwn) && !row.parts.some((p) => p.id))) return false;
    const isPlain = isLong && !rows.some((row) => row.parts.some(isOwn));
    return isPlain || some.some((p) => !shown.some((s) => s.text.includes(words(p.was))));
  };
  recs.filter((r) => r.range && r.shape.type !== "Placeholder" && !r.sources && !r.list && !r.foot && !r.tagged).forEach((r) => {
    const own = words(r.range.text);
    if (!texts.some((t) => own.includes(t)) || !isFoot(r.shape, own, readFoot(r.range.text, [], known))) return;
    Object.assign(r, { sources: true, isNew: true, lines: footLines(readFoot(r.range.text, orphans, known)) });
    feet.push(r);
  });
  const put = (slide, ids) => { if (ids.length) perSlide[slide] = [...new Set([...(perSlide[slide] || []), ...ids])]; };
  feet.forEach((f) => {
    // `before` here too: a line can come from a box whose slide has gone since.
    f.read = readFoot(f.range.text, f.lines, [...feet.filter((o) => o !== f).flatMap((o) => o.lines), ...before]);
    put(f.slide, footIds(f.read));
  });
  Object.keys(marked).forEach((s) => put(Number(s), marked[s]));       // markers from before the style was chosen
  const already = add.filter((id) => (perSlide[at] || []).includes(id));
  put(at, add);
  const slides = Object.keys(perSlide).map(Number).sort((a, b) => a - b);
  return { found, perSlide, already, order: [...new Set(slides.flatMap((s) => perSlide[s]))] };
}

// The slide a new line goes on (-1: nothing to add).
function citingSlide({ slides, lists }, id, add) {
  if (!add.length) return -1;
  const at = slides.items.findIndex((s) => s.id === id);
  if (at < 0) throw new Error("Click the slide that the paper belongs to first.");
  const isMade = slides.items[at].tags.items.some((t) => t.key === TAGS.REFSLIDE);      // a poster can have the list beside the rest
  if (isMade && lists.some((x) => x.slide === at)) throw new Error("This is a References slide. Click the slide that the paper belongs to first.");
  return at;
}

// What goes in every list: [{first, last, lacks, boxes: [{rec, page, sizes, body}]}], one for each talk that has a list.
// `lacks`: how many slides are missing for it; `last`: the slide they go behind. `isLong`: it runs off its slide, and can't go on.
async function planLists(context, { slides, lists, recs: shapes }, talks, { papersOf, look, size }) {
  if (!lists.length) return [];
  const sizes = await listSizes(context, lists);
  // Where the first thing that stands below a list's box starts.
  const edgeBelow = ({ slide, shape: s }) => Math.min(...shapes.filter((r) => r.slide === slide && !r.list && !r.foot && r.shape.type !== "Placeholder"
    && r.shape.top >= s.top + s.height / 2 && r.shape.top + r.shape.height > s.top + s.height
    && r.shape.left < s.left + s.width && r.shape.left + r.shape.width > s.left).map((r) => r.shape.top));
  return talks.filter((t) => t.lists.length).map((t) => {
    const recs = t.lists.map((s) => lists.filter((x) => x.slide === s));
    const [first] = recs[0];
    const last = t.lists[t.lists.length - 1];
    const looks = (x) => {
      const had = sizes[lists.indexOf(x)];
      const heading = headingLook(x.raw[TAGS.REFLIST], had, look);
      const body = had.body || (had.head && (heading ? had.head : Math.round(had.head / 1.5))) || look.size;
      return { had, body, head: (heading && heading.look) || had.head || Math.round(body * 1.5) };
    };
    // How many times as high as its box a list's text is by the reckoning here: more than 1 with closer lines, or in columns.
    const timesOf = (x) => {
      const { had, body, head } = looks(x);
      const sizeOf = (s) => (!look.gap || /\S\s+\S/.test(s) ? body : s.trim() ? Math.round((look.small * body) / look.size) : look.gap);
      const lines = x.range.text.split(/\r\n|[\r\n\v]/).slice(1).map((s) => ({ pieces: [{ t: s }], size: sizeOf(s) }));
      return lines.length ? (listHeight([{ lines }], { width: x.shape.width, font: had.font }, {}) + head * LINE) / x.shape.height : 1;
    };
    // A box that fits its text is as high as that; the slide says how high it may be. `margin`: what stays free below it. Out of a box
    // that PowerPoint doesn't fit ("Do not Autofit") the text just goes on, down to what stands below it. Such a box may have been
    // fitted before: then what is in it fits, though it's a little higher by the reckoning here, as far as that is the font's doing.
    const room = (x, margin = MARGIN) => {
      const { had, head } = looks(x);
      const free = size.height - x.shape.top - margin;
      const times = had.grows ? 1 : timesOf(x);
      const own = Math.min(x.shape.height, size.height - x.shape.top) * (times < 1.065 ? Math.max(1, times) : 1) + 0.5;
      const height = had.grows ? free : had.shrinks ? own : Math.max(Math.min(free, edgeBelow(x) - x.shape.top), own);
      return { width: x.shape.width, height: height - head * LINE, font: had.font || "" };
    };
    const { body, had } = looks(first);
    const fresh = listPlace(size, first);                    // the slides that addListSlide makes
    const after = { width: fresh.width, height: fresh.height - Math.round(body * 1.5) * LINE, font: had.font || "" };
    const inSize = new Map();                                // a slide's letters can be larger than those of the others
    const papersIn = (points) => { if (!inSize.has(points)) inSize.set(points, papersOf(t.ids, points)); return inSize.get(points); };
    const pages = [];
    // A list that just fits on its one slide stays there. So does one that the person has made fit there: closer lines, or columns,
    // show only in how high its box is.
    const head = looks(first).head * LINE;
    const dense = () => (had.shrinks ? Infinity : had.grows ? timesOf(first) : 1);
    const { height: free, ...line } = room(first, 6);
    const fitsIn = (times) => listPages(papersIn(body), { ...line, height: (free + head) * times - head }, look).length === 1;
    const isOne = papersIn(body).length > 0 && (fitsIn(1) || (recs.length === 1 && fitsIn(Math.max(1, dense()))));
    for (let k = 0, done = 0; k < recs.length || done < t.ids.length; k++) {
      const [rec] = recs[k] || [];
      const rest = papersIn(rec ? looks(rec).body : body).slice(done);
      pages.push(isOne || !rest.length ? rest : listPages(rest, rec ? room(rec) : after, look)[0]);
      done += pages[k].length;
    }
    // Without moveTo a slide can only be added at the end, where it goes on with the last list of the file; not with papers cited in
    // between, which have no list yet: they would come into this one. A box put low on its slide, or beside it, isn't one to go on from.
    const isEnd = () => last === Math.max(...lists.map((x) => x.slide)) && (talks.length < 2 || talks[talks.length - 1].lists.length > 0);
    const can = !size.isGuess && (has("1.8") || isEnd()) && room(first).height >= 5 * body * LINE;
    const lacks = can ? pages.length - recs.length : 0;
    const [end] = recs[recs.length - 1];
    if (pages.length > recs.length) {                        // the last slide there is gets the rest, in its own letters
      pages.splice(recs.length - 1, Infinity, papersIn(looks(end).body).slice(pages.slice(0, recs.length - 1).flat().length));
    }
    const isLong = !can && !size.isGuess && !looks(end).had.shrinks && !isOne
      && (listHeight(pages[recs.length - 1], { width: end.shape.width, font: had.font }, look) + looks(end).head * LINE) / (looks(end).had.grows ? Math.max(1, timesOf(end)) : 1)
        > size.height - end.shape.top + body * LINE;
    return { first, last, lacks, isLong, boxes: recs.flatMap((xs, k) => xs.map((rec) => ({ rec, page: pages[k], sizes: looks(rec).had, body: looks(rec).body }))) };
  });
}

// What Refresh does to a slide style's box: see writeFoot. `was`: its text now. In points: `more`: how much higher the text gets,
// `tall`: how high the box has to be then, `extra`: by how much the person's changes had made it higher or lower (below 0) before.
function footWork(f, { slideStyle, items, add = [], options, said }) {
  const { style, foot } = slideStyle;
  const was = f.range.text;
  const look = { width: f.shape.width, size: f.font.size || style.foot.size, font: f.font.name || "" };
  const ids = [...new Set([...footIds(f.read), ...add])];
  const w = writeFoot(was, f.read, { add, entry: footEntries(ids, items, foot, look), scripts: options.scripts, said });
  const high = (t) => (t ? t.split(/\r\n|[\r\n\v]/).reduce((n, l) => n + lineCount(l, roomIn(look.width), look), 0) : 0) * look.size * LINE;
  const rows = f.read.rows.flatMap((r) => {
    const then = w.rows.find((x) => x.from === r.from);      // none: an empty row, or the same line a second time
    if (!then) return [];
    const typed = r.parts.map((p) => (p.id ? p.text : p.own)).join("");
    return [r.parts.length > 1 && high(then.text) < high(typed) ? then.text : typed];      // with words beside it a title is cut shorter
  });
  const left = high([...rows, ...f.read.dropped.map((d) => d.text)].join("\n"));
  return { ...w, was, more: high(w.text) - high(was), tall: high(w.text) + 7.2, extra: was.trim() ? high(was) - left : 0 };
}

// `from`: its upper edge before.
function notePlace(w, { top, low }, from) {
  const tag = placeTag(w.place ? { low: w.place.low, tops: [from, ...w.place.tops] } : { low, tops: [from] }, top, low);
  if (w.raw[PLACE] === tag) return;
  w.shape.tags.add(PLACE, tag);
  w.raw[PLACE] = tag;
}

// Only boxes that nobody has moved keep their `place`. One of these has the upper edge that the last Refresh gave it, or its lower
// one (about there, if words were typed into it: then the person may have put it back). An edge from before that says so only after an
// Undo that stopped between text and place: then the new lines have no italics, which are written last. Else the person wants it there.
async function findPlaces(context, feet, workOn) {
  const older = [];
  feet.filter((f) => f.place).forEach((f) => {
    const { shape: { top, height }, place } = f;
    const w = workOn(f);
    if (isInPlace({ tops: [place.tops[0]] }, top) || Math.abs(top + height - place.low) < (w.extra > 1 ? 7 : 1)) return;
    if (isInPlace(place, top)) older.push({ f, range: f.range, runs: w.edits.length ? [] : w.runs, only: true }); else f.place = null;
  });
  let plain = [];
  try { plain = (await wrongLooks(context, older)).map((x) => x.job); } catch { /* fonts can't be read there */ }
  older.filter((job) => !plain.includes(job)).forEach(({ f }) => { f.place = null; });
}

// Boxes that PowerPoint has fitted, as far as that matters here. `hasSunk`: one that it has made longer downward, over the date, with a
// line the person typed, or because an Undo has stopped between a box's text and its place. Nobody has moved it, so its lower edge goes
// back. `dense`: of one that is higher than the slide by the reckoning, how many times as high: more than 1 with closer lines, or in columns.
async function findFitted(context, all, size) {
  const sunk = all.filter(({ f }) => f.place && f.shape.top > Math.max(0, f.place.low - f.shape.height) + 7);
  const tall = all.filter(({ w }) => w.tall > size.height);
  if (!sunk.length && !tall.length) return;
  const fits = ({ f }) => f.shape.textFrame.autoSizeSetting === FITS;
  const shrinks = ({ f }) => f.shape.textFrame.autoSizeSetting === SHRINKS;
  try {
    [...sunk, ...tall].forEach(({ f }) => f.shape.textFrame.load("autoSizeSetting"));
    await context.sync();
    sunk.filter(fits).forEach(({ f }) => { f.hasSunk = true; });
    tall.filter(fits).forEach(({ f, w }) => { f.dense = (w.tall - w.more) / f.shape.height; });
    tall.filter(shrinks).forEach(({ f }) => { f.dense = Infinity; });
  } catch { /* they stay */ }
}

// Nobody can read lines that run off the slide.
const tooTall = (w, size, dense = 1) => (w.text && !size.isGuess && w.tall / Math.max(1, dense) > size.height ? [{ kind: "tall", ids: [] }] : []);

// The changes that take markers out of a text, each with a space beside it: the one before, or the one behind where a line starts.
function withSpaces(text, edits) {
  const isSpace = (i) => /[ \u00A0]/.test(text[i] || "");
  let start = 0;                                             // up to here the line's markers are gone
  return edits.slice().sort((a, b) => a.index - b.index).map((e) => {
    if (e.text) return e;
    const end = e.index + e.length;
    if (e.index === start || /[\r\n\v]/.test(text[e.index - 1])) {
      start = end + (isSpace(end) ? 1 : 0);
      return { ...e, length: start - e.index };
    }
    return isSpace(e.index - 1) ? { ...e, index: e.index - 1, length: e.length + 1 } : e;
  }).reverse();
}

// How much of the smaller of two boxes lies on the other, 0 to 1.
function overlap(a, b) {
  const side = (from, long) => Math.max(0, Math.min(a[from] + a[long], b[from] + b[long]) - Math.max(a[from], b[from]));
  return (side("left", "width") * side("top", "height")) / Math.max(1, Math.min(a.width * a.height, b.width * b.height));
}

// Where a box at the foot is once it is `more` points higher: its lower edge stays, or goes back to where the last Refresh had it.
const landing = ({ shape: { left, top, width, height }, place }, more) => {
  const high = Math.max(1, height + more);
  return { left, width, top: (place ? place.low : top + height) - high, height: high };
};

// The upper edge of what stands at the foot of a slide already, where the box would go: the date, a picture.
function edgeAt(shapes, at, size) {
  const low = shapes.filter((s) => /^(Placeholder|Image|TextBox|Group)$/.test(s.type) && s.top >= size.height * 0.85 && s.top < at.top + at.height
    && s.left < at.left + at.width && s.left + s.width > at.left);
  return low.length ? Math.min(...low.map((s) => s.top)) : Infinity;
}

// Writes the boxes at the foot of one slide (the open one, on the web), and gives those whose looks are to be seen to.
// `lines`: gets the lines of the new ones. A box that goes, because another has its papers now, goes last.
async function writeFeet(context, feet, slide, { slideStyle, items, options, size, said, lines, stays, tell }) {
  const jobs = [];
  const goes = (f) => !f.fresh && !f.text;
  for (const f of [...feet.filter((x) => !goes(x)), ...feet.filter(goes)]) {
    let w = f;
    if (f.fresh) {                                           // made first: only then its font is known, and where to cut a title
      const { style } = slideStyle;
      const at = footPlace(style, size, 1, edgeAt(f.around, footPlace(style, size, 1), size));
      const shape = slide.shapes.addTextBox("\u00A0", at);
      shape.name = FOOT_NAME;
      const range = shape.textFrame.textRange;
      range.font.size = style.foot.size;
      shape.tags.add(SOURCES, "[]");
      range.load("text");
      range.font.load("size,name");
      shape.load("top,height,width");
      await context.sync();
      const box = { shape, range, font: range.font, lines: [], read: readFoot(range.text, []), raw: {} };
      w = { ...box, ...footWork(box, { slideStyle, items, add: f.add, options, said }) };
      w.goal = footTag(w.lines);
      notePlace(w, { top: shape.top, low: shape.top + shape.height }, shape.top);        // with the text: an Undo may stop right after it
      w.place = parsePlace(w.raw[PLACE]);
      lines.push(...w.lines);
      tell(tooTall(w, size));
    }
    if (!w.text) {                                           // a second box with the same lines: is the person typing in it by now?
      w.range.load("text");
      await context.sync();
      if (w.range.text === w.was) { w.shape.delete(); await context.sync(); } else stays();
      continue;
    }
    const { top, height } = w.shape;
    const { place } = w;
    // Of a box without letters PowerPoint may not know a part, nor the size of what comes in.
    w.edits.forEach((e) => { (w.was ? w.range.getSubstring(e.index, e.length) : w.range).text = e.text; });
    if (!w.was) w.range.font.size = w.font.size || slideStyle.style.foot.size;
    if (w.goal !== w.raw[SOURCES]) w.shape.tags.add(SOURCES, w.goal);
    notePlace(w, { top, low: place ? place.low : top + height }, top);                       // for an Undo that stops right after the text
    await context.sync();
    // The lower edge stays, whether PowerPoint has fitted the box or not. In a box that fits its text, what the person typed or deleted
    // has moved it: then it goes back to where the last Refresh had it (`place`), and never below the slide. Of a box that the person
    // has put somewhere else only what they typed is known, such as an Enter at the end.
    const edge = size.isGuess || top >= size.height ? Infinity : size.height;
    const isTight = (points) => w.tall > points * 1.07 + 2;
    let at = { top, low: top + height };
    if (Math.abs(w.more) > 1 || w.extra > 1 || isTight(height) || at.low > edge || (place && Math.abs(at.low - place.low) >= 1)) {
      const { textFrame } = w.shape;
      w.shape.load("top,height");
      textFrame.load("autoSizeSetting");
      await context.sync();
      const isFitted = Math.abs(w.shape.height - height) >= 1;
      const fits = isFitted || textFrame.autoSizeSetting === FITS;
      const needs = isTight(height + w.more) ? w.tall : w.more > 0 ? Math.max(height, Math.min(height + w.more, w.tall)) : height + w.more;
      // A box that fits its text and is as high as before: either PowerPoint is late with it, or a line less is only so by the reckoning.
      const isRight = isFitted || (fits && (Math.abs(w.more) < 1 || Math.abs(w.shape.height - w.tall) < Math.abs(needs - w.tall) + 7));
      const now = isRight ? w.shape.height : fits ? needs : Math.min(needs, edge);
      const low = fits && place ? place.low : at.low - (fits ? Math.max(0, w.extra) : 0);
      const want = Math.max(0, Math.min(low, edge) - now);
      const isLow = Math.abs(w.shape.height - now) >= 1;
      const isOff = Math.abs(w.shape.top - want) >= 1;
      at = { top: isOff ? want : w.shape.top, low: Math.min(low, edge) };
      if (isOff) { w.shape.top = want; notePlace(w, at, top); await context.sync(); }       // one at a time: see office-js #6183
      if (isLow) { w.shape.height = now; await context.sync(); }
    }
    notePlace(w, at, top);                                   // with the next sync
    if (!w.onlyPlace) jobs.push({ shape: w.shape, range: w.range, runs: w.runs });
  }
  return jobs;
}

// A presentation from before 0.3.0 can carry the person's own remarks on its references: they are taken out, first of
// all, whatever else Refresh finds to do.
async function dropRemarks(context, carried) {
  if (carried.isNullObject) return;
  let items;
  try { items = JSON.parse(carried.value); } catch { return; }
  const clean = JSON.stringify(itemsForDocument(items));
  if (clean === JSON.stringify(items)) return;
  context.presentation.tags.add(TAGS.ITEMS, clean);
  await context.sync();
}

// The letter sizes of each list: {head, body, bold}, null where there is none or it's mixed.
async function listSizes(context, lists) {
  const parts = lists.map((x) => {
    const [head, body] = [[0, HEADING.length], [HEADING.length + 1, 1]].map(([start, length]) => {
      if (x.range.text.length < start + length) return null;
      const { font } = x.range.getSubstring(start, length);
      font.load("size,bold,name");
      return font;
    });
    const frame = x.shape.textFrame;
    frame.load("autoSizeSetting");
    return { head, body, frame };
  });
  try {
    await context.sync();
    return parts.map(({ head, body, frame }) => ({ head: head && head.size, body: body && body.size, bold: Boolean(head && head.bold),
      font: ((body || head) && (body || head).name) || "", grows: frame.autoSizeSetting === FITS,
      shrinks: frame.autoSizeSetting === SHRINKS }));
  } catch { return lists.map(() => ({ head: null, body: null, bold: false })); }
}

// The look a list's heading still has to get: bold, and half as large again as the entries. Once (tag REFLIST is "1"
// until then), so what the person makes of it later stays; a heading they already changed is left as it is. Nothing but the word in
// plain letters as small as a list's: an Undo has taken the rest, and maybe not the tag.
function headingLook(tag, { head, body, bold }, { size }) {
  if (tag !== "1" && !(head && !body && !bold && head <= size)) return null;
  const own = bold || (head && body && head !== body);
  return { look: own ? 0 : Math.round((body || head || 12) * 1.5) };
}

// Writes a list. Letters take the look of those they replace, so the entries replace the entries and the heading stays.
function writeList({ range, text, heading, size }) {
  const had = range.text;
  const same = had.slice(0, HEADING.length) === HEADING;
  const from = HEADING.length + (/^(\r\n|[\r\n\v])/.exec(had.slice(HEADING.length)) || [""])[0].length;
  if (!same) range.text = text;
  else if (from > HEADING.length && had.length > from && text.length > HEADING.length) {
    range.getSubstring(from, had.length - from).text = text.slice(HEADING.length + 1);
  } else {
    const last = HEADING.length - 1;                          // with the heading's last letter: see boxWork
    range.getSubstring(last, had.length - last).text = text.slice(last);
    if (!heading && size.head && text.length > HEADING.length) {       // the entries came out like the heading
      const { font } = range.getSubstring(HEADING.length, text.length - HEADING.length);
      font.size = Math.round(size.head / 1.5);
    }
  }
}

// The text of every marker in the deck, as a function of its reference IDs.
function markerTexts(found, order, number, authorYear) {
  if (!authorYear) return (ids) => markerText(ids.map((id) => number[id]));
  const clusters = new Map(found.flatMap((f) => f.marks.map((m) => [m.ids.join("\n"), m.ids])));
  const texts = authorYear.cite([...clusters.values()], order);
  const byIds = new Map([...clusters.keys()].map((k, i) => [k, texts[i]]));
  return (ids) => byIds.get(ids.join("\n")) ?? null;
}

// Markers, links and tags of the text boxes of one slide (the open one, on the web). Returns how many links were set.
async function writeBoxes(context, boxes) {
  if (!boxes.length) return 0;
  for (const b of boxes.filter((x) => x.unlink.length)) {     // links that had spread over other words
    try {
      const now = b.range.hyperlinks;
      now.load("items/address");
      await context.sync();
      b.unlink.forEach((at) => { if (now.items[at]) now.items[at].delete(); });
      await context.sync();
    } catch { /* they stay linked */ }
  }
  const writeTags = (b) => {                                 // what isn't there yet
    const tags = tagValues(b.after, b.others);
    for (const key of Object.keys(tags)) {
      if ((b.raw[key] ?? null) === tags[key]) continue;
      if (tags[key] === null) b.shape.tags.delete(key); else b.shape.tags.add(key, tags[key]);
      b.raw[key] = tags[key] ?? undefined;
    }
  };
  for (const b of boxes) for (const e of b.texts) b.range.getSubstring(e.index, e.length).text = e.text;
  boxes.forEach(writeTags);                                  // together with the texts, so no stop comes in between
  await context.sync();

  // Links: a click on a marker opens its paper. If one can't be set, numbering works anyway.
  let linked = 0;
  try {
    for (const b of boxes.filter((x) => x.links.length)) {
      for (const l of b.links) b.range.getSubstring(l.index, l.length).setHyperlink({ address: l.address, screenTip: LINK_TIP });
      await context.sync();
      b.links.forEach((l) => { b.after[l.n].address = l.address; });
      linked += b.links.length;
    }
  } catch { /* no links there */ }

  boxes.forEach(writeTags);                                  // the addresses, with the next sync
  return linked;
}

function addFooter(slide, footer, size) {
  const height = 8 + 13 * footer.count;
  const box = slide.shapes.addTextBox(footer.text, {
    left: 24, top: Math.max(0, size.height - height - 6), width: size.width - 48, height,
  });
  box.name = "Florilegium references";
  box.textFrame.textRange.font.size = 9;
  box.textFrame.textRange.font.color = "#595959";
  box.tags.add(TAGS.FOOTER, "1");
  return box;
}

const MARGIN = 30;                                           // points that stay free below a list
// Where the box of a new slide's list goes. `like`: the first box of the list that goes on there.
const listPlace = (size, like = null) => {
  const { left, top, width } = like ? like.shape : { left: 40, top: 30, width: size.width - 80 };
  return { left, top, width, height: size.height - top - MARGIN };
};

// A slide for a list, returns its ID. `behind`: the index of the slide it goes behind (null: at the end); `like`: a list whose
// place and size it takes over; `more`: the key (talksOf) of the list that goes on here.
async function addListSlide(context, { behind = null, like = null, size, more = null, body = 12 }) {
  const { slides } = context.presentation;
  slides.load("items/id");
  await context.sync();
  const had = slides.items.map((s) => s.id);
  let layout;                                                // of the slide it goes behind: talks put together have their own masters
  for (const from of [() => slides.items[behind ?? had.length - 1].slideMaster, () => context.presentation.slideMasters.getItemAt(0)]) {
    try {
      const master = from();
      const { layouts } = master;
      master.load("id");
      layouts.load("items/id,items/name");
      await context.sync();
      const pick = layouts.items.find((l) => /^blank$/i.test(l.name)) || layouts.items.find((l) => /title only/i.test(l.name));
      if (pick) { layout = { layoutId: pick.id, slideMasterId: master.id }; break; }
    } catch { /* the next one */ }
  }
  if (layout) slides.add(layout); else slides.add();
  await context.sync();
  const added = async () => {
    slides.load("items/id");
    await context.sync();
    return slides.items.find((s) => !had.includes(s.id));
  };
  let slide = null;
  try {
    slide = await added();
    if (has("1.8") && behind !== null && behind < had.length - 1) slide.moveTo(behind + 1);
    await context.sync();
    if (onTheWeb()) await openSlide(context, slide.id);
    slide.tags.add(TAGS.REFSLIDE, more ? `2:${more}` : "1");
    const box = slide.shapes.addTextBox(HEADING, listPlace(size, like));
    box.name = "Florilegium reference list";
    box.textFrame.textRange.font.size = body;
    box.tags.add(TAGS.REFLIST, "1");
    await context.sync();
  } catch (err) {                                            // no empty slide stays behind, if PowerPoint still answers
    try { (slide || await added()).delete(); await context.sync(); } catch { /* it does */ }
    throw err;
  }
  try {                                                      // nor an empty place for a title
    slide.shapes.load("items/type");
    await context.sync();
    const places = slide.shapes.items.filter((s) => s.type === "Placeholder");
    places.forEach((s) => s.textFrame.load("hasText"));
    if (places.length) await context.sync();
    places.filter((s) => !s.textFrame.hasText).forEach((s) => s.delete());
    if (places.length) await context.sync();
  } catch { /* it stays */ }
  return slide.id;
}

// A References slide (filled by Refresh): at the end, or behind the open slide if there is one already. That one is the
// list of the talk up to there then. A blank layout is used if the deck has one.
export async function addReferencesSlide({ body = 12 } = {}) {
  const id = await PowerPoint.run(async (context) => {
    const { slides, lists } = await collect(context);
    const size = await slideSize(context);
    let behind = null;
    if (lists.length) {
      const open = await openSlideId(context);
      behind = slides.items.findIndex((s) => s.id === open);
      if (behind < 0) throw new Error("Click the last slide of the talk that the new References slide is for first.");
      const taken = (i) => lists.some((x) => x.slide === i);
      if (taken(behind) || taken(behind + 1)) {
        throw new Error("This talk already has a References slide. For a list of its own, click the last slide of another talk first.");
      }
      if (behind < slides.items.length - 1 && !has("1.8")) {
        throw new Error("This PowerPoint can only add a slide at the end. Click the last slide first.");
      }
    }
    return addListSlide(context, { behind, size, body });
  });
  if (!onTheWeb()) await select(id).catch(() => {});         // there it is open already; the person sees where the list is
}

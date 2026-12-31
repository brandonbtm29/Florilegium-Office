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
import { SOURCES, footTag, parseFoot, readFoot, writeFoot, footIds } from "../shared/foot.js?v=0.8.0";
import { talksOf, talkAt, numbersOf } from "../shared/talks.js?v=0.8.0";
import { lineCount } from "../shared/fit.js?v=0.8.0";
import { LINE, footEntries, footPlace, listPapers, listPages, listText, roomIn } from "./slide-styles.js?v=0.8.0";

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
    const slide = await openSlideId(context);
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
  } catch { /* older PowerPoint: assume 16:9 */ }
  return { width: 960, height: 540 };
}

// Every cited ID in the deck, from the shape tags and the links, and with a slide style from the lines at the foot too.
export async function citedIds({ atFoot = false } = {}) {
  const found = await PowerPoint.run((context) => collect(context, atFoot));
  return planCitations(found, atFoot ? {} : null).order;
}

const LINK_TIP = "Florilegium citation";
const HEADING = "References";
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
  await context.sync();
  const recs = await allShapes(context, slides);
  recs.forEach((r) => {
    Object.assign(r, stored(r.shape));
    r.tagged = TAGS.CITES in r.raw;
    r.foot = TAGS.FOOTER in r.raw;
    r.list = TAGS.REFLIST in r.raw;
    r.sources = atFoot && SOURCES in r.raw;
    if (r.tagged || r.foot || r.list || r.sources) { r.range = r.shape.textFrame.textRange; r.range.load("text"); }
    if (r.sources) { r.lines = parseFoot(r.raw[SOURCES]); r.font = r.range.font; r.font.load("size,name"); }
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
      texts.forEach((r) => { r.range = r.frame.textRange; r.range.load("text"); });
      await read(recs.filter((r) => r.range && !r.foot && !r.list && !r.sources));
    } catch {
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
  // Boxes with a slide style's citations in a presentation that has another style: slides from another file, for example.
  const strange = atFoot ? [] : recs.filter((r) => parseFoot(r.raw[SOURCES]).length);
  // Slides that Refresh made for a list that goes on (tag REFSLIDE "2").
  const more = slides.items.flatMap((s, i) => (s.tags.items.some((t) => t.key === TAGS.REFSLIDE && t.value === "2") ? [i] : []));
  return { slides, recs, boxes, lists, feet, more, strange };
}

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
        if (z.color) font.color = z.color;
      });
      await context.sync();
    } catch { /* all lines in one size, then */ }
  }
  try {
    const wrong = await wrongLooks(context, jobs);
    // Off before on: PowerPoint may drop one of superscript and subscript when the other is set.
    [false, true].forEach((on) => wrong.filter((w) => w.on === on).forEach((w) => { w.font[w.look] = on; }));
    if (wrong.length) await context.sync();
    const still = wrong.length ? new Set((await wrongLooks(context, jobs)).map((w) => w.job)) : new Set();
    // "?" marks a try that reads back wrong. After two of those the box is left alone until its text changes, so a
    // PowerPoint that can't do it, or can't tell, isn't asked on every Refresh.
    jobs.forEach((j) => j.shape.tags.add(TAGS.FORMAT, signature(j.runs) + (still.has(j) ? (j.tried ? "??" : "?") : "")));
  } catch { /* the words are right; only their look isn't */ }
}

// ------------------------------------------------------------------ changing a slide that isn't open
// PowerPoint for the web (Dec 2026) draws a change to a text box of another slide on the open slide, in the box with
// the same ID (IDs repeat on every slide), and a later edit can save it there. So there, a slide is opened before
// anything on it is changed. Desktop PowerPoint changes the right slide either way.
export const timing = { settle: 400, wait: 100, tries: 30 };       // ms, ms, times
const pause = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

function onTheWeb() {
  const web = Office.PlatformType ? Office.PlatformType.OfficeOnline : "OfficeOnline";
  return Office.context.platform === web;
}

async function openSlideId(context) {
  const sel = context.presentation.getSelectedSlides();
  sel.load("items/id");
  await context.sync();
  return sel.items.length ? sel.items[0].id : null;
}

async function openSlide(context, id) {
  if (await openSlideId(context) === id) return;
  context.presentation.setSelectedSlides([id]);
  await context.sync();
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
//                  its citations; `add`: IDs to cite on the open slide
export async function refresh({ items, footerEntries, listEntries, numeric, links = true, authorYear = null, fill = null,
  slideStyle = null, add = [] }) {
  return PowerPoint.run(async (context) => {
    const cited = context.presentation.tags.getItemOrNullObject(TAGS.CITED);
    cited.load("value");
    const carried = context.presentation.tags.getItemOrNullObject(TAGS.ITEMS);
    carried.load("value");
    let deck = await collect(context, Boolean(slideStyle));
    await dropRemarks(context, carried);
    const size = await slideSize(context);
    const target = slideStyle && add.length ? await openSlideId(context) : null;        // a new citation goes on the open slide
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
    let talks = talksOf(perSlide, deck.lists.map((x) => x.slide), deck.more);
    let lists = await planLists(context, deck, talks, { papersOf, look, size });
    const short = lists.filter((l) => l.lacks);
    if (short.length) {
      if (web) start = await openSlideId(context);
      for (const l of short.reverse()) {                     // the last talk first, so the others keep their places
        for (let n = 0; n < l.lacks; n++) await addListSlide(context, { behind: l.last + n, like: l.first, size, more: true });
      }
      deck = await collect(context, Boolean(slideStyle));
      ({ found, perSlide, order } = plan());
      talks = talksOf(perSlide, deck.lists.map((x) => x.slide), deck.more);
      lists = await planLists(context, deck, talks, { papersOf, look, size });
    }
    const { slides, recs, boxes, feet } = deck;

    // What each slide needs.
    const work = new Map();
    const need = (i) => {
      if (!work.has(i)) work.set(i, { boxes: [], feet: [], lists: [], looks: [], repairs: [] });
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
    const check = (rec, runs) => {
      const [was, now] = [rec.raw[TAGS.FORMAT], signature(runs)];
      if (was === now + "??") return;
      looksToCheck.push({ slide: rec.slide, shape: rec.shape, range: rec.range, runs, only: was === now, tried: was === now + "?" });
    };

    // A slide style's boxes: the lines in them are the citations.
    if (slideStyle) {
      const at = citingSlide(deck, target, add);
      const adds = {};                                       // by slide: what its box still has to get
      const put = (i, ids) => { adds[i] = [...(adds[i] || []), ...ids]; };
      if (at >= 0) put(at, add);
      // Markers go out of the text, and their papers to the foot. Those that can't be told apart stay.
      boxes.forEach((b, i) => {
        const w = boxWork(b, found[i], () => "", null);
        const texts = w.texts.map((e) => (/[ \u00A0]/.test(b.text[e.index - 1] || "") ? { ...e, index: e.index - 1, length: e.length + 1 }
          : !e.index && b.text[e.length] === " " ? { ...e, length: e.length + 1 } : e));
        need(b.slide).boxes.push({ ...b, ...w, texts, links: [], after: [], others: [] });
        const ids = found[i].marks.flatMap((m) => m.ids);
        need(b.slide).repairs.push(...foundIn(b, found[i], w, ids.length ? [{ kind: "moved", ids }] : []));
        put(b.slide, ids);
      });
      const firsts = new Map();
      feet.forEach((f) => { if (!firsts.has(f.slide)) firsts.set(f.slide, f); });
      // A box pasted right over the slide's own becomes part of it.
      const over = feet.filter((f) => firsts.get(f.slide) !== f && overlap(f.shape, firsts.get(f.slide).shape) > 0.5
        && f.read.rows.every((r) => r.parts.every((p) => p.id || !p.own.trim())));
      over.forEach((f) => { put(f.slide, footIds(f.read)); need(f.slide).feet.push({ ...f, was: f.range.text, text: "", edits: [] }); });
      feet.filter((f) => !over.includes(f)).forEach((f) => {
        const w = footWork(f, { slideStyle, items, add: firsts.get(f.slide) === f ? adds[f.slide] || [] : [], options });
        const goal = footTag(w.lines, w.text);     // a box with only the person's words stays the slide's box
        if (w.edits.length || !w.text || f.raw[SOURCES] !== goal) need(f.slide).feet.push({ ...f, ...w, goal });
        else check(f, w.runs);
        if (w.repairs.length) need(f.slide).repairs.push(...w.repairs.map((r) => ({ ...r, foot: true, slide: f.slide + 1 })));
      });
      Object.keys(adds).map(Number).filter((i) => adds[i].length && !firsts.has(i)).forEach((i) => need(i).feet.push({ fresh: true, add: adds[i] }));
    }

    const fEntries = new Map();                              // by talk: the letter after a year is the talk's own
    const entriesOf = (t) => { if (!fEntries.has(t)) fEntries.set(t, footerEntries(t.ids)); return fEntries.get(t); };
    slides.items.forEach((_s, i) => {
      const old = recs.filter((x) => x.slide === i && x.foot);
      const talk = talkAt(talks, i);
      const lines = perSlide[i] && !slideStyle ? referenceLines(perSlide[i], entriesOf(talk), place(talk.ids)) : [];
      if (!old.length && !lines.length) return;
      const footer = flatten(lines, options);
      if (old.length === 1 && lines.length && sameText(old[0].range.text, footer.text)) { check(old[0], footer.runs); return; }
      Object.assign(need(i), { oldFooters: old, footer: { ...footer, count: lines.length } });
    });
    const spare = [];                                        // slides Refresh made for a list that is shorter now
    for (const l of lists) {
      l.boxes.forEach(({ rec: x, page, sizes: had, body }) => {
        if (!page.length && x.slide !== l.first.slide && deck.more.includes(x.slide) && recs.filter((r) => r.slide === x.slide).length === 1) {
          spare.push(x.slide);
          return;
        }
        const t = listText(page, { size: body, gap: look.gap }, options);
        const [move, text] = [HEADING.length + 1, t.text ? `${HEADING}\n${t.text}` : HEADING];
        const runs = t.runs.map((r) => ({ ...r, start: r.start + move }));       // the heading has its own look, once
        const small = t.sizes.map((r) => ({ ...r, start: r.start + move }));
        const heading = headingLook(x.raw[TAGS.REFLIST], had);
        if (!sameText(x.range.text, text)) need(x.slide).lists.push({ ...x, text, runs, sizes: small, heading, size: had });
        else if (heading) need(x.slide).looks.push({ shape: x.shape, range: x.range, runs, sizes: small, heading });
        else check(x, runs);
      });
    }
    try {
      new Set((await wrongLooks(context, looksToCheck)).map((w) => w.job)).forEach((job) => need(job.slide).looks.push(job));
    } catch { /* fonts can't be read there */ }

    // One slide at a time; the open one first, so often no other has to be opened. A slide that only has something to
    // report isn't opened.
    const writes = (i) => { const w = work.get(i); return w.boxes.length || w.feet.length || w.footer || w.lists.length || w.looks.length; };
    if (web && !start && [...work.keys()].some(writes)) start = await openSlideId(context);
    const isStart = (i) => (slides.items[i].id === start ? 0 : 1);
    let linked = 0;
    const changedMeanwhile = [];
    const repairs = [];
    for (const i of [...work.keys()].sort((x, y) => isStart(x) - isStart(y) || x - y)) {
      const w = work.get(i);
      if (!writes(i)) { repairs.push(...w.repairs); continue; }
      if (web) {
        try { await openSlide(context, slides.items[i].id); } catch (err) { throw Object.assign(err, { repairs }); }
      }
      const same = [...w.boxes.map((b) => [b.range, b.text]), ...w.looks.map((x) => [x.range, x.range.text]),
        ...w.feet.filter((f) => !f.fresh).map((f) => [f.range, f.was])];
      same.forEach(([range]) => range.load("text"));
      w.lists.forEach((x) => x.range.load("text"));
      await context.sync();
      if (same.some(([range, text]) => range.text !== text)) { changedMeanwhile.push(i + 1); continue; }

      linked += await writeBoxes(context, w.boxes);
      const looks = w.looks.slice();
      looks.push(...await writeFeet(context, w.feet, slides.items[i], { slideStyle, items, options, size }));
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
      repairs.push(...w.repairs);
    }
    spare.forEach((i) => slides.items[i].delete());
    await context.sync();
    if (web && start && !spare.some((i) => slides.items[i].id === start) && await openSlideId(context) !== start) {
      context.presentation.setSelectedSlides([start]);
      await context.sync();
    }

    // References that left the deck in a way no text box can tell, such as a deleted slide.
    const before = cited.isNullObject ? [] : parseList(cited.value);
    const told = new Set(repairs.filter((r) => r.kind === "dropped").flatMap((r) => r.ids));
    const gone = before.filter((id) => !order.includes(id) && !told.has(id));
    if (JSON.stringify(before) !== JSON.stringify(order)) {
      context.presentation.tags.add(TAGS.CITED, JSON.stringify(order));
      await context.sync();
    }
    return { references: order.length, slides: Object.keys(perSlide).length, missing: order.filter((id) => !items[id]),
      cited: order, linked, changedMeanwhile, hasList: lists.length > 0, lists: lists.length, numbered: !authorYear,
      unlisted: lists.length > 1 ? unlisted(talks[talks.length - 1], perSlide) : null, already, gone,
      strange: [...new Set(deck.strange.map((r) => r.slide + 1))],
      repairs: repairs.sort((x, y) => x.slide - y.slide) };
  });
}

// What is cited behind the last of several lists: {references, from, to} (slides from 1), or null.
function unlisted(talk, perSlide) {
  if (talk.lists.length || !talk.ids.length) return null;
  const slides = Object.keys(perSlide).map(Number).filter((s) => s >= talk.from);
  return { references: talk.ids.length, from: Math.min(...slides) + 1, to: Math.max(...slides) + 1 };
}

// Who is cited where: {found: planDeck's work for each box, perSlide, order}. `cite`: for a slide style, {add, at}: the papers
// to add and the index of the slide they go on; `already`: those of them that stand there.
function planCitations({ recs, boxes, feet }, cite) {
  const { boxes: found, perSlide: marked, order: numbered } = planDeck(boxes);
  if (!cite) return { found, perSlide: marked, order: numbered, already: [] };
  const { add = [], at = -1 } = cite;
  const perSlide = {};
  // A line pasted where there was no box makes a text box without our tag: known by its text, if it has nothing else in it.
  const known = feet.flatMap((f) => f.lines);
  const shortest = Math.min(...known.map((l) => l.text.length));
  recs.filter((r) => r.range && !r.sources && !r.list && !r.foot && !r.tagged && r.range.text.length >= shortest).forEach((r) => {
    const { rows } = readFoot(r.range.text, [], known);
    if (!rows.every((row) => row.parts.some((p) => p.id) || !row.parts.some((p) => p.own.trim())) || !footIds({ rows }).length) return;
    Object.assign(r, { sources: true, lines: [], font: { size: null, name: "" } });
    feet.push(r);
  });
  const put = (slide, ids) => { if (ids.length) perSlide[slide] = [...new Set([...(perSlide[slide] || []), ...ids])]; };
  feet.forEach((f) => {
    f.read = readFoot(f.range.text, f.lines, feet.filter((o) => o !== f).flatMap((o) => o.lines));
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
  if (lists.some((x) => x.slide === at)) throw new Error("This is a References slide. Click the slide that the paper belongs to first.");
  return at;
}

// What goes in every list: [{first, last, lacks, boxes: [{rec, page, sizes, body}]}], one for each talk that has a list.
// `lacks`: how many slides are missing for it; `last`: the slide they go behind.
async function planLists(context, { slides, lists }, talks, { papersOf, look, size }) {
  if (!lists.length) return [];
  const sizes = await listSizes(context, lists);
  return talks.filter((t) => t.lists.length).map((t) => {
    const recs = t.lists.map((s) => lists.filter((x) => x.slide === s));
    const [first] = recs[0];
    const last = t.lists[t.lists.length - 1];
    const looks = (x) => {
      const had = sizes[lists.indexOf(x)];
      const heading = headingLook(x.raw[TAGS.REFLIST], had);
      const body = had.body || (had.head && (heading ? had.head : Math.round(had.head / 1.5))) || look.size;
      return { had, body, head: (heading && heading.look) || had.head || Math.round(body * 1.5) };
    };
    const { body } = looks(first);
    const room = (x) => {
      const { had, head } = looks(x);
      // A box that fits its text is as high as that; the slide says how high it may be.
      const height = had.grows ? size.height - x.shape.top - 30 : Math.min(x.shape.height, size.height - x.shape.top);
      return { width: x.shape.width, height: height - head * LINE, font: had.font || "" };
    };
    let rest = papersOf(t.ids, body);
    const pages = [];
    for (let k = 0; k < recs.length || rest.length; k++) {
      const page = rest.length ? listPages(rest, room((recs[k] || recs[0])[0]), look)[0] : [];
      pages.push(page);
      rest = rest.slice(page.length);
    }
    // Without moveTo a slide can only be added at the end, where it goes on with the last list of the file.
    const can = has("1.8") || last === Math.max(...lists.map((x) => x.slide));
    const lacks = can ? pages.length - recs.length : 0;
    if (pages.length > recs.length) pages.splice(recs.length - 1, Infinity, pages.slice(recs.length - 1).flat());
    return { first, last, lacks, boxes: recs.flatMap((xs, k) => xs.map((rec) => ({ rec, page: pages[k], sizes: looks(rec).had, body: looks(rec).body }))) };
  });
}

// What Refresh does to a slide style's box: see writeFoot. `was`: its text now; `more`: how many lines it gains.
function footWork(f, { slideStyle, items, add = [], options }) {
  const { style, foot } = slideStyle;
  const was = f.range.text;
  const look = { width: f.shape.width, size: f.font.size || style.foot.size, font: f.font.name || "" };
  const ids = [...new Set([...footIds(f.read), ...add])];
  const w = writeFoot(was, f.read, { add, entry: footEntries(ids, items, foot, look), scripts: options.scripts });
  const high = (t) => (t ? t.split(/\r\n|[\r\n\v]/).reduce((n, l) => n + lineCount(l, roomIn(look.width), look), 0) : 0);
  return { ...w, was, more: (high(w.text) - high(was)) * look.size * LINE };
}

// How much of the smaller of two shapes lies over the other, from 0 to 1.
function overlap(a, b) {
  const side = (from, long) => Math.max(0, Math.min(a[from] + a[long], b[from] + b[long]) - Math.max(a[from], b[from]));
  return (side("left", "width") * side("top", "height")) / Math.max(1, Math.min(a.width * a.height, b.width * b.height));
}

// Writes the boxes at the foot of one slide (the open one, on the web), and gives those whose looks are to be seen to.
async function writeFeet(context, feet, slide, { slideStyle, items, options, size }) {
  const jobs = [];
  for (const f of feet) {
    let w = f;
    if (f.fresh) {                                           // made first: only then its font is known, and where to cut a title
      const { style } = slideStyle;
      const at = footPlace(style, size, 1);
      const shape = slide.shapes.addTextBox("\u00A0", at);
      shape.name = "Florilegium sources";
      const range = shape.textFrame.textRange;
      range.font.size = style.foot.size;
      shape.tags.add(SOURCES, "[]");
      range.load("text");
      range.font.load("size,name");
      shape.load("top,height,width");
      await context.sync();
      const box = { shape, range, font: range.font, lines: [], read: readFoot(range.text, []), raw: {} };
      w = { ...box, ...footWork(box, { slideStyle, items, add: f.add, options }) };
      w.goal = footTag(w.lines);
    }
    if (!w.text) { w.shape.delete(); await context.sync(); continue; }
    const { top, height } = w.shape;
    w.edits.forEach((e) => { w.range.getSubstring(e.index, e.length).text = e.text; });
    if (w.goal !== w.raw[SOURCES]) w.shape.tags.add(SOURCES, w.goal);
    await context.sync();
    if (Math.abs(w.more) > 1) {                              // the lower edge stays, whether PowerPoint has fitted the box or not
      w.shape.load("top,height");
      await context.sync();
      const now = Math.abs(w.shape.height - height) < 1 ? height + w.more : w.shape.height;
      const want = Math.max(0, top + height - now);
      if (Math.abs(w.shape.height - now) >= 1) w.shape.height = now;
      if (Math.abs(w.shape.top - want) >= 1) w.shape.top = want;
      await context.sync();
    }
    jobs.push({ shape: w.shape, range: w.range, runs: w.runs });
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
      font: ((body || head) && (body || head).name) || "", grows: frame.autoSizeSetting === "AutoSizeShapeToFitText" }));
  } catch { return lists.map(() => ({ head: null, body: null, bold: false })); }
}

// The look a list's heading still has to get: bold, and half as large again as the entries. Once (tag REFLIST is "1"
// until then), so what the person makes of it later stays; a heading they already changed is left as it is.
function headingLook(tag, { head, body, bold }) {
  if (tag !== "1") return null;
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
  for (const b of boxes) for (const e of b.texts) b.range.getSubstring(e.index, e.length).text = e.text;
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

  for (const b of boxes) {
    const tags = tagValues(b.after, b.others);
    for (const key of Object.keys(tags)) {
      if ((b.raw[key] ?? null) === tags[key]) continue;
      if (tags[key] === null) b.shape.tags.delete(key); else b.shape.tags.add(key, tags[key]);
    }
  }
  return linked;                                             // the tags go with the next sync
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

// A slide for a list. `behind`: the index of the slide it goes behind (null: at the end); `like`: a list whose place and
// size it takes over; `more`: the list of the slide before goes on here.
async function addListSlide(context, { behind = null, like = null, size, more = false, body = 12 }) {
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
  slides.load("items/id");
  await context.sync();
  const slide = slides.items.find((s) => !had.includes(s.id));
  if (has("1.8") && behind !== null && behind < had.length - 1) slide.moveTo(behind + 1);
  await context.sync();
  if (onTheWeb()) {
    try { await openSlide(context, slide.id); } catch (err) { slide.delete(); await context.sync(); throw err; }
  }
  slide.tags.add(TAGS.REFSLIDE, more ? "2" : "1");
  const at = like ? { left: like.shape.left, top: like.shape.top, width: like.shape.width, height: size.height - like.shape.top - 30 }
    : { left: 40, top: 30, width: size.width - 80, height: size.height - 60 };
  const box = slide.shapes.addTextBox(HEADING, at);
  box.name = "Florilegium reference list";
  box.textFrame.textRange.font.size = body;
  box.tags.add(TAGS.REFLIST, "1");
  await context.sync();
}

// A References slide (filled by Refresh): at the end, or behind the open slide if there is one already. That one is the
// list of the talk up to there then. A blank layout is used if the deck has one.
export async function addReferencesSlide({ body = 12 } = {}) {
  await PowerPoint.run(async (context) => {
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
    await addListSlide(context, { behind, size, body });
  });
}

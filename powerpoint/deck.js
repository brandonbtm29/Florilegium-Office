// Reads and changes the open presentation (PowerPoint JavaScript API, plus the older Common API for typing at
// the cursor). The rules about what a citation is and how numbers are given live in shared/citations.js.
//
// What the PowerPoint check (Nov 2026, Mac and Windows) found, and this file relies on:
// - The PowerPoint API can't see a plain cursor: getSelectedTextRange() reports the word around it, and setting
//   its text replaces that word. setSelectedDataAsync (Common API) types at the real cursor, so markers go in that
//   way and are found by comparing the text box before and after.
// - Shape IDs repeat across slides; slide IDs don't. Footers are found by their tag, never by ID.
// - Tags hold at least 1 MB, survive saving, reopening and the other computer, and are copied with a slide.

import { TAGS, findMarkers, parseClusters, insertCluster, numberDeck, linkFor, numberedLines } from "../shared/citations.js?v=0.2.0";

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

export function supported() {
  const req = Office.context.requirements;
  return ["1.3", "1.4", "1.5"].every((v) => req.isSetSupported("PowerPointApi", v));
}

// ------------------------------------------------------------------ data the deck carries
export async function readDeckData() {
  return PowerPoint.run(async (context) => {
    const t = context.presentation.tags;
    const tags = {};
    for (const key of [TAGS.ITEMS, TAGS.STYLE, TAGS.LOCALE]) {
      tags[key] = t.getItemOrNullObject(key);
      tags[key].load("value");
    }
    await context.sync();
    const parse = (key, fallback) => {
      if (tags[key].isNullObject) return fallback;
      try { return JSON.parse(tags[key].value); } catch { return fallback; }
    };
    return { items: parse(TAGS.ITEMS, {}), style: parse(TAGS.STYLE, null), locale: parse(TAGS.LOCALE, null) };
  });
}

export async function writeDeckData({ items, style, locale } = {}) {
  await PowerPoint.run(async (context) => {
    const t = context.presentation.tags;
    if (items !== undefined) t.add(TAGS.ITEMS, JSON.stringify(items));
    if (style !== undefined) t.add(TAGS.STYLE, JSON.stringify(style));
    if (locale !== undefined) t.add(TAGS.LOCALE, JSON.stringify(locale || null));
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

// A citation of `ids` at the cursor, as "[?]" until the next Refresh.
export async function insertCitation(ids) {
  const where = await insertAtCursor("[?]");
  await PowerPoint.run(async (context) => {
    const { shape, all } = await selectedBox(context);
    const tag = shape.tags.getItemOrNullObject(TAGS.CITES);
    tag.load("value");
    await context.sync();
    const k = findMarkers(all.text.slice(0, where)).length;
    const clusters = insertCluster(parseClusters(tag.isNullObject ? "" : tag.value), k, ids);
    shape.tags.add(TAGS.CITES, JSON.stringify(clusters));
    await context.sync();
  });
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

// Every cited ID in the deck, from the shape tags (to fetch what the deck is missing).
export async function citedIds() {
  const { boxes } = await PowerPoint.run(collect);
  return [...new Set(boxes.flatMap((b) => b.clusters.flat()))];
}

async function collect(context) {
  const slides = context.presentation.slides;
  slides.load("items/id");
  await context.sync();
  const lists = slides.items.map((s) => {
    s.tags.load("items/key");
    const sh = s.shapes;
    sh.load("items/id,items/name,items/top,items/left");
    return sh;
  });
  await context.sync();
  const recs = [];
  lists.forEach((sl, i) => sl.items.forEach((shape) => {
    const cites = shape.tags.getItemOrNullObject(TAGS.CITES); cites.load("value");
    const foot = shape.tags.getItemOrNullObject(TAGS.FOOTER); foot.load("value");
    const list = shape.tags.getItemOrNullObject(TAGS.REFLIST); list.load("value");
    recs.push({ slide: i, shape, cites, foot, list });
  }));
  await context.sync();
  const cited = recs.filter((r) => !r.cites.isNullObject);
  cited.forEach((r) => { r.range = r.shape.textFrame.textRange; r.range.load("text"); });
  await context.sync();
  const boxes = cited.map((r) => ({ slide: r.slide, top: r.shape.top, left: r.shape.left, text: r.range.text,
    clusters: parseClusters(r.cites.value), range: r.range, name: r.shape.name }));
  const refSlides = slides.items.map((s, i) => (s.tags.items.some((t) => t.key === TAGS.REFSLIDE) ? i : -1))
    .filter((i) => i >= 0);
  return { slides, recs, boxes, refSlides };
}

// Number every marker, rebuild each slide's footer and the References slide.
// `footerEntries(ids)` and `listEntries(ids)` give each reference's text by ID; `numeric` says the list style
// numbers its own entries (that number is replaced by the deck's).
export async function refresh({ items, footerEntries, listEntries, numeric, links = true }) {
  return PowerPoint.run(async (context) => {
    const { slides, recs, boxes } = await collect(context);
    const size = await slideSize(context);
    const r = numberDeck(boxes);

    for (const e of r.edits) boxes[e.box].range.getSubstring(e.index, e.length).text = e.text;
    await context.sync();

    // Links: a click on a marker opens its paper. Not every PowerPoint has setHyperlink; numbering works anyway.
    let linked = 0;
    if (links) try {
      for (const e of r.edits) {
        const sub = boxes[e.box].range.getSubstring(e.index, e.text.length);
        if (typeof sub.setHyperlink !== "function") break;
        sub.setHyperlink({ address: linkFor(e.ids, items), screenTip: "Florilegium citation" });
        linked += 1;
      }
      await context.sync();
    } catch { linked = 0; }

    // Footers: remove the old ones (found by tag), add one per slide with citations.
    recs.filter((x) => !x.foot.isNullObject).forEach((x) => x.shape.delete());
    const fEntries = footerEntries(r.order);
    for (const key of Object.keys(r.perSlide)) {
      const lines = numberedLines(r.perSlide[key], r.number, fEntries);
      const height = 8 + 13 * lines.length;
      const box = slides.items[Number(key)].shapes.addTextBox(lines.join("\n"), {
        left: 24, top: Math.max(0, size.height - height - 6), width: size.width - 48, height,
      });
      box.name = "Florilegium references";
      box.textFrame.textRange.font.size = 9;
      box.textFrame.textRange.font.color = "#595959";
      box.tags.add(TAGS.FOOTER, "1");
    }

    // The References slide's list, in the deck's style.
    const listText = "References\n" + numberedLines(r.order, r.number, listEntries(r.order), { numeric }).join("\n");
    const lists = recs.filter((x) => !x.list.isNullObject);
    lists.forEach((x) => { x.shape.textFrame.textRange.text = r.order.length ? listText : "References"; });
    await context.sync();

    const missing = r.order.filter((id) => !items[id]);
    return { references: r.order.length, slides: Object.keys(r.perSlide).length, mismatches: r.mismatches.map((m) => ({
      ...m, slide: m.slide + 1, name: boxes[m.box].name })), missing, linked, hasList: lists.length > 0 };
  });
}

// A References slide at the end (filled by Refresh). A blank layout is used if the deck has one.
export async function addReferencesSlide() {
  await PowerPoint.run(async (context) => {
    const { refSlides } = await collect(context);
    if (refSlides.length) throw new Error("This presentation already has a References slide.");
    let layoutId;
    try {
      const layouts = context.presentation.slideMasters.getItemAt(0).layouts;
      layouts.load("items/id,items/name");
      await context.sync();
      const pick = layouts.items.find((l) => /^blank$/i.test(l.name)) || layouts.items.find((l) => /title only/i.test(l.name));
      layoutId = pick && pick.id;
    } catch { layoutId = undefined; }
    if (layoutId) context.presentation.slides.add({ layoutId }); else context.presentation.slides.add();
    await context.sync();
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();
    const size = await slideSize(context);
    const last = slides.items[slides.items.length - 1];
    last.tags.add(TAGS.REFSLIDE, "1");
    const box = last.shapes.addTextBox("References", { left: 40, top: 30, width: size.width - 80, height: size.height - 60 });
    box.name = "Florilegium reference list";
    box.textFrame.textRange.font.size = 12;
    box.tags.add(TAGS.REFLIST, "1");
    await context.sync();
  });
}

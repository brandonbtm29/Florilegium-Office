// What PowerPoint's buttons do: cite, refresh, change the style. The presentation (deck.js), Florilegium and the add-in's own
// files come in from outside. The panel (taskpane.js) and the tab without one (host.js) both work with this.

import { makeFormatter, withSuffixes } from "../shared/cite.js?v=0.6.0";
import { styleInfo, markersOf } from "../shared/citations.js?v=0.6.0";
import { itemForDocument } from "../shared/private.js?v=0.6.0";
import { repairLines, statusLine } from "./messages.js?v=0.6.0";

const SAMPLE = { type: "article-journal", title: "Sample", issued: { "date-parts": [[2020]] },
  author: [{ family: "Kim", given: "J." }, { family: "Lee", given: "M." }, { family: "Park", given: "S." }] };

// "numbers" or "author-year". A presentation from before 0.3.0 doesn't say: it has numbers.
export const markersIn = (data) => (data.markers === "author-year" && data.style && markersOf(data.style.xml) === "author-year"
  ? "author-year" : "numbers");

// `fetchText(path)`: a file of the add-in; `links()`: whether citations link to the papers.
// refresh() and what ends with it return {data, status: {text, problem}, repairs: [{text, problem}]}.
export function createDeckSession({ deck, library, fetchText, links = () => true }) {
  let base = null;                                     // Florilegium's address while it is connected
  const files = new Map();
  const formatters = new Map();

  const file = (path) => {
    if (!files.has(path)) files.set(path, fetchText(path).catch((err) => { files.delete(path); throw err; }));
    return files.get(path);
  };
  const localesFor = async (locale) => ({ "en-US": await file("../vendor/locales-en-US.xml?v=0.6.0"),
    ...(locale && locale.lang && locale.xml ? { [locale.lang]: locale.xml } : {}) });
  async function formatter(key, xml, locale) {
    const k = `${key}|${locale ? locale.lang : ""}|${xml.length}`;
    if (!formatters.has(k)) formatters.set(k, makeFormatter(xml, { locales: await localesFor(locale) }));
    return formatters.get(k);
  }

  async function styleData(id) {
    const s = await library.style(base, id);
    const info = styleInfo(s.xml);
    const style = { id: s.id, title: s.title || info.title, format: s.format || info.format, xml: s.xml,
      default_locale: s.default_locale || info.default_locale };
    let locale = null;
    const lang = style.default_locale;
    if (lang && lang !== "en-US") {
      try { locale = await library.locale(base, lang); } catch { locale = null; }
    }
    return { style, locale };
  }

  async function refresh(data) {
    data = data || await deck.readDeckData();
    const { items } = data;
    const short = await formatter("slide-short", await file("../styles/slide-short.csl?v=0.6.0"), null);
    const list = data.style ? await formatter(data.style.id, data.style.xml, data.locale) : short;
    const byName = markersIn(data) === "author-year";
    let r;
    try {
      r = await deck.refresh({
        items,
        footerEntries: (ids) => short.rich(ids, byName ? withSuffixes(ids, items, list.suffixes(ids, items)) : items),
        listEntries: (ids) => list.rich(ids, items),
        numeric: data.style ? (data.style.format === "numeric" || styleInfo(data.style.xml).numeric) : false,
        links: links(),
        authorYear: byName ? { cite: (clusters, ids) => list.cite(clusters, ids, items), order: (ids) => list.order(ids, items) } : null,
        // References the file doesn't carry yet, such as those of a slide from another presentation.
        fill: base ? async (ids) => (await library.items(base, ids)).items : null,
      });
    } catch (err) {                                    // stopped halfway: say what it had already changed
      if (err && err.repairs && err.repairs.length) err.lines = repairLines({ repairs: err.repairs }, items);
      throw err;
    }
    return { data, status: statusLine(r), repairs: repairLines(r, items) };
  }

  async function insert(ids) {
    const data = await deck.readDeckData();
    const need = ids.filter((id) => !data.items[id]);
    if (need.length) {
      const r = await library.items(base, need);
      r.items.forEach((it) => { data.items[it.id] = itemForDocument(it); });
      if (r.missing && r.missing.length) throw new Error("Florilegium couldn't find some of these references.");
    }
    if (!data.style) {
      Object.assign(data, await styleData((await library.styles(base)).default));
      data.markers = markersOf(data.style.xml);
    }
    await deck.writeDeckData(data);
    const place = await deck.insertCitation(ids, { items: data.items, links: links() });
    const done = await refresh(data);
    await deck.cursorAfter(place);
    return done;
  }

  async function changeStyle(id) {
    const data = await deck.readDeckData();
    const could = data.style && markersOf(data.style.xml) === "author-year";
    Object.assign(data, await styleData(id));
    // The style decides, except that numbers chosen with one author-year style stay with the next.
    const own = markersOf(data.style.xml);
    if (own === "numbers" || !could) data.markers = own;
    await deck.writeDeckData(data);
    return refresh(data);
  }

  async function changeMarkers(value) {
    const data = await deck.readDeckData();
    if (!data.style) return null;
    data.markers = value;
    await deck.writeDeckData({ markers: value });
    return refresh(data);
  }

  async function addReferences() {
    await deck.addReferencesSlide();
    return refresh();
  }

  // How the presentation cites, and how it could: {can, value, example}.
  async function markers(data) {
    const can = Boolean(data.style) && markersOf(data.style.xml) === "author-year";
    let example = "(Kim et al., 2020)";
    if (can) {                                         // the style's own way of citing
      try {
        example = (await formatter(data.style.id, data.style.xml, data.locale)).cite([["S"]], ["S"], { S: SAMPLE })[0] || example;
      } catch { /* the usual example will do */ }
    }
    return { can, value: markersIn(data), example };
  }

  return { connect: (address) => { base = address; }, insert, refresh, changeStyle, changeMarkers, addReferences, markers };
}

// What PowerPoint's buttons do: cite, refresh, change the style. The presentation (deck.js), Florilegium and the add-in's own
// files come in from outside. The panel (taskpane.js) and the tab without one (host.js) both work with this.

import { makeFormatter, withSuffixes } from "../shared/cite.js?v=0.8.0";
import { styleInfo, markersOf } from "../shared/citations.js?v=0.8.0";
import { itemForDocument } from "../shared/private.js?v=0.8.0";
import { newsLines, repairLines, statusLine } from "./messages.js?v=0.8.0";
import { SLIDE_STYLES, slideStyle } from "./slide-styles.js?v=0.8.0";

const SAMPLE = { type: "article-journal", title: "Sample", issued: { "date-parts": [[2020]] },
  author: [{ family: "Kim", given: "J." }, { family: "Lee", given: "M." }, { family: "Park", given: "S." }] };

// "numbers" or "author-year". A presentation from before 0.3.0 doesn't say: it has numbers.
export const markersIn = (data) => (data.markers === "author-year" && data.style && markersOf(data.style.xml) === "author-year"
  ? "author-year" : "numbers");

const NO_WAY_BACK = "This presentation's citations are the lines at the foot of its slides, and the add-in can't tell where in the text they belong. For a " +
  "style with citations in the text, delete those lines, choose the style, then cite the papers again.";

// The slide style (slide-styles.js) a presentation has, or null. One with a citation style (CSL) has markers in the text.
export const slideStyleOf = (data) => (data && data.style && data.style.foot ? slideStyle(data.style.id) : null);

// `fetchText(path)`: a file of the add-in; `links()`: whether citations link to the papers.
// refresh() and what ends with it return {data, status: {text, problem}, repairs: [{text, problem}], news: [text]}. `news`: what
// there is to know only for a person who asks for an Update, `already`: the papers to insert stand on that slide.
export function createDeckSession({ deck, library, fetchText, links = () => true }) {
  let base = null;                                     // Florilegium's address while it is connected
  const files = new Map();
  const formatters = new Map();

  const file = (path) => {
    if (!files.has(path)) files.set(path, fetchText(path).catch((err) => { files.delete(path); throw err; }));
    return files.get(path);
  };
  const localesFor = async (locale) => ({ "en-US": await file("../vendor/locales-en-US.xml?v=0.8.0"),
    ...(locale && locale.lang && locale.xml ? { [locale.lang]: locale.xml } : {}) });
  async function formatter(key, xml, locale) {
    const k = `${key}|${locale ? locale.lang : ""}|${xml.length}`;
    if (!formatters.has(k)) formatters.set(k, makeFormatter(xml, { locales: await localesFor(locale) }));
    return formatters.get(k);
  }

  async function styleData(id) {
    const own = slideStyle(id);
    if (own) {                                         // its files are the add-in's, so Florilegium isn't needed
      const [xml, foot] = await Promise.all([own.list, own.foot].map((part) => file(part.csl)));
      const info = styleInfo(xml);
      return { style: { id, title: own.title, format: info.format, xml, foot, default_locale: info.default_locale }, locale: null };
    }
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

  async function refresh(data, add = [], on = null) {
    data = data || await deck.readDeckData();
    // Slides with lines at the foot, copied into a new file: they bring no style, but it's clear which one they need.
    if (!data.style && (await citedAtFoot()).length && await citesAtFoot(data)) {
      await takeUsual(data);
      await deck.writeDeckData(data);
    }
    const { items } = data;
    const short = await formatter("slide-short", await file("../styles/slide-short.csl?v=0.8.0"), null);
    const list = data.style ? await formatter(data.style.id, data.style.xml, data.locale) : short;
    const own = slideStyleOf(data);
    const byName = Boolean(own) || markersIn(data) === "author-year";
    let r;
    try {
      r = await deck.refresh({
        items,
        footerEntries: (ids) => short.rich(ids, byName ? withSuffixes(ids, items, list.suffixes(ids, items)) : items),
        listEntries: (ids) => list.rich(ids, items),
        numeric: data.style ? (data.style.format === "numeric" || styleInfo(data.style.xml).numeric) : false,
        links: links(),
        slideStyle: own ? { style: own, foot: await formatter(`${data.style.id}|foot`, data.style.foot, null) } : null,
        add,
        on,
        authorYear: byName ? { cite: (clusters, ids) => list.cite(clusters, ids, items), order: (ids) => list.order(ids, items) } : null,
        // References the file doesn't carry yet, such as those of a slide from another presentation.
        fill: base ? async (ids) => (await library.items(base, ids)).items : null,
      });
    } catch (err) {                                    // stopped halfway: say what it had already changed
      if (err && err.repairs && err.repairs.length) err.lines = repairLines({ repairs: err.repairs }, items);
      throw err;
    }
    return { data, status: statusLine(r), repairs: repairLines(r, items), news: newsLines(r), missed: r.missed,
      already: add.length > 0 && add.every((id) => r.already.includes(id)) };
  }

  async function insert(ids) {
    const data = await deck.readDeckData();
    const need = ids.filter((id) => !data.items[id]);
    if (need.length) {
      const r = await library.items(base, need);
      r.items.forEach((it) => { data.items[it.id] = itemForDocument(it); });
      if (r.missing && r.missing.length) throw new Error("Florilegium couldn't find some of these references.");
    }
    if (!data.style) await takeUsual(data, await citesAtFoot(data) ? null : (await library.styles(base)).default);
    await deck.writeDeckData(data);
    if (slideStyleOf(data)) {
      const repairs = [];                              // of all tries, and told whatever becomes of the last
      const tell = (lines = []) => repairs.push(...lines.filter((l) => !repairs.some((o) => o.text === l.text)));
      try {
        for (let n = 0, on = null; n < 3; n++) {       // again, if the person was just typing in the box
          const done = await refresh(data, ids, on);
          tell(done.repairs);
          if (!done.missed) return { ...done, repairs };
          on = done.missed;
        }
        tell((await refresh(data)).repairs);           // the lists without the paper
        throw new Error("The slide changed while the paper went in, so it isn't cited. Insert it again.");
      } catch (err) {
        tell(err.lines);
        throw Object.assign(err, { lines: repairs });
      }
    }
    const place = await deck.insertCitation(ids, { items: data.items, links: links() });
    const done = await refresh(data);
    await deck.cursorAfter(place);
    return done;
  }

  async function takeUsual(data, id) {
    Object.assign(data, await styleData(id || SLIDE_STYLES[0].id));
    data.markers = markersOf(data.style.xml);
  }
  const citedAtFoot = () => deck.citedIds({ atFoot: true });

  // Whether the next citation goes to the foot of its slide. A presentation without a style gets the usual slide style, unless
  // there are markers in its text already (slides from another file): those would go.
  async function citesAtFoot(data) {
    return data.style ? Boolean(slideStyleOf(data)) : !(await deck.citedIds()).length;
  }

  // How many papers are cited with markers in the text, if a change to this style takes them out of it: nobody could put
  // them back later, because the lines at the foot don't say which words they belong to.
  async function losesMarkers(id) {
    if (!slideStyle(id) || slideStyleOf(await deck.readDeckData())) return 0;
    return (await deck.citedIds()).length;
  }

  async function changeStyle(id) {
    const data = await deck.readDeckData();
    if (slideStyleOf(data) && !slideStyle(id) && (await citedAtFoot()).length) throw new Error(NO_WAY_BACK);
    const could = data.style && markersOf(data.style.xml) === "author-year";
    Object.assign(data, await styleData(id));
    // The style decides, except that numbers chosen with one author-year style stay with the next.
    const own = markersOf(data.style.xml);
    if (own === "numbers" || !could) data.markers = own;
    await deck.writeDeckData(data);
    const done = await refresh(data);
    return { ...done, repairs: done.repairs.filter((l) => !l.moved) };                  // that is what the person has just chosen
  }

  async function changeMarkers(value) {
    const data = await deck.readDeckData();
    if (!data.style) return null;
    if (slideStyleOf(data)) {
      throw new Error((await citedAtFoot()).length ? NO_WAY_BACK
        : "With this presentation's style nothing stands in the text. For numbers, or author and year, choose another citation style first.");
    }
    data.markers = value;
    await deck.writeDeckData({ markers: value });
    return refresh(data);
  }

  async function addReferences() {
    const data = await deck.readDeckData();
    const own = await citesAtFoot(data) ? slideStyleOf(data) || SLIDE_STYLES[0] : null;
    await deck.addReferencesSlide(own ? { body: own.list.size } : {});
    return refresh(data);
  }

  // How the presentation cites in the text, and how it could: {can, value, example}. "none": a slide style has nothing there.
  async function markers(data) {
    if (slideStyleOf(data)) return { can: false, value: "none", example: "" };
    const can = Boolean(data.style) && markersOf(data.style.xml) === "author-year";
    let example = "(Kim et al., 2020)";
    if (can) {                                         // the style's own way of citing
      try {
        example = (await formatter(data.style.id, data.style.xml, data.locale)).cite([["S"]], ["S"], { S: SAMPLE })[0] || example;
      } catch { /* the usual example will do */ }
    }
    return { can, value: markersIn(data), example };
  }

  return { connect: (address) => { base = address; }, insert, refresh, changeStyle, citesAtFoot, losesMarkers, changeMarkers, addReferences, markers };
}

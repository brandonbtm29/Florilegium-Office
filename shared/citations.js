// What a citation in a slide is, and how a deck's citations are numbered. No Office here, so it can be tested.
// markers.js finds the citations again after hand edits; cite.js formats references.
//
// A marker is the text in a slide: "[?]" before its first Refresh, then "[1]", "[1, 3]" or "[2–4]", or the style's own
// "(Kim et al., 2020)" in a deck that cites by author and year.
// Each text box with markers has a shape tag (CITES) holding its citations in reading order: one list of
// reference IDs per marker ("clusters"). Refresh numbers references by first use, slide by slide, and writes the
// numbers into the markers.

import { asPieces, plain, tidy, withoutStart } from "./rich.js?v=0.8.0";

export const TAGS = {
  CITES: "FLOR_CITES",        // shape: the clusters of this text box, in reading order (JSON)
  LINKS: "FLOR_LINKS",        // shape: the link each marker was given, in reading order (JSON), so it isn't set again
  TEXTS: "FLOR_TEXTS",        // shape: {texts: the text each marker was given, in reading order (null: not known),
                              //   others: [[text, nth]] what looks like a marker and isn't} (JSON)
  FORMAT: "FLOR_FORMAT",      // shape: a footer or list whose italics and bold are in place (rich.js, signature)
  FOOTER: "FLOR_FOOTER",      // shape: a slide's reference footer (made by Refresh)
  REFLIST: "FLOR_REFLIST",    // shape: the list on the References slide ("2": its heading has had its look)
  REFSLIDE: "FLOR_REFSLIDE",  // slide: the References slide
  ITEMS: "FLOR_ITEMS",        // presentation: CSL-JSON of every cited reference, by ID (JSON)
  STYLE: "FLOR_STYLE",        // presentation: {id, title, format, xml, default_locale} (JSON)
  LOCALE: "FLOR_LOCALE",      // presentation: {lang, xml} when the style isn't in US English (JSON)
  MARKERS: "FLOR_MARKERS",    // presentation: "numbers" or "author-year" (none: numbers, as before 0.3.0)
  CITED: "FLOR_CITED",        // presentation: the reference IDs cited at the last Refresh (JSON)
  TALKS: "FLOR_TALKS",        // presentation: "1" once it has several lists, each for its own talk (until 0.8.0 each had all papers)
};

// "[?]", "[12]", "[1, 3]", "[2–4]", "[1,2-3]". Nothing else in square brackets counts.
const MARKER = /\[(?:\?|\d+(?:\s*[,–-]\s*\d+)*)\]/g;

export function findMarkers(text) {
  const out = [];
  for (const m of String(text || "").matchAll(MARKER)) out.push({ index: m.index, length: m[0].length, text: m[0] });
  return out;
}

// A shape's CITES tag. Older decks (the PowerPoint check) stored one ID per marker; those become one-ID clusters.
export function parseClusters(value) {
  if (!value) return [];
  let raw;
  try { raw = JSON.parse(value); } catch { return []; }
  if (!Array.isArray(raw)) return [];
  return raw.map((c) => (Array.isArray(c) ? c.map(String) : [String(c)])).filter((c) => c.length);
}

// A new cluster goes where its marker went: after the markers that come before it in the text.
export function insertCluster(clusters, markersBefore, ids) {
  const out = clusters.slice();
  out.splice(Math.max(0, Math.min(markersBefore, out.length)), 0, [...new Set(ids)]);
  return out;
}

// "[1]", "[1, 3]", "[2–4]", "[1, 3–5]". Runs of three or more become ranges, as most numbered styles do.
export function markerText(numbers) {
  const ns = [...new Set(numbers.filter((n) => Number.isInteger(n) && n > 0))].sort((a, b) => a - b);
  if (!ns.length) return "[?]";
  const parts = [];
  for (let i = 0; i < ns.length;) {
    let j = i;
    while (j + 1 < ns.length && ns[j + 1] === ns[j] + 1) j++;
    if (j - i >= 2) parts.push(`${ns[i]}–${ns[j]}`);
    else for (let k = i; k <= j; k++) parts.push(String(ns[k]));
    i = j + 1;
  }
  return `[${parts.join(", ")}]`;
}

// Number a whole deck. `boxes`: text boxes with citations, each {slide, top, left, text, clusters}; slides are
// counted from 0 in the order they appear. Returns:
//   order       reference IDs by first use (reference n is order[n - 1])
//   number      {id: n}
//   perSlide    {slide: [ids cited on it, in the order they first appear there]}
//   edits       [{box, index, length, text}] marker rewrites, last one first within each box
//   mismatches  [{box, slide, markers, stored}] boxes whose marker count differs from their stored citations
export function numberDeck(boxes) {
  const sorted = boxes.map((b, i) => ({ ...b, box: i }))
    .sort((a, b) => a.slide - b.slide || a.top - b.top || a.left - b.left);
  const number = {};
  const order = [];
  const perSlide = {};
  const edits = [];
  const mismatches = [];
  for (const b of sorted) {
    const marks = findMarkers(b.text);
    if (marks.length !== b.clusters.length) {
      mismatches.push({ box: b.box, slide: b.slide, markers: marks.length, stored: b.clusters.length });
    }
    const n = Math.min(marks.length, b.clusters.length);
    const boxEdits = [];
    for (let k = 0; k < n; k++) {
      for (const id of b.clusters[k]) {
        if (!(id in number)) { order.push(id); number[id] = order.length; }
        const list = perSlide[b.slide] || (perSlide[b.slide] = []);
        if (!list.includes(id)) list.push(id);
      }
      const text = markerText(b.clusters[k].map((id) => number[id]));
      boxEdits.push({ box: b.box, index: marks[k].index, length: marks[k].length, text, ids: b.clusters[k] });
    }
    edits.push(...boxEdits.reverse());   // from the end of the text, so earlier positions stay valid
  }
  return { order, number, perSlide, edits, mismatches };
}

// What Refresh has to write in one text box. `edits`: numberDeck's edits for it; `links`: the address each marker
// should have, by its edit's position in reading order (null: no links); `had`: the addresses it was given before.
// Returns {texts: [{index, length, text}] last one first, for the text as it is now; links: [{index, length,
// address}] for the text after those edits; all: every address, to remember}. Unchanged markers aren't in it.
export function boxChanges(text, edits, links, had = []) {
  const marks = edits.slice().sort((a, b) => a.index - b.index);
  const texts = [];
  const set = [];
  let shift = 0;
  marks.forEach((e, k) => {
    const changed = text.substr(e.index, e.length) !== e.text;
    if (changed) texts.unshift({ index: e.index, length: e.length, text: e.text });
    if (links && (changed || had[k] !== links[k])) set.push({ index: e.index + shift, length: e.text.length, address: links[k] });
    shift += e.text.length - e.length;
  });
  return { texts, links: set, all: links || had };
}

// The same text, however PowerPoint gives its line breaks back.
export function sameText(a, b) {
  const plain = (s) => String(s || "").replace(/\r\n|[\r\v]/g, "\n").replace(/\n+$/, "");
  return plain(a) === plain(b);
}

// What a marker links to: the first reference's DOI (or URL), so a click opens the paper for anyone. The IDs ride
// in the fragment, which browsers never send anywhere.
export function linkFor(ids, items) {
  const tag = "#florilegium=" + ids.map(encodeURIComponent).join(",");
  for (const id of ids) {
    const it = items[id] || {};
    if (it.DOI) return "https://doi.org/" + String(it.DOI).replace(/^https?:\/\/(dx\.)?doi\.org\//i, "") + tag;
    if (it.URL && /^https?:\/\//i.test(it.URL)) return String(it.URL).split("#")[0] + tag;
  }
  return "https://brandonbtm29.github.io/Florilegium-Office/" + tag;
}

export function idsFromLink(address) {
  const m = /#florilegium=([^#]*)$/.exec(String(address || ""));
  return m ? m[1].split(",").filter(Boolean).map(decodeURIComponent) : [];
}

// Numbered lines: "[3] Kim et al., Water Res. 2020, 175, 115678". `entries` maps an ID to its formatted text.
// A numbered style already starts its entries with the number ("1. ", "(1) ", "[1]"): that is dropped, so every
// line carries the deck's own "[n]".
export function numberedLines(ids, number, entries, { numeric = false } = {}) {
  return ids.slice().sort((a, b) => number[a] - number[b]).map((id) => {
    let text = entries[id] == null ? "(not in this file: insert it again from Florilegium)" : String(entries[id]);
    text = text.replace(/\s+/g, " ").trim();
    if (numeric) text = text.replace(/^(\[\d+\]|\(\d+\)|\d+\.)\s*/, "");
    return `[${number[id]}] ${text}`;
  });
}

// The lines of a reference list, each a list of pieces (rich.js). `entries` maps an ID to its text or pieces.
// `number`: a numbered deck, so "[3] " goes in front and the style's own number is dropped. Otherwise the lines
// follow `order`, the style's own order, and stand as the style writes them.
export function referenceLines(ids, entries, { number = null, order = null, numeric = false } = {}) {
  const place = number ? (id) => number[id] : (id) => { const k = (order || []).indexOf(id); return k < 0 ? Infinity : k; };
  const sorted = ids.map((id, k) => [id, place(id), k]).sort((a, b) => (a[1] === b[1] ? a[2] - b[2] : a[1] - b[1]));
  return sorted.map(([id]) => {
    const n = number ? number[id] : 0;
    if (entries[id] == null) {
      return [{ t: `${number ? `[${n}] ` : ""}(not in this file: insert it again from Florilegium)` }];
    }
    const pieces = tidy(asPieces(entries[id]));
    if (!number) return pieces;
    const own = numeric && (new RegExp(`^(\\[${n}\\]|\\(${n}\\)|${n}[.)]?(?=\\s))\\s*`).exec(plain(pieces))
      || /^(\[\d+\]|\(\d+\)|\d+\.)\s*/.exec(plain(pieces)));
    return [{ t: `[${n}] ` }, ...(own ? withoutStart(pieces, own[0].length) : pieces)];
  });
}

// How a style cites in the text: "author-year" for one that names authors, such as APA, or "numbers". A style of
// footnotes gives numbers too: slides have no notes to put the reference in.
export function markersOf(xml) {
  const s = String(xml || "");
  if (/<style[^>]*\sclass="note"/.test(s)) return "numbers";
  const { format } = styleInfo(s);
  if (format) return ["author-date", "author", "label"].includes(format) ? "author-year" : "numbers";
  const cites = (/<citation[\s>][\s\S]*<\/citation>/.exec(s) || [""])[0];
  return !cites || cites.includes("citation-number") ? "numbers" : "author-year";
}

// A style's own language and citation format, read from its XML.
export function styleInfo(xml) {
  const s = String(xml || "");
  const format = (/citation-format="([^"]+)"/.exec(s) || [])[1] || "";
  const locale = (/<style[^>]*default-locale="([^"]+)"/.exec(s) || [])[1] || "";
  const title = ((/<title>([^<]*)<\/title>/.exec(s) || [])[1] || "").trim();
  return { format, numeric: format === "numeric", default_locale: locale, title };
}

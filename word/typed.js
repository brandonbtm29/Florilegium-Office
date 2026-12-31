// Citations as plain text, "[[flor: Kim et al. 2020 #RAB12CD34E]]", which Refresh turns into real ones. Florilegium's
// Copy as text marker makes them (library/text_marker.py there); they come in with text from notes, Google Docs or
// Markdown. No Office here, so it can be tested.
//
//   [[flor: Kim 2020 #ID; Lee 2021 #ID]]      two papers in one citation
//   [[flor: see | Kim 2020 #ID, p. 12]]       words in front, and a page (or ch., sec., fig., table, eq.)
//   [[flor: -Kim 2020 #ID]]                   without the author
//
// Only the ID counts; the name and year are for people. Anything else in brackets or braces is the person's own text: a
// marker needs "[[flor:" and an ID for every paper, and is only replaced when Florilegium knows them all.

export const START = "[[flor:";                        // what Word's search is asked for, and then the end behind it (document.js)
export const END = "]]";
const MARKER = /^\[\[flor:([^[\]\r\n]+)\]\]$/i;
export const looksRight = (text) => MARKER.test(text);
const PAPER = /^(?:([^|#]*)\|)?\s*(-?)[^|#]*#([A-Z0-9]{6,24})(?![A-Za-z0-9])\s*(?:,?\s*(.*))?$/;
const PLACE = /^(pp?|pages?|ch(?:ap(?:ter)?)?|sec(?:tion)?|fig(?:ure)?|tables?|eq(?:uation)?)\.?\s*(\S.*)$/i;
const LABELS = { p: "page", c: "chapter", s: "section", f: "figure", t: "table", e: "equation" };

// The papers a marker names: [{id, locator?, label?, prefix?, suffix?, "suppress-author"?}], or null if it isn't one.
export function parseMarker(text) {
  const m = MARKER.exec(String(text).trim());
  if (!m) return null;
  const papers = [];
  for (const part of m[1].split(";")) {
    const p = PAPER.exec(part.trim());
    if (!p) return null;
    const [, prefix, dash, id, rest] = p;
    const paper = { id };
    const place = PLACE.exec((rest || "").trim());
    if (place) { paper.locator = place[2].trim(); paper.label = LABELS[place[1][0].toLowerCase()]; }
    else if ((rest || "").trim()) paper.suffix = " " + rest.trim();
    if ((prefix || "").trim()) paper.prefix = prefix.trim();
    if (dash) paper["suppress-author"] = true;
    papers.push(paper);
  }
  return papers;
}

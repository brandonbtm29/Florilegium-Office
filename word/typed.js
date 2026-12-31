// Citations as plain text, "[[flor: Kim et al. 2020 #RAB12CD34E]]", which Refresh turns into real ones. Florilegium's
// Copy as text marker makes them (library/text_marker.py there); they come in with text from notes, Google Docs or
// Markdown. Unformatted citations are the same text, made from real ones here (unformatted.js). No Office here, so it can be
// tested.
//
//   [[flor: Kim 2020 #ID; Lee 2021 #ID]]               two papers in one citation
//   [[flor: see | Kim 2020 #ID, p. 12]]                words in front, and a page (or ch., sec., fig., table, eq., note 3)
//   [[flor: Kim 2020 #ID, p. 12 | emphasis added]]     words behind; without a page a comma does: "#ID, and others"
//   [[flor: -Kim 2020 #ID]]                            without the author
//   [[flor: Kim -2020 #ID]]                            without the year
//   [[flor: in this order: Kim 2020 #ID; Ng 2001 #ID]] the style doesn't sort them
//
// Only the ID counts; the name and year are for people. Anything else in brackets or braces is the person's own text: a
// marker needs "[[flor:" and an ID for every paper, and is only replaced when Florilegium knows them all.

export const START = "[[flor:";                        // what Word's search is asked for, and then the end behind it (document.js)
export const END = "]]";
export const MARKERS = /\[\[flor:[^[\]\r\n]+\]\]/gi;                // the same for a paragraph's text
const MARKER = /^\[\[flor:([^[\]\r\n]+)\]\]$/i;
export const looksRight = (text) => MARKER.test(text);
export const looksLike = (text) => text.toLowerCase().startsWith(START);
// Why a text that starts like a marker can't be one. `text`: up to the first "]]", or to the end of the paragraph. `holds`: something
// that isn't text is in it.
export const HOLDS = "there is a citation, a link, another field, a note or a picture in it. Move that out of the brackets";
export const whyNoMarker = (text, holds = false) => (!text.endsWith(END) || text.toLowerCase().lastIndexOf(START) > 0 ? "its ]] is missing"
  : holds ? HOLDS : /^\[\[flor:\s*\]\]$/i.test(text) ? "it names no paper"
  : `${text.lastIndexOf("[[") > 0 ? "its ]] is missing, or " : ""}there is a square bracket in it`);
// The part of such a text that is the marker's own, to name it. What stands behind it changes (numbers, what the person types), and the same
// marker would be told about again and again.
export const beginningOf = (text) => (/^\[\[flor:[^[\]\r\n]*\]{1,2}/i.exec(text) || /^\[\[flor:[^[\]#\r\n]*#[A-Z0-9]{6,24}/i.exec(text) ||
  /^\[\[flor:[^[\]\r\n]{0,30}/i.exec(text) || [text])[0].trim();
const IN_ORDER = /^\s*in this order:/i;
const PAPER = /^(?:([^|#]*)\|)?\s*(-?)([^|#]*)#([A-Z0-9]{6,24})(?![A-Za-z0-9])\s*(?:,?\s*(.*))?$/;
const NO_YEAR = /(?:^|\s)-(?:\d{4}[a-z]?|n\.\s?d\.)\s*$/;
// Where in the paper: Zotero's words for it. The first six are also known by their short forms. The others are common words
// ("note that …"), so they need a number behind them, or a colon: "paragraph: end".
const PLACE = /^(pp?|pages?|ch(?:ap(?:ter)?)?s?|sec(?:tion)?s?|fig(?:ure)?s?|tables?|eq(?:uation)?s?)(?![a-z])\.?\s*(\S.*)$/i;
const LABELS = { p: "page", c: "chapter", s: "section", f: "figure", t: "table", e: "equation" };
const MORE = ["act", "appendix", "article-locator", "book", "canon", "column", "elocation", "folio", "issue", "line", "note",
  "opus", "paragraph", "part", "rule", "scene", "sub-verbo", "sub verbo", "timestamp", "title-locator", "verse", "volume"];
const MORE_PLACES = new RegExp(`^(${MORE.join("|")})\\s+(\\S*\\d.*)$`, "i");
const EXACT_PLACE = new RegExp(`^(${[...MORE, ...Object.values(LABELS)].join("|")}):\\s*(\\S.*)$`, "i");

function place(text) {
  const exact = EXACT_PLACE.exec(text) || MORE_PLACES.exec(text);
  if (exact) return { label: exact[1].toLowerCase(), locator: exact[2].trim() };
  const m = PLACE.exec(text);
  return m && { label: LABELS[m[1][0].toLowerCase()], locator: m[2].trim() };
}

// What a marker says: {papers: [{id, locator?, label?, prefix?, suffix?, "suppress-author"?, "author-only"?}], unsorted}, or null
// if it isn't one. "author-only": false is how a citation without the year is noted (shown.js).
export function readMarker(text) {
  const m = MARKER.exec(String(text).trim());
  if (!m) return null;
  const papers = [];
  for (const part of m[1].replace(IN_ORDER, "").split(";")) {
    const p = PAPER.exec(part.trim());
    if (!p) return null;
    const [, prefix, dash, name, id, rest = ""] = p;
    const bar = rest.indexOf("|");
    const [first, behind] = bar < 0 ? [rest.trim(), ""] : [rest.slice(0, bar).trim(), rest.slice(bar + 1).trim()];
    const paper = { id };
    const where = place(first);
    if (where) { paper.locator = where.locator; paper.label = where.label; }
    const words = [where ? "" : first, behind].filter(Boolean).join(" ");
    if (words) paper.suffix = (/^[,.;:]/.test(words) ? "" : " ") + words;
    if ((prefix || "").trim()) paper.prefix = prefix.trim();
    if (dash) paper["suppress-author"] = true;
    if (NO_YEAR.test(name)) paper["author-only"] = false;
    papers.push(paper);
  }
  return { papers, unsorted: IN_ORDER.test(m[1]) };
}
export const parseMarker = (text) => { const m = readMarker(text); return m && m.papers; };

// ------------------------------------------------------------------ making one
const MEANS_SOMETHING = /[[\]{}#;|\r\n\t]+/g;
const tidy = (s) => String(s || "").replace(/<[^>]+>/g, "").replace(MEANS_SOMETHING, " ").replace(/\s+/g, " ").trim();

// "Kim et al. 2020", for people, as Florilegium writes it.
function nameOf(item, how) {
  const d = item || {};
  const people = (d.author || d.editor || []).map((n) => n.family || n.literal || n.given || "").filter(Boolean);
  let who = tidy(people.length > 2 ? `${people[0]} et al.` : people.join(" and ") || d.title || "reference").replace(/^[-\s]+/, "");
  if (who.length > 40) who = who.slice(0, 39).trimEnd() + "…";
  const year = String((((d.issued || {})["date-parts"] || [])[0] || [])[0] || "");
  const noYear = how["author-only"] === false;
  return (how["suppress-author"] ? "-" : "") + [who, noYear ? `-${year.length === 4 ? year : "n.d."}` : year].filter(Boolean).join(" ");
}
const SHORT = { page: "p. ", chapter: "ch. ", section: "sec. ", figure: "fig. ", table: "table ", equation: "eq. " };

// How a paper is cited, to compare. citeproc puts a space between the words and the paper where one belongs ("see" is the same
// as "see "), so the words here have the space they are printed with.
const HOW = ["locator", "label", "prefix", "suffix", "suppress-author", "author-only"];
const LETTER = "\\p{Script=Latin}\\p{Script=Greek}\\p{Script=Cyrillic}";
const SPACE_BEHIND = new RegExp(`(?:\\s|[${LETTER}\\d:.;!?),][ "'\u201d\u2019\u00bb]*)$`, "u");
const SPACE_BEFORE = new RegExp(`^[\\s(${LETTER}]`, "u");
function howOf(it) {
  const locator = String(it.locator || "").trim();
  const [prefix, suffix] = [String(it.prefix || ""), String(it.suffix || "")];
  return { id: it.id, locator, label: locator ? it.label || "page" : "",
    prefix: prefix.trim() && prefix.trim() + (SPACE_BEHIND.test(prefix) ? " " : ""),
    suffix: suffix.trim() && (SPACE_BEFORE.test(suffix) ? " " : "") + suffix.trim(),
    "suppress-author": Boolean(it["suppress-author"]),
    "author-only": it["author-only"] === undefined ? null : it["author-only"] };
}
const same = (a, b) => ["id", ...HOW].every((k) => a[k] === b[k]);
export const citedTheSame = (a, b) => same(howOf(a), howOf(b));

// The marker for papers: [{id, itemData?, and how it is cited}], with Florilegium's IDs. null if a marker can't say all of it:
// what it makes is read again, and has to say the same.
export function markerFor(papers, { unsorted = false } = {}) {
  const wanted = papers.map(howOf);
  const write = (named) => `[[flor: ${unsorted ? "in this order: " : ""}${papers.map((p, i) => {
    const how = wanted[i];
    const plain = how.locator && (SHORT[how.label] !== undefined ? SHORT[how.label] : `${how.label} `) + how.locator;
    const read = plain && place(plain);
    const where = read && read.label === how.label && read.locator === how.locator ? plain : `${how.label}: ${how.locator}`;
    return `${how.prefix ? how.prefix.trim() + " | " : ""}${nameOf(named ? p.itemData : {}, how)} #${p.id}` +
      `${how.locator ? `, ${where}` : ""}${how.suffix ? ` | ${how.suffix.trim()}` : ""}`;
  }).join("; ")}]]`;
  for (const named of [true, false]) {                 // a strange name could mean something in a marker
    const text = write(named);
    const back = readMarker(text);
    if (back && back.unsorted === Boolean(unsorted) && back.papers.length === papers.length &&
      back.papers.every((p, i) => same(howOf(p), wanted[i]))) return text;
  }
  return null;
}

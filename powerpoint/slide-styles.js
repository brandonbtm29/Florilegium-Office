// Citation styles made for slides. A citation style (CSL) says how a reference reads; a slide style also says what stands
// where on a slide, how large it is, and whether there are marks in the text. No Office here, so it can be tested.
//
// deck.js and session.js don't use this yet: they follow once the new Word tab is on main.

import { plain, tidy, flatten } from "../shared/rich.js?v=0.6.5";
import { widthOf, lineCount, withoutTitles, titlePlace, cutTitle } from "../shared/fit.js?v=0.6.5";

// `foot` and `list`: `csl`: the add-in's file for its lines; `size` in points. Places are parts of the slide, so they fit
// 16:9 and 4:3: `left` and `width` of its width, `bottom` (the lower edge of the box, which grows upward) of its height.
// `small`: the DOI's line in the list, in a gray that can be read on white and on black.
export const SLIDE_STYLES = [{
  id: "slide-titles",
  title: "Paper titles at the foot",
  marks: false,                                              // nothing in the text: the lines at the foot are the citations
  foot: { csl: "../styles/titles-foot.csl?v=0.6.5", size: 12, left: 0.041, width: 0.87, bottom: 0.967 },
  list: { csl: "../styles/titles-list.csl?v=0.6.5", size: 14, small: 12, smallColor: "#767676", gap: 6 },
}];
export const slideStyle = (id) => SLIDE_STYLES.find((s) => s.id === id) || null;

const INSET = 7.2;                                           // points PowerPoint leaves on each side inside a text box
const SPARE = 0.99;                                          // for what the width table gets wrong
const LINE = 1.22;                                           // the height of a line in letter sizes: Calibri's, Arial's is less
export const roomIn = (width) => (width - 2 * INSET) * SPARE;                // for a line, in a text box that wide

const GONE = "(not in this file: insert it again from Florilegium)";
const NAMELESS = [{ t: "Reference without a title" }];       // for one whose data has nothing the style prints

// The lines at the foot, as writeFoot (shared/foot.js) asks for them: a function (id, own) that gives a paper's pieces, its
// title cut where the line would be wider than the box. `ids`: the papers of this box only, `formatter`: cite.js, with the
// style's `foot.csl`; `width`: of the box in points; `size`, `font`: what it has, so ask the box first.
export function footEntries(ids, items, formatter, { width, size, font = "" }) {
  const look = { size, font };
  const room = roomIn(width);
  const rich = formatter.rich(ids, items);
  let held = null;
  return (id, own = "") => {
    if (!rich[id]) return null;
    const line = plain(rich[id]) ? tidy(rich[id]) : bare(items[id]);
    const free = own === null ? Infinity : room - widthOf(own, look);
    if (widthOf(line, look) <= free) return line;
    held = held || formatter.rich(ids, withoutTitles(items));
    const place = titlePlace(line, tidy(held[id] || []));
    return place ? cutTitle(line, place, free, look) : line;
  };
}

// Where the box at the foot goes for so many lines: {left, top, width, height} in points.
export function footPlace(style, slide, lines) {
  const { size, left, width, bottom } = style.foot;
  const height = Math.ceil(lines * size * LINE + INSET);
  return { left: Math.round(slide.width * left), top: Math.max(0, Math.round(slide.height * bottom) - height),
    width: Math.round(slide.width * width), height };
}

// Where a paper is found: its DOI, or the address of something that has no journal or book around it.
export function addressOf(item) {
  const [doi] = String((item && item.DOI) || "").match(/10\.\d{4,9}\/\S+/) || [""];        // however it was typed
  if (doi) return `doi.org/${doi}`;
  const inPrint = /^(article-(journal|magazine|newspaper)|review|book|chapter|entry-.*|paper-conference)$/;
  return item && item.URL && !inPrint.test(item.type) ? String(item.URL).trim().replace(/^https?:\/\//i, "").replace(/\/$/, "") : "";
}

const bare = (item) => (addressOf(item) ? [{ t: addressOf(item) }] : NAMELESS);

// The papers of a reference list, each with its lines: [{id, lines: [{pieces, size, color}]}]. `ids`: in the list's order;
// `entries`: their pieces by ID, or their text. `list`: a slide style's `list`; one with just a size gives what a citation
// style (CSL) writes, a line for each paper. Papers whose data is missing come last, with what `said` has for them (their
// line at the foot), so nobody takes the list for complete.
export function listPapers(ids, entries, items, { size, small = 0, smallColor }, said = {}) {
  const missing = ids.filter((id) => !entries[id]).map((id) => ({ id, lines: [{ pieces: [{ t: said[id] || GONE }], size }] }));
  return ids.filter((id) => entries[id]).map((id) => {
    if (!plain(entries[id])) return { id, lines: [{ pieces: bare(items[id]), size }] };
    const address = small ? addressOf(items[id]) : "";
    return { id, lines: [{ pieces: tidy(entries[id]), size }, ...(address ? [{ pieces: [{ t: address }], size: small, color: smallColor }] : [])] };
  }).concat(missing);
}

// About how high such papers come out in a box, in points. `gap`: the size of the small line between two of them.
export function listHeight(papers, { width, font = "" }, { gap = 0 }) {
  const room = roomIn(width);
  const high = papers.flatMap((p) => p.lines).reduce((sum, l) => sum + lineCount(l.pieces, room, { size: l.size, font }) * l.size * LINE, 0);
  return INSET + high + Math.max(0, papers.length - 1) * gap * LINE;
}

// A list that is too long for one slide goes on to the next: the papers of each slide. `box`: {width, height, font} of what
// the text may fill on every one of them, in points: down to the slide's lower margin and without the heading, not the box as
// it is, which may already be too long or grow.
export function listPages(papers, box, list) {
  const pages = [[]];
  for (const p of papers) {
    const page = pages[pages.length - 1];
    if (page.length && listHeight([...page, p], box, list) > box.height) pages.push([p]); else page.push(p);
  }
  return pages;
}

// The text of one slide's list, without its heading. PowerPoint has no space between paragraphs for add-ins, so a small line
// with a no-break space in it stands between two papers. Returns {text, runs (see flatten), sizes: [{start, length, size,
// color}] of the lines that aren't in the list's own size, each with the line break after it}.
export function listText(papers, { size, gap = 0 }, { scripts = true } = {}) {
  const lines = papers.flatMap((p, k) => (k && gap ? [{ pieces: [{ t: "\u00A0" }], size: gap }, ...p.lines] : p.lines));
  const { text, runs } = flatten(lines.map((l) => l.pieces), { scripts });
  const sizes = [];
  let start = 0;
  (text ? text.split("\n") : []).forEach((t, k) => {
    const length = t.length + (k < lines.length - 1 ? 1 : 0);
    if (lines[k].size !== size) sizes.push({ start, length, size: lines[k].size, ...(lines[k].color ? { color: lines[k].color } : {}) });
    start += length;
  });
  return { text, runs, sizes };
}

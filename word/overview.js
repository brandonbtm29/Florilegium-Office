// What the citations panel shows of a document: every citation in the order of the text, and every paper with the places it is
// cited in. It only reads. No Office here, so it can be tested.

import { ITEM_URI, namesOf } from "./zotero.js?v=0.8.0";
import { sameText } from "./richtext.js?v=0.8.0";
import { leavesOutYear } from "./shown.js?v=0.8.0";
import { createOurs, inWords, isHalfDone, readReferences } from "./plan.js?v=0.8.0";
import { readMarker } from "./typed.js?v=0.8.0";
import { onlyInList } from "./unformatted.js?v=0.8.0";

// `p`: a paper of the overview. Without an author its line is only the year, which names no paper.
export const hasAuthor = (p) => /\p{L}/u.test(p.line);

const PLACES = { page: "p.", chapter: "ch.", section: "sec.", figure: "fig.", table: "table", equation: "eq." };
const placeOf = (it) => (it.locator ? `${PLACES[it.label || "page"] || it.label} ${it.locator}` : "");
// "Kim 2020; Lee 2021, p. 3" of "[[flor: Kim 2020 #ID; Lee 2021 #ID, p. 3]]".
const wordsOf = (marker) => marker.replace(/^\[\[flor:\s*|\s*\]\]$/gi, "").replace(/\s*#[A-Z0-9]{6,24}(?![A-Za-z0-9])/g, "");
// What a text marker calls a paper: "Kim 2020" of "-Kim 2020 #ID". All there is to go by while Florilegium is closed.
const nameIn = (marker, id) => ((new RegExp(`([^;|#]*)#${id}`).exec(marker.replace(/^\[\[flor:(\s*in this order:)?/i, "")) || [])[1] || "")
  .replace(/(^|\s)-/g, "$1").trim();

// The Florilegium IDs of the papers that text markers name.
export const markedIds = (markers) => [...new Set(markers.flatMap((m) => ((readMarker(m.text) || {}).papers || []).map((p) => p.id)))];

// `d`: document.js's readDocument, with markers and headings; `known`: what Florilegium has of the papers ({items: by ID, retracted: IDs}),
// or null while it is closed; `ours`: what Florilegium wrote into citations (plan.js), so that an Undo isn't taken for a change by hand.
// Returns
//   rows      [{kind: "citation" or "marker", index, raw, text, section, papers: [{key, place}], problems, notes}] in document order, a
//             citation also with its `citationID`; `index` counts among those of its kind, `section` in `sections`, -1 in front of the first heading
//   sections  [{text, level}]
//   papers    [{key, id, title, line, rows: [index in rows], problems, notes, words: to search in}] by name and year; `key` stays the
//             same the next time
//   counts    {citations, markers, papers, look}: `papers` are those the citations cite, `look` is how many rows have a problem
export function overviewOf(d, known = null, ours = createOurs()) {
  const markers = d.markers || [];
  const { cites, find } = readReferences(d.citations);
  const papers = new Map();
  const retracted = new Set(known ? known.retracted : []);
  const nameOf = (id, uris, or) => (id ? `id:${id}` : uris[0] || or);
  const paper = (key, id, own) => {
    if (!papers.has(key)) {
      const data = (known && id && known.items[id]) || own;
      const isKnown = !known || Boolean(id && known.items[id]);
      papers.set(key, { key, id: isKnown ? id : null, ...inWords(data), rows: [], problems: retracted.has(id) ? ["Retracted"] : [],
        notes: isKnown ? [] : ["Not in your library"], words: searchable(data) });
    }
    return papers.get(key);
  };

  const rows = cites.map((c) => {
    const row = { kind: "citation", index: c.index, raw: c.raw, text: c.text, papers: [], problems: [], notes: [] };
    if (c.problem) { row.problems.push(`Can't be read: ${c.problem}`); return row; }
    row.citationID = c.data.citationID;
    for (const { item, ref } of c.items) {
      const p = paper(nameOf(ref.id, ref.uris, ref.key), ref.id, ref.data);
      if (!ref.data && !(known && known.items[ref.id])) row.problems.push("It doesn't carry its reference");
      row.papers.push({ key: p.key, place: placeOf(item) });
    }
    const { dontUpdate, custom, plainCitation } = c.data.properties;
    if (dontUpdate || (custom && !leavesOutYear(c.data))) row.notes.push("Keeps your own text");
    else if (isHalfDone(c) || (plainCitation && !sameText(plainCitation, c.text) && ours.find(row.citationID, c.text))) row.problems.push("Not finished: click Update");
    else if (plainCitation && !sameText(plainCitation, c.text)) row.problems.push("You changed this text by hand");
    return row;
  });

  const typed = markers.map((m, index) => {
    const row = { kind: "marker", index, raw: "", marker: m.text, text: wordsOf(m.text), papers: [], problems: [], notes: [] };
    const read = readMarker(m.text);
    if (!read) row.problems.push("A paper in this text marker has no ID");
    for (const p of read ? read.papers : []) {
      const ref = namesOf({ uris: [ITEM_URI + p.id] }).map(find).find(Boolean);
      const isThere = !known || known.items[p.id];
      if (!isThere) row.problems.push("A paper in this text marker isn't in your library");
      if (ref || isThere) row.papers.push({ key: paper(nameOf(p.id), p.id, ref ? ref.data : { title: nameIn(m.text, p.id) }).key, place: placeOf(p) });
    }
    if (m.twin) row.problems.push("The same citation stands right behind it");
    if (m.isHalfway) row.problems.push("Not finished: click Update");
    if (m.inList) row.problems.push("It stands in the reference list, which Update writes anew: put it in the text");
    if (m.holds) row.problems.push("There is a citation, a link, another field, a note or a picture in it, so it stays text");
    if (m.isTracked) row.problems.push("It has tracked changes, so it stays text");
    if (!row.problems.length) row.notes.push("Text until you click Update");
    return row;
  });

  const all = inOrder(rows, typed, markers, d.sections || []);
  all.forEach((row, i) => {
    for (const { key } of row.papers) {
      const p = papers.get(key);
      if (!p.rows.includes(i)) p.rows.push(i);
      if (p.problems.length) row.problems.push(...p.problems.filter((x) => !row.problems.includes(x)));
    }
  });
  for (const p of listed(d)) {
    const { rows: places, notes } = paper(nameOf(p.id, p.uris), p.id, p.itemData);
    if (!places.length) notes.unshift("Only in the reference list");
  }
  const name = (p) => (hasAuthor(p) ? `${p.line} ${p.title}` : `${p.title} ${p.line}`);
  const byName = [...papers.values()].sort((a, b) => name(a).localeCompare(name(b)));
  return { rows: all, sections: (d.sections || []).map(({ text, level }) => ({ text, level })), papers: byName,
    counts: { citations: rows.length, markers: typed.length, papers: new Set(rows.flatMap((r) => r.papers.map((p) => p.key))).size, look: all.filter((r) => r.problems.length).length } };
}

function listed(d) {
  try { return d.lists.length ? onlyInList(d.lists[0].raw, d.extras.listed, d.citations) : []; } catch { return []; }
}

// Citations and text markers as they stand in the text, each with the heading it is under. `sections` and `markers` say how many
// citations stand in front of them.
function inOrder(rows, typed, markers, sections) {
  const out = [];
  let [r, t] = [0, 0];
  const until = (citations, marks, section) => {
    while (r < citations || t < marks) {
      const markerNext = t < marks && (r >= citations || markers[t].before <= r);
      out.push(Object.assign(markerNext ? typed[t++] : rows[r++], { section }));
    }
  };
  sections.forEach((s, i) => until(s.citations, s.markers, i - 1));
  until(rows.length, typed.length, sections.length - 1);
  return out;
}

// ------------------------------------------------------------------ searching
const fold = (s) => String(s || "").replace(/<[^>]+>/g, "").normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
function searchable(item) {
  const d = item || {};
  return fold([...(d.author || d.editor || []).map((n) => [n.family, n.given, n.literal].filter(Boolean).join(" ")), d.title,
    d["container-title"], d.issued && ((d.issued["date-parts"] || [])[0] || [])[0], d.DOI].filter(Boolean).join(" "));
}

// Which rows and papers to show for what the person typed, and with `look` only those with a problem. Every word has to be in the
// citation's text or in one of its papers.
export function sift({ rows, papers }, { text = "", look = false } = {}) {
  const words = fold(text).split(/\s+/).filter(Boolean);
  const has = (where) => words.every((w) => where.includes(w));
  const byKey = new Map(papers.map((p) => [p.key, p]));
  return {
    rows: rows.filter((r) => (!look || r.problems.length) &&
      (!words.length || has(fold(r.text)) || r.papers.some(({ key }) => has(byKey.get(key).words)))),
    papers: papers.filter((p) => (!look || p.problems.length || p.rows.some((i) => rows[i].problems.length)) && has(p.words)),
  };
}

// The place of the list that was `was`, in what was read later: it may stand elsewhere, have another number or have been edited since.
export function rowAgain(rows, was) {
  if (!was) return null;
  const nearest = (is) => rows.filter((r) => r.kind === was.kind && is(r)).sort((a, b) => Math.abs(a.index - was.index) - Math.abs(b.index - was.index))[0];
  return nearest((r) => r.raw === was.raw && r.text === was.text && r.marker === was.marker) ||
    nearest((r) => r.citationID && r.citationID === was.citationID) ||
    nearest((r) => r.index === was.index && r.papers.some(({ key }) => was.papers.some((p) => p.key === key))) || null;
}

// The citation the cursor is in: copies may look the same, and then the one that was chosen last stays chosen.
export function rowOf(rows, at, chosen = null) {
  if (!at) return null;
  const same = (r) => r && r.kind === "citation" && r.raw === at.raw && r.text === at.text;
  return same(chosen) ? chosen : rows.find(same) || null;
}

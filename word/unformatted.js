// Unformatted citations: real ones as text markers ("[[flor: Kim 2020 #RAB12CD34E]]", typed.js), for heavy editing, a coauthor's
// Track Changes or a trip through Google Docs, and the way back. No Office here, so it can be tested.
//
// Nothing may get lost on the way. A citation stays one, and is reported, when Florilegium doesn't know its papers (the marker
// carries only their IDs), when its text is the person's own, and when a marker can't say how it is cited. What a paper
// is called in Zotero (its addresses) can't stand in a marker: the document keeps that beside the text, so that a
// citation that comes back is still the same paper for Zotero.

import { ITEM_URI, florilegiumId, listCode, namesOf, parseList } from "./zotero.js?v=0.8.0";
import { isAsNoted, notedRuns } from "./noted.js?v=0.8.0";
import { citationOf, isHalfDone, readReferences } from "./plan.js?v=0.8.0";
import { markerFor } from "./typed.js?v=0.8.0";
import { leavesOutYear } from "./shown.js?v=0.8.0";

// `citations`: [{raw, text}] in document order; `known`: the Florilegium IDs that are in the library (a Set); `only`: the
// index of the one to convert, or null for all. Returns {jobs: [{index, text, before: the formats its text had}], left: [{index,
// text, why}], addresses: ID -> the paper's other addresses}, of the citations that are converted.
export function planMarkers(citations, known, only = null) {
  const jobs = [];
  const left = [];
  const addresses = {};
  for (const c of readReferences(citations).cites) {
    if (only !== null && c.index !== only) continue;
    const why = reason(c, known);
    const text = why ? null : markerFor(c.items.map(({ item, ref }) => ({ ...item, id: ref.id, itemData: item.itemData || ref.data })),
      { unsorted: Boolean(c.data.properties.unsorted) });
    if (!text) { left.push({ index: c.index, text: c.text, why: why || "a text marker can't say how it is cited" }); continue; }
    jobs.push({ index: c.index, text, before: notedRuns(c.data.properties, c.text) });
    for (const { ref } of c.items) {
      const others = ref.uris.filter((u) => u !== ITEM_URI + ref.id);
      if (others.length) addresses[ref.id] = others;
    }
  }
  return { jobs, left, addresses };
}

function reason(c, known) {
  if (c.problem) return c.problem;
  const p = c.data.properties;
  if (p.dontUpdate || (p.custom && !leavesOutYear(c.data))) return "it keeps your own text";
  if (!isAsNoted(p, c.text) && !isHalfDone(c)) return "its text was changed by hand";
  const missing = c.items.filter(({ ref }) => !known.has(ref.id));
  if (!missing.length) return "";
  const { title } = missing[0].item.itemData || missing[0].ref.data || {};
  return `not in your library: ${title ? `"${String(title).replace(/<[^>]+>/g, "").slice(0, 60)}"` : "one of its papers"}` +
    (missing.length > 1 ? ` and ${missing.length - 1} more` : "");
}

// A citation from what a marker says ({papers, unsorted}, typed.js). `items`: the library's data by ID; `citations`: the document's
// (a paper it cites already keeps its addresses); `addresses`: from planMarkers.
export function fromMarker({ papers, unsorted }, items, citations = [], addresses = {}) {
  const data = citationOf(papers.map((p) => items[p.id]), citations);
  data.citationItems.forEach((it, k) => {
    const { id, ...how } = papers[k];
    it.uris.push(...(addresses[id] || []).filter((u) => !it.uris.includes(u)));
    Object.assign(it, how);
  });
  if (unsorted) data.properties.unsorted = true;
  return data;
}

// ------------------------------------------------------------------ papers that are only in the reference list
// The list's settings name them, as Zotero's Edit Bibliography does (`uncited`), and `listed` ([{uris, itemData}]) is the
// document's own copy: Zotero takes papers that aren't in its library out of the list when it refreshes, and without the copy
// nobody could print them with Florilegium closed. plan.js puts them back at every Update.
const share = (a, b) => a.some((u) => b.includes(u));

// `listed` with `items` (Florilegium's data, as the document may carry it) in it too.
export function addToList(listed, items, citations = []) {
  const papers = citationOf(items, citations).citationItems.map(({ uris, itemData }) => ({ uris, itemData }));
  return [...(listed || []).filter((k) => !papers.some((p) => share(p.uris, k.uris))), ...papers];
}

// The papers that are only in the list, to show: [{uris, id, itemData}]. `raw`: the list's code.
export function onlyInList(raw, listed, citations = []) {
  const { data, problem } = parseList(raw);
  if (problem) throw new Error(`The reference list can't be changed: ${problem}.`);
  const { find } = readReferences(citations);
  const all = [...data.uncited, ...(listed || []).map((k) => k.uris).filter((uris) => !data.uncited.some((u) => share(u, uris)))];
  return all.filter((uris) => !namesOf({ uris }).some(find)).map((uris) => ({ uris, id: florilegiumId(uris),
    itemData: ((listed || []).find((k) => share(k.uris, uris)) || {}).itemData || null }));
}

// The papers in `items` that somebody took out of the list with Zotero's Edit Bibliography, although they are cited: back in. Returns {code: the
// list's new code, or null, back: these papers}.
export function backInList(raw, items, citations) {
  const { data, problem } = parseList(raw);
  if (problem) throw new Error(`The reference list can't be changed: ${problem}.`);
  const own = items.map((item) => ({ item, uris: citationOf([item], citations).citationItems[0].uris }))
    .filter(({ uris }) => data.omitted.some((gone) => share(gone, uris)));
  return { code: own.length ? listCode({ ...data, omitted: data.omitted.filter((gone) => !own.some(({ uris }) => share(gone, uris))) }) : null, back: own.map(({ item }) => item) };
}

// Takes papers out again (`gone`: the addresses of each): {code: the list's new code, or null if it stays, listed}.
export function takeFromList(raw, listed, gone) {
  const { data, problem } = parseList(raw);
  if (problem) throw new Error(`The reference list can't be changed: ${problem}.`);
  const names = gone.flat();
  const uncited = data.uncited.filter((uris) => !share(uris, names));
  return { code: uncited.length < data.uncited.length ? listCode({ ...data, uncited }) : null,
    listed: (listed || []).filter((k) => !share(k.uris, names)) };
}

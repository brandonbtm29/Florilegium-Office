// Unformatted citations: real ones as text markers ("[[flor: Kim 2020 #RAB12CD34E]]", typed.js), for heavy editing, a coauthor's
// Track Changes or a trip through Google Docs, and the way back. No Office here, so it can be tested.
//
// Nothing may get lost on the way. A citation stays one, and is reported, when Florilegium doesn't know its papers (the marker
// carries only their IDs), when its text is the person's own, and when a marker can't say how it is cited. What a paper
// is called in Zotero (its addresses) can't stand in a marker: the document keeps that beside the text, so that a
// citation that comes back is still the same paper for Zotero.

import { ITEM_URI, parseList } from "./zotero.js?v=0.6.3";
import { sameText } from "./richtext.js?v=0.6.3";
import { citationOf, readReferences } from "./plan.js?v=0.6.3";
import { markerFor } from "./typed.js?v=0.6.3";
import { leavesOutYear } from "./shown.js?v=0.6.3";

// `citations`: [{raw, text}] in document order; `known`: the Florilegium IDs that are in the library (a Set); `only`: the
// index of the one to convert, or null for all. Returns {jobs: [{index, text}], left: [{index, text, why}], addresses: ID ->
// the paper's other addresses}, of the citations that are converted.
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
    jobs.push({ index: c.index, text });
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
  if (p.plainCitation && !sameText(p.plainCitation, c.text)) return "its text was changed by hand";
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
// The list's settings name them (Zotero's Edit Bibliography does the same), and `kept` ([{uris, itemData}]) is the
// document's own copy: Zotero takes papers that aren't in its library out of the list when it refreshes, and without the copy
// nobody could print them with Florilegium closed.
const share = (a, b) => a.some((u) => b.includes(u));

// Puts `items` (Florilegium's data, as the document may carry it) in: {settings, kept}.
export function addToList(raw, kept, items, citations = []) {
  const papers = citationOf(items, citations).citationItems.map(({ uris, itemData }) => ({ uris, itemData }));
  const all = [...(kept || []).filter((k) => !papers.some((p) => share(p.uris, k.uris))), ...papers];
  return { settings: settingsWith(raw, all), kept: all };
}

// The list's settings with every paper of `kept` in them: what Zotero took out comes back. null if there is nothing to do, or
// the settings can't be read.
export function restoreToList(raw, kept) {
  const { data } = parseList(raw);
  if (!data || !(kept || []).some((k) => !data.uncited.some((uris) => share(uris, k.uris)))) return null;
  return settingsWith(raw, kept);
}

function settingsWith(raw, kept) {
  const { data, problem } = parseList(raw);
  if (problem) throw new Error(`The reference list can't be changed: ${problem}.`);
  const missing = kept.filter((k) => !data.uncited.some((uris) => share(uris, k.uris)));
  return { ...data, uncited: [...data.uncited, ...missing.map((k) => k.uris)] };
}

// Takes papers out again, by their Florilegium ID: {settings, kept}.
export function takeFromList(raw, kept, ids) {
  const gone = ids.map((id) => ITEM_URI + id);
  const { data, problem } = parseList(raw);
  if (problem) throw new Error(`The reference list can't be changed: ${problem}.`);
  const names = [...gone, ...(kept || []).filter((k) => share(k.uris, gone)).flatMap((k) => k.uris)];
  return { settings: { ...data, uncited: data.uncited.filter((uris) => !share(uris, names)) },
    kept: (kept || []).filter((k) => !share(k.uris, names)) };
}

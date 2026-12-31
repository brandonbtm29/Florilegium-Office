// Formats references with citeproc-js, the CSL processor Zotero and Florilegium use, so a document formats the same
// way in Office as in Florilegium, with or without Florilegium running: the document carries the style and the
// references (see citations.js, TAGS).

import CSL from "../vendor/citeproc.js?v=0.8.0";
import { bareOf, bibliographyOf, saysNothing } from "./bibliography.js?v=0.8.0";
import { mark, plain, unmarked, fromMarked } from "./rich.js?v=0.8.0";

// citeproc's plain text output, with the formatting marked (rich.js reads the marks). Functions, not templates:
// citeproc fills templates with String.replace, which would trip over a "$" in a title.
const marked = (letter) => (state, text) => (text ? mark(letter, text) : "");
CSL.Output.Formats.florilegium = {
  ...CSL.Output.Formats.text,
  text_escape: unmarked,
  "@font-style/italic": marked("i"),
  "@font-style/oblique": marked("i"),
  "@font-style/normal": marked("n"),
  "@font-weight/bold": marked("b"),
  "@font-weight/normal": marked("w"),
  "@font-weight/light": marked("w"),
  "@vertical-align/sup": marked("p"),
  "@vertical-align/sub": marked("s"),
  "@vertical-align/baseline": marked("l"),
};

// One formatter per style. `locales` maps a language ("en-US", "en-GB") to locale XML; en-US must be there,
// it is the fallback for every other language.
export function makeFormatter(styleXml, { locales = {}, lang = null } = {}) {
  let items = {};
  const sys = {
    retrieveLocale: (l) => locales[l] || locales["en-US"],
    retrieveItem: (id) => items[id],
  };
  const engine = new CSL.Engine(sys, styleXml, lang || undefined, Boolean(lang));
  let loaded = "";

  // Gives the engine exactly these references, in this order. Which of them share an author and a year decides the
  // "a" and "b" after the year, so one call must know every reference the document cites.
  function load(ids, data) {
    const next = {};
    const known = [];
    for (const id of ids) {
      if (data[id] && !next[id]) { next[id] = { ...data[id], id }; known.push(id); }
    }
    const now = JSON.stringify(known.map((id) => next[id]));
    if (now !== loaded) {
      engine.updateItems([]);              // so a reference whose data changed is read again
      items = next;
      if (known.length) engine.updateItems(known);
      loaded = now;
    }
    return known;
  }

  function bibliography(ids, data, mode) {
    if (!load(ids, data).length) return [];
    engine.setOutputFormat(mode);
    const made = bibliographyOf(engine);
    return made ? made.entries.map(({ id, text }) => {
      const said = plain(fromMarked(text));
      return { id, text: saysNothing(said) ? `${text.trim()} ${unmarked(bareOf(data[id], said.trim()))}`.trim() : text };
    }) : [];
  }

  // The formatted entry of each reference that has data, by ID, as plain text.
  function entries(ids, data) {
    const out = {};
    for (const e of bibliography(ids, data, "text")) out[e.id] = e.text.trim();
    return out;
  }

  // The same with its formatting, by ID: pieces of text (see rich.js).
  function rich(ids, data) {
    const out = {};
    for (const e of bibliography(ids, data, "florilegium")) out[e.id] = fromMarked(e.text);
    return out;
  }

  // The references in the order the style lists them (by name for an author-year style).
  const order = (ids, data) => bibliography(ids, data, "text").map((e) => e.id);

  // The style's own in-text citation for each cluster of IDs, such as "(Kim et al., 2020a; Lee, 2021)". `ids`: every
  // reference the document cites. null where a reference's data is missing.
  function cite(clusters, ids, data) {
    load(ids, data);
    engine.setOutputFormat("text");
    // A style that sorts the papers of one citation leaves equal ones (same authors, same year) in the order given:
    // in the list's order they read "2020a, 2020b".
    const sorts = engine.citation_sort.tokens.length > 0;
    const place = (id) => engine.registry.registry[id].seq;
    return clusters.map((c) => {
      const unique = [...new Set(c)];
      if (!unique.length || unique.some((id) => !items[id])) return null;
      if (sorts) unique.sort((a, b) => place(a) - place(b));
      const text = String(engine.makeCitationCluster(unique.map((id) => ({ id }))) || "").replace(/\s+/g, " ").trim();
      return text || null;
    });
  }

  // {id: "a"} for the references whose year got a letter.
  function suffixes(ids, data) {
    const out = {};
    for (const id of load(ids, data)) {
      const entry = engine.registry.registry[id];
      const n = entry && entry.disambig ? entry.disambig.year_suffix : false;
      if (n !== false && n !== null && n !== undefined && n !== "") out[id] = engine.fun.suffixator.format(parseInt(n, 10));
    }
    return out;
  }

  return { entries, rich, order, cite, suffixes, title: engine.opt.title || "" };
}

const yearOf = (item) => {
  const part = item && item.issued && item.issued["date-parts"] && item.issued["date-parts"][0];
  return (part && part[0]) || "";
};

// The references with the letter after their year ("2020a"), for the short lines on a slide.
export function withSuffixes(ids, data, letters) {
  const out = {};
  for (const id of ids) {
    const it = data[id];
    if (!it) continue;
    out[id] = letters[id] && yearOf(it) ? { ...it, issued: { literal: `${yearOf(it)}${letters[id]}` } } : it;
  }
  return out;
}

// "Kim et al. 2020": how messages name a reference.
export function shortName(item) {
  if (!item) return "a reference that isn't stored in this file";
  const people = item.author || item.editor || [];
  const names = people.map((p) => p.family || p.literal || p.given || "").filter(Boolean);
  const title = String(item.title || "").replace(/<[^>]*>/g, "").trim();
  const what = names.length > 2 ? `${names[0]} et al.` : names.join(" and ")
    || (title.length > 50 ? `“${title.slice(0, 50).trim()}…”` : title && `“${title}”`) || "a reference without a title";
  const year = yearOf(item) || (item.issued && item.issued.literal) || "";
  return year ? `${what} ${year}` : what;
}

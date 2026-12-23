// Formats references with citeproc-js, the CSL processor Zotero and Florilegium use, so a deck formats the same
// way in PowerPoint as in Florilegium, with or without Florilegium running: the deck carries the style and the
// references (see citations.js, TAGS).

import CSL from "../vendor/citeproc.js?v=0.2.1";

// One formatter per style. `locales` maps a language ("en-US", "en-GB") to locale XML; en-US must be there,
// it is the fallback for every other language.
export function makeFormatter(styleXml, { locales = {}, lang = null } = {}) {
  let items = {};
  const sys = {
    retrieveLocale: (l) => locales[l] || locales["en-US"],
    retrieveItem: (id) => items[id],
  };
  const engine = new CSL.Engine(sys, styleXml, lang || undefined, Boolean(lang));
  engine.setOutputFormat("text");

  // The formatted entry of each reference that has data, by ID (plain text: slides get no italics yet).
  function entries(ids, data) {
    items = {};
    const known = [];
    for (const id of ids) {
      if (data[id]) { items[id] = { ...data[id], id }; known.push(id); }
    }
    if (!known.length) return {};
    engine.updateItems(known);
    const result = engine.makeBibliography();
    const out = {};
    if (!result) return out;
    const [meta, texts] = result;
    meta.entry_ids.forEach((group, i) => { out[group[0]] = String(texts[i]).trim(); });
    return out;
  }

  return { entries, title: engine.opt.title || "" };
}

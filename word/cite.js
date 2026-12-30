// Formats a whole document's citations and its reference list with citeproc-js, the CSL processor Zotero and
// Florilegium use, so all three print the same. (shared/cite.js formats single entries, for PowerPoint.)

import CSL from "../vendor/citeproc.js?v=0.8.0";

// Zotero and Florilegium print the first word after a colon in capitals for APA ("Covalent networks: A review").
const upperSubtitles = (id) => /^(apa|american-psychological-association)/i.test(String(id || "").split("/").pop());

// One formatter per style. `style`: {id, xml}; `locales`: language -> locale XML (en-US must be there, it is the
// fallback); `lang` prints in another language than the style's own.
export function makeDocumentFormatter(style, { locales = {}, lang = null } = {}) {
  // A fresh engine for every run (about 20 ms): one that is kept remembers how references looked before.
  function start(items) {
    const engine = new CSL.Engine({
      retrieveLocale: (l) => locales[l] || locales["en-US"],
      retrieveItem: (id) => items[id],
      uppercase_subtitles: upperSubtitles(style.id),
    }, style.xml, lang || undefined, Boolean(lang));
    engine.setOutputFormat("html");
    return engine;
  }

  // `citations` in document order: [{citationItems: [{id, locator, label, prefix, suffix, "suppress-author"}], noteIndex,
  // unsorted}]; `data`: id -> CSL-JSON; `uncited`: ids the list shows too. Returns {citations: [html], list:
  // null (the style has none) or {entries: [{id, html}], indent, firstLine, lineSpacing, spaceAfter} in points}.
  function format(citations, data, uncited = []) {
    const items = {};
    for (const [id, d] of Object.entries(data)) items[id] = { ...d, id };
    const clusters = citations.map((c, i) => ({
      citationID: "c" + i,
      citationItems: c.citationItems.map((it) => ({ ...it })),
      properties: { noteIndex: c.noteIndex || 0, ...(c.unsorted ? { unsorted: true } : {}) },
    }));
    const engine = start(items);
    const texts = engine.rebuildProcessorState(clusters, "html", uncited.slice()).map((r) => r[2]);
    return { citations: texts, list: list(engine) };
  }

  function list(engine) {
    const made = engine.makeBibliography();
    if (!made) return null;
    const [meta, html] = made;
    return { entries: meta.entry_ids.map((ids, i) => ({ id: String(ids[0]), html: html[i] })), ...layout(meta) };
  }

  const engine = start({});
  return {
    format,
    hasList: Boolean(engine.bibliography && engine.bibliography.tokens.length),
    notes: engine.opt.class === "note",
    and: engine.getTerm("and") || "and",               // in the document's language
  };
}

// The list's indents and spacing, worked out as Zotero does (its Zotero.Cite.getBibliographyFormatParameters), in points.
export function layout(meta) {
  let indent = 0;
  let firstLine = 0;
  if (meta.hangingindent) {
    indent = 36;
    firstLine = -36;
  } else if (meta["second-field-align"]) {
    const at = (24 + meta.maxoffset * 120) / 20;
    firstLine = -at;
    if (meta["second-field-align"] !== "margin") indent = at;
  }
  return { indent, firstLine, lineSpacing: 12 * (meta.linespacing || 1), spaceAfter: 12 * (meta.entryspacing || 0) };
}

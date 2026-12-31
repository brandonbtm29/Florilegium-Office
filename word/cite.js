// Formats a whole document's citations and its reference list with citeproc-js, the CSL processor Zotero and
// Florilegium use, so all three print the same. (shared/cite.js formats single entries, for PowerPoint.)

import CSL from "../vendor/citeproc.js?v=0.8.0";
import { bibliographyOf } from "../shared/bibliography.js?v=0.8.0";
import { inOrder } from "./shown.js?v=0.8.0";

// Zotero and Florilegium print the first word after a colon in capitals for APA ("Covalent networks: A review").
const upperSubtitles = (id) => /^(apa|american-psychological-association)/i.test(String(id || "").split("/").pop());

// The numbers of papers come out of citeproc-js in digits of their own (code points that Unicode keeps for such use), so that it can be told
// which of a citation's digits are such a number, and which a page.
const OWN = 0xfdd0;
const marked = { format: (n) => String(n).replace(/\d/g, (d) => String.fromCharCode(OWN + Number(d))) };
const usual = (html) => html.replace(/[\ufdd0-\ufdd9]/g, (c) => c.charCodeAt(0) - OWN);
// With a "#" for each number, or null if there is none, or a "#" of the person's own.
const open = (html) => (/[\ufdd0-\ufdd9]/.test(html) && !html.replace(/&#?\w+;/g, "").includes("#") ? html.replace(/[\ufdd0-\ufdd9]+/g, "#") : null);

// The letters of "2020a" come out as a mark for each paper when they are asked for with these numbers: characters for private use, from U+E000. Every
// second number, or citeproc-js would make a range of them.
const MARK = 1e6;
const { format: letter } = CSL.Util.Suffixator.prototype;
CSL.Util.Suffixator.prototype.format = function format(n) { return n >= MARK ? String.fromCharCode(0xe000 + (n - MARK) / 2) : letter.call(this, n); };

// A paper as a citation prints it, without the letter behind the year. More names or a first name may tell two groups of "Kim et al., 2020" apart, and each has
// a letter a then.
function withoutLetter(engine, id) {
  const text = CSL.getAmbiguousCite.call(engine, engine.refetchItem(id), { ...engine.registry.registry[id].disambig, year_suffix: false });
  engine.tmp.disambig_request = false;
  return text;
}

// Styles sort a citation by author and date. Papers that are equal in both stand in the order they were picked, so APA prints "(Kim, 2020b, 2020a)" when b was
// picked first. Here they stand as their letters do. Returns the places in `citationItems` in that order, or null if nothing changes, and puts
// `sortedItems` in it too. `cited`: a citation of citeproc's, with the place of each item as `at`. A style that doesn't sort, or a person who has put them
// in order, wants them as they are; and words in front of or behind a paper may be about its place.
// From the eleventh paper of an author on, citeproc-js has an order of its own.
function inLetterOrder({ sortedItems, properties }, engine) {
  const { opt, registry: { registry } } = engine;
  const groups = new Map();
  if (properties.unsorted || !opt.sort_citations || sortedItems.length > 10) return null;
  sortedItems.forEach(([paper, item], k) => {
    const { disambig: { year_suffix: suffix } } = registry[item.id];
    if (suffix === false || item["author-only"] === false) return;    // without its year (shown.js) it has no letter
    const key = JSON.stringify([withoutLetter(engine, item.id), CSL.getSortKeys.call(engine, paper, "citation_sort")]);
    groups.set(key, [...(groups.get(key) || []), { k, all: sortedItems[k], item, suffix }]);
  });
  const order = sortedItems.map((_, k) => k);
  let isOther = false;
  for (const group of groups.values()) {
    const isBare = ({ item }) => !item.prefix && !item.suffix && item["author-only"] === undefined &&
      Boolean(item["suppress-author"]) === Boolean(group[0].item["suppress-author"]);
    const sorted = group.slice().sort((a, b) => a.suffix - b.suffix);
    if (sorted.every((x, i) => x === group[i]) || !group.every(isBare)) continue;
    isOther = true;
    group.forEach(({ k, item }, i) => { order[item.at] = sorted[i].item.at; sortedItems[k] = sorted[i].all; });
  }
  return isOther ? order : null;
}

// One formatter per style. `style`: {id, xml}; `locales`: language -> locale XML (en-US must be there, it is the
// fallback); `lang` prints in another language than the style's own.
export function makeDocumentFormatter(style, { locales = {}, lang = null } = {}) {
  // A fresh engine for every run (about 20 ms): one that is kept remembers how references looked before.
  // `asGiven`: the papers are numbered as they come, also in a style that numbers them by name.
  const unsorted = style.xml.replace(/(<bibliography\b[^>]*>(?:(?!<layout\b)[\s\S])*?)<sort>[\s\S]*?<\/sort>/, "$1");
  function start(items, asGiven = false) {
    const engine = new CSL.Engine({
      retrieveLocale: (l) => locales[l] || locales["en-US"],
      retrieveItem: (id) => items[id],
      uppercase_subtitles: upperSubtitles(style.id),
    }, asGiven ? unsorted : style.xml, lang || undefined, Boolean(lang));
    engine.setOutputFormat("html");
    engine.citation.tokens.filter((t) => (t.variables_real || [])[0] === "citation-number" && !t.formatter).forEach((t) => { t.formatter = marked; });
    return engine;
  }

  // `citations` in document order: [{citationItems: [{id, locator, label, prefix, suffix, "suppress-author"}], noteIndex,
  // unsorted, keepsOrder: it isn't printed by this, so its papers may stand as they are}]; `data`: id -> CSL-JSON; `uncited`: ids the list shows too. Returns {citations: [html], open: [the same with a "#" for each
  // number, or null], orders: [the order its papers are printed in, for one that should have another than it has (inLetterOrder), or null],
  // list: null (the style has none) or {entries: [{id, html: "" if the style prints nothing for it}], indent, firstLine, lineSpacing, spaceAfter} in points}.
  function format(citations, ...more) {
    let { engine, texts } = print(citations, ...more);
    const orders = hasLetters ? engine.registry.citationreg.citationByIndex.map((c, i) => (citations[i].keepsOrder ? null : inLetterOrder(c, engine))) : [];
    if (orders.some(Boolean)) {
      ({ engine, texts } = print(citations.map((c, i) => inOrder(c, orders[i])), ...more));
    }
    return { citations: texts.map(usual), open: texts.map(open), orders, list: list(engine) };
  }

  function print(citations, data, uncited = [], asGiven = false) {
    const items = {};
    for (const [id, d] of Object.entries(data)) items[id] = { ...d, id };
    const clusters = citations.map((c, i) => ({
      citationID: "c" + i,
      citationItems: c.citationItems.map((it, at) => ({ ...it, at })),
      properties: { noteIndex: c.noteIndex || 0, ...(c.unsorted ? { unsorted: true } : {}) },
    }));
    const engine = start(items, asGiven);
    return { engine, texts: engine.rebuildProcessorState(clusters, "html", uncited.slice()).map((r) => r[2]) };
  }

  function list(engine) {
    const made = bibliographyOf(engine);
    if (!made) return null;
    return { entries: made.entries.map(({ id, text }) => ({ id, html: text })), ...layout(made.meta) };
  }

  const engine = start({});
  const prints = (variable) => engine.citation.tokens.some((t) => (t.variables_real || []).includes(variable));
  const hasLetters = Boolean(engine.opt["disambiguate-add-year-suffix"]);
  // How a citation puts papers of one author and year together: "2020a, b" if the style wants that, and "2020a, 2020b".
  const own = engine.citation.opt.collapse;
  const isRanged = own === "year-suffix-ranged";
  const structures = /^year-suffix/.test(own || "") ? [own, "year"] : [own];
  const cluster = (made, k, structure) => {
    const { citationreg: { citationByIndex: cited } } = made.registry;
    made.citation.opt.collapse = structure;
    try { return CSL.getCitationCluster.call(made, cited[k].sortedItems, cited[k]); } finally { made.citation.opt.collapse = own; }
  };
  const withMarks = (made, ids, job) => {
    const all = ids.map((id) => made.registry.registry[id].disambig);
    const were = all.map((d) => d.year_suffix);
    all.forEach((d, k) => { d.year_suffix = String(MARK + 2 * k); });
    try { return job(); } finally { all.forEach((d, k) => { d.year_suffix = were[k]; }); }
  };
  return {
    format,
    // The citation when its papers have these numbers: {html, open}, as `format` gives them. `numbers`: Map of ID -> number; `data`: ID -> CSL-JSON.
    withNumbers(citation, numbers, data) {
      const order = Array.from({ length: Math.max(...numbers.values()) }, (_, i) => `free:${i + 1}`);
      const items = Object.fromEntries(order.map((id) => [id, { type: "article", title: id }]));
      for (const [id, n] of numbers) { order[n - 1] = id; items[id] = data[id]; }
      const { citations: [, html], open: [, isOpen] } = format([{ citationItems: order.map((id) => ({ id })) }, citation], items, [], true);
      return { html, open: isOpen };
    },
    // The citation `i` of `citations`, with other letters behind the years ("2020a") than an Update would give: {html, order: as in `orders`}. `choose(made)` says which:
    // Map of ID -> 1 for a, 0 for none. `made`: {ids: the papers of citation `i`, mates(id): the papers that differ only by such letters, itself
    // among them, cite(k, structure): citation k with a mark for each paper's letter, {html, ids: whose mark each is}, entries(ids): the list with marks for
    // these papers, isRanged: it prints "2020a–c"}. `structure`: see `structures`.
    withLetters(citations, i, data, uncited, choose) {
      const { engine: made, texts } = print(citations, data, uncited);
      if (!hasLetters) return { html: usual(texts[i]), order: null };
      const { registry, ambigcites, citationreg: { citationByIndex: cited } } = made.registry;
      const idsOf = (k) => [...new Set(cited[k].sortedItems.map(([, item]) => String(item.id)))];
      const bare = new Map();
      const bareOf = (id) => { if (!bare.has(id)) bare.set(id, withoutLetter(made, id)); return bare.get(id); };
      const letters = choose({ ids: idsOf(i), isRanged,
        mates: (id) => ambigcites[registry[id].ambig].filter((x) => bareOf(x) === bareOf(id)),
        cite: (k, structure) => ({ html: withMarks(made, idsOf(k), () => cluster(made, k, structure)), ids: idsOf(k) }),
        entries: (ids) => withMarks(made, ids, () => (list(made) || { entries: [] }).entries) });
      for (const [id, n] of letters) registry[id].disambig.year_suffix = n ? String(n - 1) : false;
      // "2020a, b" has no place for a paper without a letter.
      const isPlain = idsOf(i).some((id) => letters.get(id) === 0);
      const order = inLetterOrder(cited[i], made);
      return { html: usual(cluster(made, i, isPlain ? structures[structures.length - 1] : structures[0])), order };
    },
    // One citation by itself with such marks, as `cite` gives it.
    marked(citation, data, structure) {
      const { engine: made } = print([citation], data);
      const ids = [...new Set(citation.citationItems.map((it) => String(it.id)))];
      return { html: withMarks(made, ids, () => cluster(made, 0, structure)), ids };
    },
    structures, hasLetters,
    // Not `update_mode`: it says something else for a style that also looks at where a citation stands.
    isNumbered: prints("citation-number"),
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

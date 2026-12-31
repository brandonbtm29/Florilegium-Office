// More ways to show one citation than Zotero has: "Kim et al. (2020)" in a sentence, and "(Kim et al.)" without the year. No
// Office here, so it can be tested.
//
// Both have to work for a coauthor with Zotero, whose format can only leave out the author:
// - In a sentence, the name is the document's own text, and the citation behind it is a normal one without the author. So it is
//   right in every style: "Kim et al. (2020)", "Kim et al. [1]", "Kim et al.¹".
// - Without the year, the citation says "author-only": false, which no style looks at and Zotero keeps. Its text is noted
//   as the person's own (`custom`), which Zotero prints as it is. A style with numbers has no year to leave out: then
//   there is no such text, and the number stays the style's. Florilegium works the text out again at every Refresh.

import { htmlRuns, mergeRuns, plainText } from "./richtext.js?v=0.8.0";

const YEAR = 9999;                                     // no paper has it, so it can be found in what a style prints
export const NO_YEAR = "no-year:";                     // in front of the ID of a paper that is printed without it
const withoutYear = (item) => item["author-only"] === false;
export const leavesOutYear = (data) => data.citationItems.some(withoutYear);
// A citation with its papers in another order: `order`: their places now, or null for the one it has (inLetterOrder in cite.js).
export const inOrder = (citation, order) => (order ? { ...citation, citationItems: order.map((k) => citation.citationItems[k]) } : citation);

// Marks a citation's papers as cited without the year, or with it again. `data`: parsed (zotero.js).
export function leaveOutYear(data, yes = true, which = data.citationItems.map((_, k) => k)) {
  data.citationItems.forEach((it, k) => {
    if (!which.includes(k)) return;
    if (yes) it["author-only"] = false; else if (withoutYear(it)) delete it["author-only"];
  });
  if (!leavesOutYear(data)) delete data.properties.custom;
  return data;
}

// The texts of the citations that leave out a year: Map of index -> runs. What is given to `formatter` (cite.js) is what the
// whole document gets, with "author-only": false where a year goes. A citation that isn't in the Map gets the style's
// own text: it prints no year, or it is a footnote with everything about the paper. `only`: the index of the one that is wanted; `print` gives its
// html when the letters of its other papers aren't those of an Update (alone.js): it gets the citations, which of them, and the data.
export function yearless(citations, data, uncited, formatter, { only = null, print = null } = {}) {
  const out = new Map();
  const wanted = citations.flatMap((c, i) => ((only === null || only === i) && c.citationItems.some(withoutYear) ? [i] : []));
  if (!wanted.length || formatter.notes) return out;
  // They are printed once more behind all the others, from papers with the year 9999. The real ones stay where they are: they
  // decide who is "2020a" and "2020b".
  const all = { ...data };
  const real = citations.map((c) => ({ ...c, citationItems: c.citationItems.map(({ "author-only": only, ...it }) => (
    only ? { ...it, "author-only": only } : it)) }));
  const again = [];
  const places = wanted.map((i) => {
    const before = [];                                 // cited before: some styles name all authors only the first time
    const citationItems = real[i].citationItems.map((it, k) => {
      if (!withoutYear(citations[i].citationItems[k])) return it;
      const id = NO_YEAR + it.id;
      if (!all[id]) {
        const { "original-date": _, ...paper } = data[it.id];
        all[id] = { ...paper, issued: { "date-parts": [[YEAR]] } };
        if (real.slice(0, i).some((c) => c.citationItems.some((x) => x.id === it.id))) before.push({ id });
      }
      return { ...it, id };
    });
    if (before.length) again.push({ ...real[i], citationItems: before });
    return again.push({ ...real[i], citationItems }) - 1;
  });
  const both = [...real, ...again];
  const made = print ? [] : formatter.format(both, all, uncited).citations;
  wanted.forEach((i, k) => {
    const place = citations.length + places[k];
    const runs = cutYears(htmlRuns(print ? print(both, place, all) : made[place]));
    if (runs) out.set(i, runs);
  });
  return out;
}

// The text without its years 9999 and what tied them to the rest: "(Kim, 9999, p. 3)" -> "(Kim, p. 3)". null if there is
// none, or if nothing would be left.
export function cutYears(runs) {
  const text = plainText(runs);
  const cuts = [];
  for (const m of text.matchAll(new RegExp(`${YEAR}[a-z]{0,2}`, "g"))) {
    let [a, b] = [m.index, m.index + m[0].length];
    if (/[([]/.test(text[a - 1] || "") && /[)\]]/.test(text[b] || "")) { a -= 1; b += 1; }       // Kim (9999)
    const quoted = /[,;:](?=["'\u201d\u2019\u00bb]\s*$)/.exec(text.slice(0, a));                       // ("Title," 9999)
    if (quoted) cuts.push([quoted.index, quoted.index + 1]);
    const before = /[,;:]?\s*$/.exec(text.slice(0, a))[0].length;
    if (before) a -= before; else b += /^[,;:]?\s*/.exec(text.slice(b))[0].length;
    cuts.push([a, b]);
  }
  if (!cuts.length) return null;
  let at = -1;
  const stays = () => { at += 1; return !cuts.some(([a, b]) => at >= a && at < b); };
  const left = mergeRuns(runs.map((r) => ({ ...r, text: r.text.split("").filter(stays).join("") })));
  return /[\p{L}\p{N}]/u.test(plainText(left)) ? left : null;
}

// ------------------------------------------------------------------ in a sentence
const whole = (n) => [n["non-dropping-particle"], n.family].filter(Boolean).join(" ") || n.literal || n.given || "";

function ownName(item, and) {
  const who = (item.author || item.editor || []).map(whole).filter(Boolean);
  if (who.length > 2) return `${who[0]} et al.`;
  return who.join(` ${and} `) || String(item.title || "").replace(/<[^>]+>/g, "");
}

// How `ids` stand in a sentence, as pieces: {text} is the document's own text, {id} the place of a citation of that paper alone,
// without its author. The rest is what the whole document gives to `formatter`. `and`: the word in the document's
// language ("Ng & Wu (2017)" is for brackets). Throws when the style can't do it.
export function inSentence(ids, { citations = [], data, uncited = [], formatter, and = "and" }) {
  if (formatter.notes) throw new Error("This style puts citations in footnotes. Write the name in the text yourself.");
  const probes = ids.flatMap((id) => ["author-only", "suppress-author"].map((how) => ({ noteIndex: 0, citationItems: [{ id, [how]: true }] })));
  const made = formatter.format([...citations, ...probes], data, uncited.filter((id) => !ids.includes(id)))
    .citations.slice(citations.length).map(htmlRuns);
  const printed = (runs) => { const t = plainText(runs).trim(); return /\[NO_PRINTED_FORM\]|\[CSL STYLE ERROR/.test(t) ? "" : t; };
  const pieces = [];
  ids.forEach((id, k) => {
    const [names, rest] = [made[2 * k], made[2 * k + 1]];
    if (!printed(rest)) throw new Error("This style prints nothing but the author, so there is nothing to put behind the name.");
    const name = (printed(names) || ownName(data[id], and)).replace(/\s*&\s*/g, ` ${and} `);
    if (!name) throw new Error("This paper has no author and no title to name in a sentence.");
    if (k) pieces.push({ text: k < ids.length - 1 ? ", " : ids.length > 2 ? `, ${and} ` : ` ${and} ` });
    pieces.push({ text: name + (rest.find((r) => r.text.trim()).sup ? "" : " ") }, { id });
  });
  return mergeText(pieces);
}
const mergeText = (pieces) => pieces.reduce((out, p) => {
  const last = out[out.length - 1];
  if (last && last.text !== undefined && p.text !== undefined) last.text += p.text; else out.push({ ...p });
  return out;
}, []);

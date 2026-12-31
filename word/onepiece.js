// A reference list in one piece: Word gives the list as XML (`getOoxml`), its entries get their new texts in there, and Word takes it back
// (`insertOoxml`). A hundred new numbers are one write and one step for Undo then, and not a hundred. In Word for Windows a list of 136 entries
// took 0.5 s this way and 1.9 s number by number, and typing behind it stayed quick (2026-12-31). No Office here, so it can be tested.
//
// What isn't known stays out: with anything in the XML beside paragraphs, runs, text and tabs (a tracked change, a comment, a link, a
// picture, a bookmark of the person's own), it is written entry by entry, as before.

import { plainText, sameRuns } from "./richtext.js?v=0.8.0";
import { NUMBER, bare, linesOf, nameOf, withoutNumber } from "./entries.js?v=0.8.0";

const unescape = (s) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|quot|apos|amp));/gi, (_, hex, dec, name) => (hex ? String.fromCodePoint(parseInt(hex, 16))
  : dec ? String.fromCodePoint(Number(dec)) : { lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" }[name]));
const escape = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");

// ------------------------------------------------------------------ Word's XML, read
class Unknown extends Error {}
const refuse = (what) => { throw new Unknown(`there is ${what} in the list`); };
const nameAt = (s) => (/^\s*<\/?([\w:]+)/.exec(s) || [, "text"])[1];                                          // eslint-disable-line no-sparse-arrays
// Cuts what `rx` finds off the beginning of `s`: [match, rest], or null.
const cut = (s, rx) => { const m = rx.exec(s); return m && [m, s.slice(m[0].length)]; };
const PROPERTIES = (tag) => new RegExp(`^<${tag}(?:\\s*/>|>([\\s\\S]*?)</${tag}>)`);
const P = /^\s*<w:p((?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/w:p>)/;
const R = /^\s*<w:r(?:\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/w:r>)/;
const [PPR, RPR] = [PROPERTIES("w:pPr"), PROPERTIES("w:rPr")];
const SKIP = /^\s*<w:(?:proofErr|bookmarkEnd|bookmarkStart(?=[^>]*w:name="_(?:GoBack|Hlk)))\b[^>]*\/>/;
const TEXT = /^\s*<w:t(?:\s[^>]*?)?(?:\/>|>([^<]*)<\/w:t>)/;
const TAB = /^\s*<w:tab\s*\/>/;
const BREAK = /^\s*<w:lastRenderedPageBreak\s*\/>/;

// [{open: its attributes, props: its <w:pPr>, runs: [{props, text}]}], and what comes behind the last one.
function paragraphsOf(body) {
  const all = [];
  let left = body;
  for (let m = cut(left, P); m; m = cut(left, P)) {
    const [[, open, inner = ""], rest] = m;
    left = rest;
    const [props, own] = (cut(inner, PPR) || [[""], inner]).map((x) => (typeof x === "string" ? x : x[0]));
    if (/<w:(?:pPrChange|sectPr|ins|del|moveFrom|moveTo)\b/.test(props)) refuse("a tracked change or a section break");
    all.push({ open, props, runs: runsOf(own) });
  }
  if (!/^\s*(?:<w:sectPr[\s>/][\s\S]*)?$/.test(left)) refuse(nameAt(left));
  return { all, behind: left };
}
function runsOf(inner) {
  const runs = [];
  let left = inner;
  while (left.trim()) {
    const skipped = cut(left, SKIP);
    if (skipped) { [, left] = skipped; continue; }
    const m = cut(left, R);
    if (!m) refuse(nameAt(left));
    const [[, content = ""], rest] = m;
    left = rest;
    const [props, own] = (cut(content, RPR) || [[""], content]).map((x) => (typeof x === "string" ? x : x[0]));
    if (/<w:(?:rPrChange|ins|del)\b/.test(props)) refuse("a tracked change");
    let text = "";
    for (let more = own; more.trim();) {
      const [t, tab, page] = [TEXT, TAB, BREAK].map((rx) => cut(more, rx));
      if (!t && !tab && !page) refuse(nameAt(more));
      if (t) text += unescape(t[0][1] || ""); else if (tab) text += "\t";
      [, more] = t || tab || page;
    }
    const last = runs[runs.length - 1];
    if (last && last.props === props) last.text += text; else if (text) runs.push({ props, text });
  }
  return runs;
}

// ------------------------------------------------------------------ and written
// The formats a citation style gives, each where the schema has it among a run's properties.
const XML = { i: "<w:i/><w:iCs/>", b: "<w:b/><w:bCs/>", sc: "<w:smallCaps/>", u: '<w:u w:val="single"/>', sup: '<w:vertAlign w:val="superscript"/>', sub: '<w:vertAlign w:val="subscript"/>' };
const OWN = /<w:(?:b|bCs|i|iCs|smallCaps|u|vertAlign)(?:\s[^>]*)?\/>/g;
const PLACES = [["b", "i"], ["sc"], ["u"], ["sup", "sub"]];
// What may stand in front of each of these places. Everything else comes behind the last one of them.
const FRONT = ["rStyle rFonts", "caps", "strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight", "effect bdr shd fitText"]
  .map((names) => names.split(" "));
function propertiesFor(run, base) {
  const inner = (PROPERTIES("w:rPr").exec(base) || [, ""])[1] || "";                                         // eslint-disable-line no-sparse-arrays
  const own = inner.replace(OWN, "").match(/<([\w:]+)(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/\1>)/g) || [];
  let out = "";
  PLACES.forEach((flags, k) => {
    out += own.filter((x) => FRONT[k].some((name) => new RegExp(`^<w:${name}[\\s/>]`).test(x))).join("");
    out += flags.filter((f) => run[f]).map((f) => XML[f]).join("");
  });
  out += own.filter((x) => !FRONT.flat().some((name) => new RegExp(`^<w:${name}[\\s/>]`).test(x))).join("");
  return out ? `<w:rPr>${out}</w:rPr>` : "";
}
const runXml = ({ props, text }) => `<w:r>${props}${text.split("\t").map((t) => (t ? `<w:t xml:space="preserve">${escape(t)}</w:t>` : "")).join("<w:tab/>")}</w:r>`;
const paragraphXml = ({ open, props, runs }) => `<w:p${open}>${props}${runs.map(runXml).join("")}</w:p>`;

// The same runs with another number in front.
function renumbered(runs, line) {
  const [was, is] = [runs, line].map((all) => (NUMBER.exec(all.map((r) => r.text).join("")) || ["", ""])[1]);
  let gone = was.length;
  return runs.map((r, k) => {
    const n = Math.min(gone, r.text.length);
    gone -= n;
    return { ...r, text: (k ? "" : is) + r.text.slice(n) };
  }).filter((r) => r.text);
}

// `xml`: what Word gave for the list; `old`: the list's text as Word has it; `runs`: what it should be; `known`: the runs Florilegium wrote the
// last time, if it did; `all`: every entry gets its text again, else only those that changed, and what the person did to the others stays.
// `first`: for a list of one paragraph, what Word gave for that whole paragraph.
// The last paragraph of a list comes without its mark, and Word for Mac gives no style for it then (seen on 2026-12-31). In the document it keeps
// its mark, so that is right, but no other entry may take its look from there: they all looked like body text, in a list inserted again.
// Returns {xml}, or {why} it can't be done.
const LOOKS = /<w:p(?:\s[^>]*?)?>\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/;
export function onePiece(xml, old, runs, { known = null, all = false, first = "" } = {}) {
  const m = /^([\s\S]*<w:body>)([\s\S]*)(<\/w:body>[\s\S]*)$/.exec(String(xml || ""));
  if (!m) return { why: "Word gave the list without a text" };
  let there;
  try { there = paragraphsOf(m[2]); } catch (err) { if (err instanceof Unknown) return { why: err.message }; throw err; }
  const were = old.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const textOf = (p) => p.runs.map((r) => r.text).join("");
  const [own, more] = [there.all.slice(0, were.length), there.all.slice(were.length)];
  if (own.length < were.length || more.length > 1 || more.some(textOf) || own.some((p, i) => bare(textOf(p)) !== bare(were[i]))) {
    return { why: "Word gave the list with another text" };
  }
  const lines = linesOf(runs);
  const looks = own.length > 1 ? own.slice(0, -1).map((p) => p.props) : [(LOOKS.exec((/<w:body>[\s\S]*/.exec(first) || [""])[0]) || [, ""])[1]];       // eslint-disable-line no-sparse-arrays
  const before = new Map((known ? linesOf(known) : []).map((line) => [nameOf(plainText(line)), line]));
  const places = new Map();                            // what an entry says without its number -> the paragraphs that say it
  own.forEach((p, i) => { const name = nameOf(textOf(p)); places.set(name, [...(places.get(name) || []), i]); });
  let near = 0;
  const made = lines.map((line, k) => {
    const name = nameOf(plainText(line));
    const at = (places.get(name) || []).shift();
    if (at !== undefined) near = at;
    // The field starts in the first paragraph and ends in the last one: those keep their place.
    const isLast = k === lines.length - 1;
    const place = own[k === 0 ? 0 : isLast ? own.length - 1 : near];
    const wrote = before.get(name);
    const isSame = at !== undefined && !all && (!wrote || sameRuns(withoutNumber(wrote), withoutNumber(line))) &&
      Boolean(NUMBER.exec(textOf(own[at]))) === Boolean(NUMBER.exec(plainText(line)));
    const base = (own[near].runs.find((r) => r.text.trim()) || { props: "" }).props;
    return { open: at !== undefined && place === own[at] ? place.open : "", props: isLast ? own[own.length - 1].props : looks[Math.min(own.indexOf(place), looks.length - 1)],
      runs: isSame ? renumbered(own[at].runs, line) : line.map((r) => ({ props: propertiesFor(r, base), text: r.text })) };
  });
  return { xml: m[1] + [...made, ...more].map(paragraphXml).join("") + there.behind + m[3] };
}

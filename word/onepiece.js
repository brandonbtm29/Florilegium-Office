// A reference list in one piece: Word gives the list as XML (`getOoxml`), its entries get their new texts in there, and Word takes it back
// (`insertOoxml`). A hundred new numbers are one write and one step for Undo then, and not a hundred. In Word for Windows a list of 136 entries
// took 0.5 s this way and 1.9 s number by number, and typing behind it stayed quick (2026-12-31). No Office here, so it can be tested.
//
// What isn't known stays out: with anything in the XML beside paragraphs, runs, text and tabs (a comment, a link, a picture, a bookmark of the
// person's own), it is written entry by entry, as before. Tracked changes are known: an entry that gets its text again loses them, as it does
// when it is written by itself, and in all others they stay as they are, with their author and date.

import { mergeRuns, plainText } from "./richtext.js?v=0.8.0";
import { NUMBER, bare, linesOf, nameOf, sameLook } from "./entries.js?v=0.8.0";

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
const RPR = PROPERTIES("w:rPr");
const SKIP = /^\s*<w:(?:proofErr|bookmarkEnd|bookmarkStart(?=[^>]*w:name="_(?:GoBack|Hlk)))\b[^>]*\/>/;
const TEXT = /^\s*<w:t(?:\s[^>]*?)?(?:\/>|>([^<]*)<\/w:t>)/;
const TAB = /^\s*<w:tab\s*\/>/;
const BREAK = /^\s*<w:lastRenderedPageBreak\s*\/>/;
// What a tracked change did to a paragraph is in its properties, with the old ones in there too.
const PPR_WHOLE = /^\s*<w:pPr(?:\s*\/>|>(?:<w:pPrChange\b[^>]*>[\s\S]*?<\/w:pPrChange>|[\s\S])*?<\/w:pPr>)/;

// A piece of a paragraph as if its tracked changes were accepted. `isShown`: deleted words still count, as they do in the text that Word gives when it
// shows them in their place.
function settled(piece, isShown = false) {
  return piece.replace(/<w:([pr]PrChange)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:\1>)/g, "")
    .replace(/<w:(?:ins|del|moveFrom|moveTo|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd)\b[^>]*\/>/g, "")
    .replace(/<w:(del|moveFrom)\b[^>]*>([\s\S]*?)<\/w:\1>/g, (_, tag, inner) => (isShown ? inner : ""))
    .replace(/<\/?w:(?:ins|moveTo)\b[^>]*>/g, "").replace(/(<\/?w:)delText\b/g, "$1t");
}
// The words of the tracked changes in a list, to see that they are all there again: "+" what was put in, "-" what was deleted.
export function trackedIn(xml) {
  const words = (tag) => [...String(xml).matchAll(new RegExp(`<w:${tag}\\b(?:[^>]*[^/>])?>([\\s\\S]*?)</w:${tag}>`, "g"))]
    .flatMap(([, inner]) => [...inner.matchAll(PIECE)].map(([, letters]) => (letters === undefined ? "\t" : unescape(letters)))).join("");
  return `+${bare(words("ins") + words("moveTo"))} -${bare(words("del") + words("moveFrom"))}`;
}

// [{open: its attributes, props: its <w:pPr>, runs: [{props, text}], tracked: all behind the <w:pPr> as it is, if there are tracked changes in it, isTracked:
// or in what is said of the paragraph}], and what comes behind the last one.
function paragraphsOf(body, isShown) {
  const all = [];
  let left = body;
  for (let m = cut(left, P); m; m = cut(left, P)) {
    const [[, open, inner = ""], rest] = m;
    left = rest;
    const [[given], own] = cut(inner, PPR_WHOLE) || [[""], inner];
    const [props, known] = [settled(given), settled(own, isShown)];
    if (/<w:sectPr\b/.test(props)) refuse("a section break");
    all.push({ open, props, runs: runsOf(known), tracked: known === own ? "" : own, isTracked: props !== given });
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
    if (/<w:rPrChange\b/.test(content)) refuse("a tracked change");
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

// Only the formats of its text, to know which entries are right as they are: the runs of its entries with a line break in between, or null. What
// stands beside the text, such as a comment, a note or a bookmark, doesn't matter here. `old`: the list's text as Word has it. An entry that can't be told gets
// formats that no style gives, so it is written again.
const [EACH_P, EACH_R] = [/<w:p(?:\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/w:p>)/g, /<w:r(?:\s[^>]*?)?>([\s\S]*?)<\/w:r>/g];
const PIECE = /<w:(?:t|delText)(?:\s[^>]*?)?>([^<]*)<\/|<w:tab\s*\/>/g;
const UNKNOWN = { i: true, b: true, sup: true, sub: true, sc: true, u: true };
// A character style has formats that aren't said here. Only that of a link is known, which Word makes of an address by itself.
const NO_WAY = /<w:rPrChange\b|<w:rStyle(?![^>]*w:val="Hyperlink")\b/;
const isOn = (props, tag) => { const m = new RegExp(`<w:${tag}(\\s[^>]*)?/>`).exec(props); return Boolean(m) && !/w:val="(?:0|false|off|none)"/.test(m[1] || ""); };
function lookOfRun(content) {
  const [all, props = ""] = PROPERTIES("w:rPr").exec(content.trimStart()) || [""];
  const text = [...content.trimStart().slice(all.length).matchAll(PIECE)].map(([, letters]) => (letters === undefined ? "\t" : unescape(letters))).join("");
  return { text, ...(NO_WAY.test(props) ? UNKNOWN : { i: isOn(props, "i"), b: isOn(props, "b"), sc: isOn(props, "smallCaps"), u: isOn(props, "u"),
    sup: /w:val="superscript"/.test(props), sub: /w:val="subscript"/.test(props) }) };
}
export function looksOf(xml, old) {
  const [, body] = /<w:body>([\s\S]*)<\/w:body>/.exec(String(xml || "")) || [];
  if (body === undefined) return null;
  const were = old.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const all = [...body.matchAll(EACH_P)].map(([, inner = ""]) => mergeRuns([...inner.matchAll(EACH_R)].map(([, content]) => lookOfRun(content))));
  if (all.length < were.length) return null;
  return were.flatMap((text, i) => [...(i ? [{ text: "\n" }] : []), ...(bare(plainText(all[i])) === bare(text) ? all[i] : [{ ...UNKNOWN, text }])]);
}

// The paragraph styles that Florilegium's lists and EndNote's have. Their layout belongs to the citation style, so what an entry says of its own there goes when
// a style is chosen: EndNote writes "first line 0" on each of its entries.
export const LIST_STYLES = ["Bibliography", "EndNote Bibliography"];
const OWN_LAYOUT = /<w:(?:ind|spacing)\b[^>]*\/>/g;
// Both may also stand in what is said of the paragraph's mark, where they mean something else.
const beforeMark = (props) => props.split("<w:rPr")[0];
const withoutOwn = (props) => beforeMark(props).replace(OWN_LAYOUT, "") + props.slice(beforeMark(props).length);
// Of a paragraph's properties: the name of its style, or undefined if the package doesn't say.
function namesIn(xml) {
  const names = new Map();
  let usual = "Normal";
  for (const [, about, inner] of xml.matchAll(/<w:style\s([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const [, id] = /w:styleId="([^"]*)"/.exec(about) || [];
    const [, name] = /<w:name\s[^>]*w:val="([^"]*)"/.exec(inner) || [];
    if (id && name) names.set(id, unescape(name));
    if (name && /w:type="paragraph"/.test(about) && /w:default="(?:1|true|on)"/.test(about)) usual = unescape(name);
  }
  return (props) => { const [, id] = /<w:pStyle\s[^>]*w:val="([^"]*)"/.exec(props) || []; return id === undefined ? usual : names.get(id); };
}
// The style that each entry of a list is in, by name, without the first and the last one: Word doesn't say those reliably. Null if the XML can't tell. `isPlain`:
// also if one of them has indents or spacing of its own, or by a numbering. To ask Word for the same, paragraph by paragraph, took about 10 seconds for
// 150 entries (Word for Windows, 2026-12-31).
export function stylesOf(xml, old, { isPlain = false } = {}) {
  const [, body] = /<w:body>([\s\S]*)<\/w:body>/.exec(String(xml || "")) || [];
  const count = old.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/).length;
  if (body === undefined || count < 3) return null;
  const all = [...body.matchAll(EACH_P)].map(([, inner = ""]) => (cut(inner, PPR_WHOLE) || [[""]])[0][0]).slice(0, count);
  if (all.length < count) return null;
  const between = all.slice(1, -1);
  const names = between.map((props) => settled(props)).map(namesIn(xml));
  return names.includes(undefined) || (isPlain && between.some((props) => /<w:(?:ind|spacing|numPr|pPrChange)\b/.test(beforeMark(props)))) ? null : names;
}

// ------------------------------------------------------------------ and written
// The formats a citation style gives, each where the schema has it among a run's properties.
const XML = { i: "<w:i/><w:iCs/>", b: "<w:b/><w:bCs/>", sc: "<w:smallCaps/>", u: '<w:u w:val="single"/>', sup: '<w:vertAlign w:val="superscript"/>', sub: '<w:vertAlign w:val="subscript"/>' };
const OWN = /<w:(?:rStyle|b|bCs|i|iCs|smallCaps|u|vertAlign)(?:\s[^>]*)?\/>/g;        // a style on a few words, such as Strong, would be all over the entry
const PLACES = [["b", "i"], ["sc"], ["u"], ["sup", "sub"]];
// What may stand in front of each of these places. Everything else comes behind the last one of them.
const FRONT = ["rFonts", "caps", "strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight", "effect bdr shd fitText"]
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
const paragraphXml = ({ open, props, runs, tracked }) => `<w:p${open}>${props}${tracked || runs.map(runXml).join("")}</w:p>`;

// The same runs with another number in front.
const numbersOf = (runs, line) => [runs, line].map((all) => (NUMBER.exec(all.map((r) => r.text).join("")) || ["", ""])[1]);
function renumbered(runs, line) {
  const [was, is] = numbersOf(runs, line);
  let gone = was.length;
  return runs.map((r, k) => {
    const n = Math.min(gone, r.text.length);
    gone -= n;
    return { ...r, text: (k ? "" : is) + r.text.slice(n) };
  }).filter((r) => r.text);
}
// The same for an entry with tracked changes in it: everything behind the number stays, letter by letter.
function renumberedTracked({ runs, tracked }, line) {
  const [was, is] = numbersOf(runs, line);
  let [out, left, gone, put] = ["", tracked, was === is ? 0 : was.length, is];
  while (gone) {
    const m = cut(left, SKIP) || cut(left, R);
    if (!m) refuse("a tracked change in the number of an entry");
    const [run] = runsOf(m[0][0]);
    const n = run ? Math.min(gone, run.text.length) : 0;
    const text = run && put + run.text.slice(n);
    if (!run) out += m[0][0]; else if (text) out += runXml({ ...run, text });
    if (run) put = "";
    gone -= n;
    [, left] = m;
  }
  return out + left;
}

// `xml`: what Word gave for the list; `old`: the list's text as Word has it; `runs`: what it should be; `known`: the runs Florilegium wrote the
// last time, if it did; `all`: every entry gets its text again, else only those that changed, and what the person did to the others stays.
// `first`: for a list of one paragraph, what Word gave for that whole paragraph. `restyle`: the list gets the layout of another citation style, so its entries lose
// their own indents and spacing (LIST_STYLES).
// A new entry looks like most of the others, not like the first one: that may have a page break in front of it.
// The last paragraph of a list comes without its mark, and Word for Mac gives no style for it then (seen on 2026-12-31). In the document it keeps
// its mark, so that is right, but no other entry may take its look from there: they all looked like body text, in a list inserted again.
// Returns {xml, tracked: the words of the tracked changes that are still in it (trackedIn), or "", alike: [an entry of the old list, one of the new list], counted from 0,
// whose paragraphs should look the same, or null}, or {why} it can't be done.
const LOOKS = /<w:p(?:\s[^>]*?)?>([\s\S]*)/;
// The most frequent one; of two that are there as often, one that `isBetter`.
function most(all, isBetter = () => false) {
  const count = new Map();
  all.forEach((x) => count.set(x, (count.get(x) || 0) + 1));
  return [...count].reduce((a, b) => (b[1] > a[1] || (b[1] === a[1] && isBetter(b[0]) && !isBetter(a[0])) ? b : a))[0];
}
export function onePiece(xml, old, runs, { known = null, all = false, first = "", restyle = false } = {}) {
  const m = /^([\s\S]*<w:body>)([\s\S]*)(<\/w:body>[\s\S]*)$/.exec(String(xml || ""));
  if (!m) return { why: "Word gave the list without a text" };
  try {
    // Deleted words are in Word's text of the list or not, depending on how it shows them.
    const ways = settled(m[2]) === settled(m[2], true) ? [false] : [false, true];
    for (const isShown of ways) {
      const made = inPiece(m, paragraphsOf(m[2], isShown), old, runs, { known, all, first, restyle });
      if (made) return made;
    }
    return { why: "Word gave the list with another text" };
  } catch (err) { if (err instanceof Unknown) return { why: err.message }; throw err; }
}
function inPiece([xml, front, , end], there, old, runs, { known, all, first, restyle }) {
  const were = old.replace(/[\r\n\v]+$/, "").split(/\r\n?|\n/);
  const textOf = (p) => p.runs.map((r) => r.text).join("");
  const [own, more] = [there.all.slice(0, were.length), there.all.slice(were.length)];
  if (own.length < were.length || more.length > 1 || more.some(textOf) || own.some((p, i) => bare(textOf(p)) !== bare(were[i]))) return null;
  const lines = linesOf(runs);
  const [, start = ""] = LOOKS.exec((/<w:body>[\s\S]*/.exec(first) || [""])[0]) || [];
  const looks = own.length > 1 ? own.slice(0, -1).map((p) => p.props) : [settled((cut(start, PPR_WHOLE) || [[""]])[0][0])];
  const nameIn = namesIn(xml);
  const isListLook = (props) => LIST_STYLES.includes(nameIn(props));
  if (restyle) looks.forEach((props, i) => { if (isListLook(props)) looks[i] = withoutOwn(props); });
  const before = new Map((known ? linesOf(known) : []).map((line) => [nameOf(plainText(line)), line]));
  const places = new Map();                            // what an entry says without its number -> the paragraphs that say it
  own.forEach((p, i) => { const name = nameOf(textOf(p)); places.set(name, [...(places.get(name) || []), i]); });
  const bases = own.map((p) => propertiesFor({}, (p.runs.find((r) => r.text.trim()) || { props: "" }).props));
  const usual = { props: most(looks.length > 1 ? looks.slice(1) : looks, isListLook), base: most(bases) };
  const made = lines.map((line, k) => {
    const name = nameOf(plainText(line));
    const at = (places.get(name) || []).shift();
    // The field starts in the first paragraph and ends in the last one: those keep their place.
    const isLast = k === lines.length - 1;
    const place = k === 0 ? 0 : isLast ? own.length - 1 : at;
    const wrote = before.get(name);
    const isSame = at !== undefined && !all && (!wrote || sameLook(wrote, line)) && Boolean(NUMBER.exec(textOf(own[at]))) === Boolean(NUMBER.exec(plainText(line)));
    const props = isLast ? own[own.length - 1].props : k === 0 ? looks[0] : at > 0 && at < looks.length ? looks[at] : usual.props;
    const base = at === undefined ? usual.base : bases[at];
    if (isSame && own[at].isTracked) refuse("a tracked change of a whole paragraph");
    return { open: at !== undefined && place === at ? own[at].open : "", props, tracked: isSame && own[at].tracked ? renumberedTracked(own[at], line) : "",
      runs: isSame ? renumbered(own[at].runs, line) : line.map((r) => ({ props: propertiesFor(r, base), text: r.text })) };
  });
  const tracked = made.map((p) => p.tracked).join("");
  // The second entry, if it looks as the second one did; else one that looks like most of them. Not the first one, and the last one only of two.
  const isSecond = Math.min(own.length, made.length) < 3 || made[1].props === looks[1];
  const alike = isSecond ? [1, 1] : [looks, made.slice(0, -1).map((p) => p.props)].map((all) => all.indexOf(usual.props, 1));
  return { xml: front + [...made, ...more].map(paragraphXml).join("") + there.behind + end, tracked: tracked && trackedIn(tracked), alike: alike.includes(-1) ? null : alike };
}

// Zotero's citation format in Word documents, read and written. No Office here, so it can be tested.
//
// Florilegium has no format of its own in Word: a document it cites in is a Zotero document, so a coauthor can
// refresh it in Zotero, and Florilegium can refresh what Zotero wrote.
//
//   a citation         a Word field with the code " ADDIN ZOTERO_ITEM CSL_CITATION {json} "
//   the reference list a Word field with the code " ADDIN ZOTERO_BIBL {json} CSL_BIBLIOGRAPHY "
//   the settings       custom properties ZOTERO_PREF_1, _2, ...: XML cut into pieces of 255 characters
//
// While it runs, Zotero remembers a document by the session ID in the settings: its style, its citations by their IDs, and the
// details of papers that aren't in Zotero. Between two of its own Refreshes it reads only citations whose ID is new to it. So
// what Florilegium changes needs a new ID, or Zotero goes on with what it remembers (seen in Zotero 10.0.11, December 2026):
// - another style or language, newer details of a paper, two papers joined into one, or the first layout of the list: a new
//   session ID. With the old one, Zotero stopped with "experienced an error updating your document" at the next citation, put
//   the old details back, listed the paper twice again, or set the layout again.
// - a citation with other papers, pages, addresses or details: a new citation ID. With the old one, a paper taken out came back.
//
// The space at both ends of a code is part of the format: Zotero's plugins search for " ADDIN ZOTERO_". Zotero writes
// only the JSON keys listed below and drops all others, so nothing here depends on an extra key.

export const SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json";
export const ITEM_URI = "urn:florilegium:item:";       // Florilegium's address for one of its references
export const PREF_KEY = "ZOTERO_PREF";
export const MAX_PROPERTY = 255;
export const DATA_VERSION = "3";
export const EMPTY_LIST = { uncited: [], omitted: [], custom: [] };

const PROPERTY_KEYS = ["custom", "unsorted", "formattedCitation", "plainCitation", "dontUpdate", "noteIndex"];
const ITEM_KEYS = ["locator", "label", "suppress-author", "author-only", "prefix", "suffix", "ignoreRetraction"];
const STYLE_SITE = /^https?:\/\/(?:www\.)?zotero\.org\/styles\/([^/?#]+)\/?$/;
const ITEM_SITE = /^https?:\/\/(?:www\.)?zotero\.org\/(?:users|groups)\/(?:local\/)?[^/]+\/items\/([A-Z0-9]{8})\/?$/;

const copy = (v) => JSON.parse(JSON.stringify(v));

// Like Zotero's own IDs: 8 letters and digits, without the ones that look alike.
export function randomId(length = 8) {
  const abc = "23456789ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz";
  let s = "";
  while (s.length < length) s += abc.charAt(Math.floor(Math.random() * abc.length));
  return s;
}

// ------------------------------------------------------------------ field codes
// What kind of citation field a code is: "citation", "bibliography", "temp" (left by an insert in Zotero that was cut
// short), "endnote" (EndNote's citations, which only EndNote reads), "unfinished" (what Florilegium's own citations start as, in
// document.js: in the text only if Undo stopped there), or null for every other field. Codes are accepted without their
// leading space (LibreOffice drops it), and so are Mendeley Desktop's, as in Zotero.
// A quote of the person's own that only starts like it is theirs.
const UNFINISHED = /^\s*QUOTE\s+"?\[\?\]"?(?:\s*\\[*#@!]\s*\w*)*\s*$/i;
export function fieldKind(raw) {
  if (UNFINISHED.test(raw)) return "unfinished";
  const m = /^\s*ADDIN\s+([^{]*)/.exec(String(raw || ""));
  if (!m) return null;
  const head = m[1];
  if (/^ZOTERO_BIBL\b/.test(head) || /\bCSL_BIBLIOGRAPHY\b/.test(head)) return "bibliography";
  if (/^ZOTERO_(ITEM|CITATION)\b/.test(head) || /\bCSL_CITATION\b/.test(head)) return "citation";
  if (/^ZOTERO_/.test(head)) return "temp";
  if (/^EN\.CITE(?!\.DATA)/.test(head)) return "endnote";
  return null;
}

// From the first "{" to the last "}", as Zotero cuts it out.
function jsonPart(raw) {
  const s = String(raw);
  const a = s.indexOf("{");
  return a < 0 ? "{}" : s.slice(a, s.lastIndexOf("}") + 1);
}

// A citation field's data: {data} or {problem}. Older spellings that Zotero still reads are brought up to date.
export function parseCitation(raw) {
  let data;
  try { data = JSON.parse(jsonPart(raw)); } catch { return { problem: "its data can't be read" }; }
  if (data.CITATIONITEMS || data.CITATIONID) return { problem: "Word's All Caps formatting damaged its data" };
  if (!Array.isArray(data.citationItems) || !data.citationItems.length) return { problem: "it names no reference" };
  data.properties = data.properties || {};
  // Mendeley Desktop notes a text of the person's own beside its own one.
  const { manualFormatting, plainTextFormattedCitation } = data.mendeley || {};
  if (manualFormatting && plainTextFormattedCitation && !data.properties.plainCitation) data.properties.plainCitation = plainTextFormattedCitation;
  for (const it of data.citationItems) {
    if (it.uri) { it.uris = [...new Set([].concat(it.uris || [], it.uri))]; delete it.uri; }
    if (typeof it.uris === "string") it.uris = [it.uris];
    if (!Array.isArray(it.uris)) it.uris = [];
    if (it.locatorType) { it.label = it.locatorType; delete it.locatorType; }
    if (it.suppressAuthor) { it["suppress-author"] = it.suppressAuthor; delete it.suppressAuthor; }
  }
  return { data };
}

// The JSON exactly as Zotero would write it: its keys, in its order, and nothing else.
export function citationJson(data) {
  const pick = (from, keys) => Object.fromEntries(keys.filter((k) => from[k] !== undefined).map((k) => [k, from[k]]));
  return JSON.stringify({
    citationID: data.citationID,
    properties: pick(data.properties || {}, PROPERTY_KEYS),
    citationItems: data.citationItems.map((it) => (
      { id: it.id, uris: it.uris, itemData: it.itemData, ...pick(it, ITEM_KEYS) })),
    schema: SCHEMA,
  });
}
export const citationCode = (data) => ` ADDIN ZOTERO_ITEM CSL_CITATION ${citationJson(data)} `;

// The reference list's settings, made in Zotero: `uncited` and `omitted` are lists of references (each a list of
// URIs), `custom` pairs a reference with the text typed for it. Returns {data} or {problem}.
export function parseList(raw) {
  let data;
  try { data = JSON.parse(jsonPart(raw)); } catch { return { problem: "its settings can't be read" }; }
  for (const key of ["uncited", "omitted", "custom"]) {
    if (data[key] === undefined) data[key] = [];
    if (!Array.isArray(data[key])) return { problem: "its settings come from a very old Zotero" };
  }
  return { data };
}
export function listCode(data = EMPTY_LIST) {
  const { uncited, omitted, custom } = data;
  return ` ADDIN ZOTERO_BIBL ${JSON.stringify({ uncited, omitted, custom })} CSL_BIBLIOGRAPHY `;
}

// A new citation. `items`: [{id, uris, itemData}]. Its text is `text` until the first Refresh.
export function newCitation(items, text = "[?]") {
  return {
    citationID: randomId(),
    properties: { formattedCitation: text, plainCitation: text, noteIndex: 0 },
    citationItems: items.map((it) => ({ id: it.id, uris: it.uris, itemData: it.itemData })),
  };
}

// ------------------------------------------------------------------ references
// What a document carries for a reference: without the abstract and the person's own notes (coauthors get this file).
export { itemForDocument } from "../shared/private.js?v=0.7.0";

// The Florilegium ID in a reference's URIs, if it has one. A reference imported from Zotero has the ID "RZ" and its
// Zotero key, so a citation Zotero made of it is found in Florilegium too.
export function florilegiumId(uris) {
  for (const u of uris || []) if (String(u).startsWith(ITEM_URI)) return String(u).slice(ITEM_URI.length);
  for (const u of uris || []) { const m = ITEM_SITE.exec(String(u)); if (m) return "RZ" + m[1]; }
  return null;
}

// Whether Zotero takes a cited paper's details from the document, because the paper isn't in a library of its own. Then it
// gives the paper an ID of two parts, "KxZF4zDP/t0v8m8p2", also one from a coauthor's Zotero, which has a Zotero address too.
// (Until it writes that ID, a coauthor's paper looks like one of its own.)
export const onlyInDocument = ({ id, uris }) => String(id).includes("/") || !(uris || []).some((u) => ITEM_SITE.test(String(u)));

const normalDoi = (doi) => String(doi || "").trim().toLowerCase().replace(/^https?:\/\/(dx\.)?doi\.org\//, "");
const yearOf = (d) => String((((d.issued || {})["date-parts"] || [])[0] || [])[0] || "");

// The same work in two libraries: the same DOI, or, where one of them has none, the same title, year and first author.
export function sameWork(a, b) {
  if (!a || !b || a.type !== b.type) return false;
  if (a.DOI && b.DOI) return normalDoi(a.DOI) === normalDoi(b.DOI);
  const words = (t) => String(t || "").replace(/<[^>]+>/g, "").replace(/[^\p{L}\p{N}]+/gu, " ").trim().toLowerCase();
  const facts = (d) => [words(d.title), yearOf(d), words(((d.author || [])[0] || {}).family)];
  const [x, y] = [facts(a), facts(b)];
  return x.every((v, i) => v && v === y[i]);
}

// The names a cited reference goes by. Two citations that share one cite the same reference (Zotero compares URIs too).
export function namesOf(item) {
  const names = [];
  for (const uri of (item.uris || []).map(String)) {
    names.push("uri:" + uri);
    const key = uri.startsWith(ITEM_URI) ? (/^RZ([A-Z0-9]{8})$/.exec(uri.slice(ITEM_URI.length)) || [])[1]
      : (ITEM_SITE.exec(uri) || [])[1];
    if (key) names.push("key:" + key);
  }
  if (!names.length) {
    const d = item.itemData || {};
    names.push(d.DOI ? "doi:" + normalDoi(d.DOI) : `work:${d.type}|${d.title}|${yearOf(d)}|${d.title ? "" : item.id}`);
  }
  return names;
}

// ------------------------------------------------------------------ styles
// "american-chemical-society" for http://www.zotero.org/styles/american-chemical-society, else null: only styles in
// Zotero's collection can be refreshed by a coauthor without installing a file.
export function styleName(id) { return (STYLE_SITE.exec(String(id || "")) || [])[1] || null; }
export const styleAddress = (name) => `http://www.zotero.org/styles/${name}`;

// ------------------------------------------------------------------ the document's settings (ZOTERO_PREF_n)
const ENTITIES = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
export const unescapeXml = (s) => String(s).replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (all, hex, dec, name) => (
  hex ? String.fromCodePoint(parseInt(hex, 16)) : dec ? String.fromCodePoint(Number(dec))
    : name in ENTITIES ? ENTITIES[name] : all));
export const escapeXml = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;");

function attributes(tag) {
  const out = {};
  for (const m of String(tag || "").matchAll(/([\w:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    out[m[1]] = unescapeXml(m[2] !== undefined ? m[2] : m[3]);
  }
  return out;
}

// The settings from the document's custom properties ([{key, value}]): null if there are none, else {style: {id,
// locale, hasBibliography, bibliographyStyleHasBeenSet}, prefs, sessionID, zoteroVersion}, or {problem}.
export function parsePrefs(properties) {
  const pieces = [];
  for (const { key, value } of properties) {
    const m = /^ZOTERO_PREF_(\d+)$/i.exec(key);
    if (m) pieces.push([Number(m[1]), String(value)]);
  }
  if (!pieces.length) return null;
  const text = pieces.sort((a, b) => a[0] - b[0]).map((p) => p[1]).join("");
  if (text.startsWith("{")) {                          // data version 4: the same as JSON
    try {
      const d = JSON.parse(text);
      return { style: { id: d.style.styleID, locale: d.style.locale || "", hasBibliography: Boolean(d.style.hasBibliography),
        bibliographyStyleHasBeenSet: Boolean(d.style.bibliographyStyleHasBeenSet) },
      prefs: d.prefs || {}, sessionID: d.sessionID, zoteroVersion: d.zoteroVersion || "" };
    } catch { return { problem: "unreadable" }; }
  }
  const data = /<data\b[^>]*>/.exec(text);
  if (!data) return { problem: "unreadable" };
  const version = attributes(data[0])["data-version"];
  if (version !== DATA_VERSION) return { problem: Number(version) > 4 ? "newer" : "older" };
  const style = attributes((/<style\b[^>]*>/.exec(text) || [])[0]);
  const prefs = {};
  for (const m of text.matchAll(/<pref\b[^>]*>/g)) {
    const a = attributes(m[0]);
    if (a.name) prefs[a.name] = a.value === "true" ? true : a.value === "false" ? false : a.value;
  }
  return {
    style: { id: style.id || "", locale: style.locale || "", hasBibliography: style.hasBibliography === "1",
      bibliographyStyleHasBeenSet: style.bibliographyStyleHasBeenSet === "1" },
    prefs,
    sessionID: attributes((/<session\b[^>]*>/.exec(text) || [])[0]).id || "",
    zoteroVersion: attributes(data[0])["zotero-version"] || "",
  };
}

// `automaticJournalAbbreviations` would make Zotero print its own abbreviations and pass over the ones Florilegium gives.
export function newPrefs() {
  return { style: { id: "", locale: "", hasBibliography: true, bibliographyStyleHasBeenSet: false },
    prefs: { fieldType: "Field", automaticJournalAbbreviations: false }, sessionID: randomId(), zoteroVersion: "Florilegium" };
}

export function prefsXml(p) {
  const prefs = Object.entries(p.prefs).filter(([, v]) => v)
    .map(([k, v]) => `<pref name="${escapeXml(k)}" value="${escapeXml(v)}"/>`).join("");
  return `<data data-version="${DATA_VERSION}" zotero-version="${escapeXml(p.zoteroVersion || "Florilegium")}">` +
    `<session id="${escapeXml(p.sessionID)}"/><style id="${escapeXml(p.style.id)}" ` +
    (p.style.locale ? `locale="${escapeXml(p.style.locale)}" ` : "") +
    `hasBibliography="${p.style.hasBibliography ? 1 : 0}" ` +
    `bibliographyStyleHasBeenSet="${p.style.bibliographyStyleHasBeenSet ? 1 : 0}"/>` +
    (prefs ? `<prefs>${prefs}</prefs>` : "<prefs/>") + "</data>";
}

// The settings as custom properties: [{key: "ZOTERO_PREF_1", value}, ...].
export function prefsProperties(p) {
  const text = prefsXml(p);
  const out = [];
  for (let i = 0; i < text.length; i += MAX_PROPERTY) {
    out.push({ key: `${PREF_KEY}_${out.length + 1}`, value: text.slice(i, i + MAX_PROPERTY) });
  }
  return out;
}

// ------------------------------------------------------------------ what Florilegium keeps beside Zotero's data
// The style's own text (and its language), in one custom XML part, so the document refreshes with Florilegium closed.
// Zotero has its own copy of its styles and ignores this part.
export const EXTRAS_NS = "urn:florilegium:word:1";
export const extrasXml = (extras) => `<florilegium xmlns="${EXTRAS_NS}">${escapeXml(JSON.stringify(extras))}</florilegium>`;
export function parseExtras(xml) {
  const m = /<florilegium\b[^>]*>([\s\S]*)<\/florilegium>/.exec(String(xml || ""));
  if (!m) return {};
  try { return JSON.parse(unescapeXml(m[1])) || {}; } catch { return {}; }
}

// Finds a document's citations again after people have edited around them, and works out what Refresh writes.
// No Office here, so it can be tested.
//
// Three things say where a citation is, from the surest down:
//   1. the link on its marker, which carries the reference IDs and travels with copied and pasted text;
//   2. the text the marker was given at the last Refresh (tag TEXTS), when the link is gone or links are off;
//   3. its place among the box's markers, for boxes from before 0.3.0, which don't store the text.
// A stored citation that none of them finds was deleted by hand. It is dropped and reported, never silently. When it
// can't be told which of two citations a marker is, nothing is changed and that is reported.

import { findMarkers, idsFromLink } from "./citations.js?v=0.8.0";

export const NEW_MARKER = "[?]";

const key = (ids) => ids.slice().sort().join("\n");          // the order inside one marker makes no difference to it
const same = (a, b) => key(a) === key(b);
const isNumeric = (t) => { const m = findMarkers(t); return m.length === 1 && m[0].length === t.length; };
const bracketed = (t) => /^[[(].*[\])]$/.test(t);
const bare = (a) => String(a || "").split("#")[0].replace(/\/+$/, "").toLowerCase();

function linkIds(address) {
  try { return idsFromLink(address); } catch { return []; }
}

// The same address, however the program writes it back (capital letters in the host, %20 for a space).
export function sameAddress(a, b) {
  if (a === b) return true;
  const norm = (s) => { try { return decodeURIComponent(String(s || "")); } catch { return String(s || ""); } };
  const cut = (s) => { const m = /^([a-z]+:\/\/[^/]*)(.*)$/i.exec(norm(s)); return m ? m[1].toLowerCase() + m[2] : norm(s); };
  return cut(a) === cut(b);
}

// Is this what someone made of the marker `want`, such as "(Kim et al., 2020, p. 5)", or words of their own? `n`: how many papers
// it cites, for a marker that nobody knows the text of.
function looksEdited(t, want, n = 1) {
  if (/[\r\n\v]/.test(t)) return false;
  if (!want) return bracketed(t) && t.length <= 60 + 60 * n;
  if (t.length > want.length + 40) return false;
  if (bracketed(t)) return true;
  const mine = wordsIn(want);
  const theirs = wordsIn(t);
  const foreign = theirs.filter((w) => !mine.includes(w));
  return !foreign.length || (foreign.length < theirs.length && foreign.length <= 2);
}

const wordsIn = (s) => (s.match(/\p{L}{2,}/gu) || []).map((w) => w.toLowerCase());

// The rest of a marker whose link covers only a piece of it, such as "[3, " of "[3, xx4]": the place [start, end] from
// bracket to bracket in the same line, or null. `texts`: what the marker can say; more than two words that aren't in
// there are the person's own, and stay.
function wholePlace(text, start, end, texts) {
  const piece = text.slice(start, end);
  const more = (piece.match(/[[(]/g) || []).length - (piece.match(/[\])]/g) || []).length;
  let [a, b] = [start, end];
  if (more === 1) {
    const m = /^[^[\](){}\r\n\v]{0,60}[\])]/.exec(text.slice(end));
    if (!m) return null;
    b = end + m[0].length;
  } else if (more === -1) {
    const m = /[[(][^[\](){}\r\n\v]{0,60}$/.exec(text.slice(0, start));
    if (!m) return null;
    a = start - m[0].length;
  } else return null;
  const mine = texts.flatMap(wordsIn);
  return wordsIn(text.slice(a, b)).filter((w) => !mine.includes(w)).length <= 2 ? [a, b] : null;
}

// Is `t`, from bracket to bracket, what is left of the marker `want` after someone typed in it? For when PowerPoint doesn't
// report its link at all until the file is saved. It must still have the marker's look: "[3, xx4]" for numbers, one of
// the names for author and year. "(see below)" is the person's own.
function isDamaged(t, want) {
  const theirs = wordsIn(t);
  if (!want || isNumeric(want)) return /^\[[^\]]*\d[^\]]*\]$/.test(t) && t.length <= 40 && theirs.length <= 2;
  const mine = wordsIn(want);
  const names = mine.filter((w) => w.length > 2 && !["and", "und"].includes(w));
  return t.length <= want.length + 40 && theirs.some((w) => names.includes(w)) && theirs.filter((w) => !mine.includes(w)).length <= 2;
}

// The box's citation links in reading order: [{start, length, text, ids, address, parts}]. `links`: [{start, length,
// text, address, at}] as the program gives them (`at`: its place in the program's list). A marker whose link came in
// several parts is one again, also when PowerPoint gives only pieces of it after a word was typed into it (until the
// file is saved), and equal markers side by side are two. `known(ids)`: the texts these IDs' markers have.
// null when links can't be read, or don't fit the text.
function citationLinks(links, text, idsOf, known) {
  if (!links) return null;
  const out = [];
  for (const l of links) {
    const ids = idsOf(l);
    if (!ids.length) continue;
    let start = l.start;
    if (typeof l.text === "string" && text.substr(start, l.length) !== l.text) {
      const places = [];
      for (let i = text.indexOf(l.text); l.text && i >= 0; i = text.indexOf(l.text, i + 1)) places.push(i);
      if (!places.length) return null;
      start = places.sort((a, b) => Math.abs(a - l.start) - Math.abs(b - l.start))[0];
    }
    out.push({ start, length: l.length, ids, address: l.address, parts: [l.at] });
  }
  out.sort((a, b) => a.start - b.start);
  const whole = (l) => {
    const t = text.substr(l.start, l.length);
    return findMarkers(t).length > 0 || known(l.ids).some((w) => t.includes(w));
  };
  for (const l of out) {
    const place = whole(l) ? null : wholePlace(text, l.start, l.start + l.length, known(l.ids));
    if (!place || out.some((o) => o !== l && !same(o.ids, l.ids) && o.start < place[1] && o.start + o.length > place[0])) continue;
    [l.start, l.length] = [place[0], place[1] - place[0]];
  }
  out.sort((a, b) => a.start - b.start);
  const joined = [];
  for (const l of out) {
    const last = joined[joined.length - 1];
    const end = last ? last.start + last.length : -1;
    if (last && same(last.ids, l.ids) && (end > l.start || (end === l.start && !(whole(last) && whole(l))))) {
      last.length = Math.max(last.length, l.start + l.length - last.start);
      last.parts.push(...l.parts);
    } else joined.push(l);
  }
  const real = joined.flatMap((l) => {
    const t = text.substr(l.start, l.length);
    const w = known(l.ids).find((x) => t === x.repeat(Math.round(t.length / x.length)));
    const n = w ? t.length / w.length : 1;
    return Array.from({ length: n }, (_x, i) => ({ ...l, start: l.start + (i * l.length) / n, length: l.length / n, text: w || t }));
  }).filter((l) => l.text.trim());
  return real.filter((l) => /[\p{L}\p{N}?]/u.test(l.text) || !real.some((o) => o !== l && same(o.ids, l.ids)));
}

// Everything in a text that reads like a marker: [{index, length, text, nth}] in reading order, for numbers in brackets
// and for the given texts, the longest first where two overlap. `nth` counts those with the same text.
function lookalikes(text, texts) {
  const all = findMarkers(text).map((m) => ({ index: m.index, length: m.length, text: m.text }));
  for (const t of new Set(texts)) {
    if (!t || isNumeric(t)) continue;
    for (let i = text.indexOf(t); i >= 0; i = text.indexOf(t, i + t.length)) all.push({ index: i, length: t.length, text: t });
  }
  all.sort((a, b) => a.index - b.index || b.length - a.length);
  const out = [];
  const count = {};
  for (const c of all) {
    const last = out[out.length - 1];
    if (last && last.index + last.length > c.index) continue;
    count[c.text] = (count[c.text] || 0) + 1;
    out.push({ ...c, nth: count[c.text] - 1 });
  }
  return out;
}

// Finds one text box's citations. The box: {text, clusters (tag CITES), texts and others (tag TEXTS), addresses (tag
// LINKS), links (see citationLinks; null: can't be read)}. `expected(ids)`: the marker text these IDs have elsewhere.
// Returns:
//   marks    [{index, length, ids, k, state, link}] in reading order. `k`: which stored citation (null: a copy).
//            state "ok"; "edited": the text was changed by hand; "words": the link sits on other words, so the marker
//            goes after them (length 0); "unsure": can't be told apart, leave it.
//   dropped  [{ids, text}] stored citations whose marker is gone
//   unsure   [{clusters, texts, places: [[index, length]]}] markers left alone, and what they could be
export function matchBox({ text: raw, clusters = [], texts = [], others = [], addresses = [], links = null },
  expected = () => null) {
  const text = String(raw || "");
  const known = (k) => (typeof texts[k] === "string" && texts[k]) || null;
  const free = new Set(clusters.keys());
  const marks = [];
  const taken = [];                                          // [from, to] places that are spoken for
  const isTaken = (i, n) => taken.some(([a, b]) => i < b && i + n > a);

  // 1. Links.
  const found = citationLinks(links, text, (l) => {
    const ids = linkIds(l.address);
    if (ids.length) return ids;
    const t = text.substr(l.start, l.length).trim();         // a program that drops what follows "#"
    const k = clusters.findIndex((_c, i) => addresses[i] && bare(addresses[i]) === bare(l.address)
      && (isNumeric(t) || (known(i) && looksEdited(t, known(i)))));
    return k < 0 ? [] : clusters[k];
  }, (ids) => [expected(ids), ...clusters.map((c, k) => (same(c, ids) ? known(k) : null))].filter(Boolean));
  for (const l of found || []) taken.push([l.start, l.start + l.length]);
  for (const l of found || []) {
    const ks = [...free].filter((k) => same(clusters[k], l.ids));
    const k = ks.find((i) => known(i) && l.text.includes(known(i))) ?? ks[0] ?? null;
    if (k !== null) free.delete(k);
    const want = (k !== null && known(k)) || expected(l.ids);
    const m = { ids: l.ids, k, state: "ok", index: l.start, length: l.length, link: { address: l.address, parts: l.parts } };
    const numbers = !want || isNumeric(want) ? findMarkers(l.text) : [];
    const body = l.text.trim();
    const bodyAt = l.start + l.text.indexOf(body);
    if (want && l.text.includes(want)) Object.assign(m, { index: l.start + l.text.indexOf(want), length: want.length });
    else if (numbers.length) {
      Object.assign(m, { index: l.start + numbers[0].index, length: numbers[0].length, state: want ? "edited" : "ok" });
    } else if (looksEdited(body, want, l.ids.length)) Object.assign(m, { index: bodyAt, length: body.length, state: want ? "edited" : "ok" });
    else {
      const end = bodyAt + body.length;
      const next = want ? [end, end + 1].find((i) => text.startsWith(want, i) && (i === end || /\s/.test(text[end]))) : undefined;
      if (next !== undefined && !isTaken(next, want.length)) {
        Object.assign(m, { index: next, length: want.length });
        taken.push([next, next + want.length]);
      } else Object.assign(m, { index: end, length: 0, state: "words", words: body });
    }
    m.link.exact = m.index === l.start && m.length === l.length;
    marks.push(m);
  }

  // 2. Texts, outside the links.
  const all = new Set(clusters.map((_c, k) => known(k)).filter(Boolean));
  const seen = lookalikes(text, [...all]);
  let rest = seen.filter((c) => !isTaken(c.index, c.length));
  const use = (c) => { rest = rest.filter((x) => x !== c); };
  const place = (c, ids, k, state) => { marks.push({ ids, k, state, index: c.index, length: c.length, link: null }); use(c); };
  const unsure = [];
  const doubt = (ks, cs) => {
    ks.forEach((k) => {
      free.delete(k);
      marks.push({ ids: clusters[k], k, state: "unsure", index: cs[0].index, length: 0, link: null });
    });
    unsure.push({ clusters: ks.map((k) => clusters[k]), texts: cs.map((c) => c.text), places: cs.map((c) => [c.index, c.length]) });
    cs.forEach(use);
  };
  // What was typed by hand and told before, by its place among equal ones, if none of those came or went since.
  for (const [t, nth] of others) {
    const markers = clusters.filter((_c, k) => known(k) === t).length;
    if (seen.filter((c) => c.text === t).length !== markers + others.filter((o) => o[0] === t).length) continue;
    rest.filter((c) => c.text === t && c.nth === nth).forEach(use);
  }
  for (const t of all) {
    const cs = rest.filter((c) => c.text === t);
    const ks = [...free].filter((k) => known(k) === t);
    if (!cs.length || !ks.length) continue;
    if (cs.length === ks.length || ks.every((k) => same(clusters[k], clusters[ks[0]]))) {
      ks.slice(0, cs.length).forEach((k, i) => { free.delete(k); place(cs[i], clusters[k], k, "ok"); });
    } else doubt(ks, cs);
  }
  const before = others.map(([t]) => t);
  for (const c of rest.slice()) {
    const i = before.indexOf(c.text);
    if (i >= 0) { before.splice(i, 1); use(c); }
  }
  for (const c of rest.slice()) {                            // a copy of a marker of this box, without its link
    const ks = c.text === NEW_MARKER ? [] : clusters.flatMap((_x, k) => (known(k) === c.text ? [k] : []));
    if (ks.length && ks.every((k) => same(clusters[k], clusters[ks[0]]))) place(c, clusters[ks[0]], null, "ok");
  }

  // Markers someone typed in, when their link isn't reported.
  const torn = [...text.matchAll(/[[(][^[\](){}\r\n\v]{1,160}[\])]/g)].map((x) => ({ index: x.index, length: x[0].length, text: x[0] }))
    .filter((c) => !isTaken(c.index, c.length) && !marks.some((m) => m.index < c.index + c.length && m.index + m.length > c.index)
      && !seen.some((s) => s.index < c.index + c.length && s.index + s.length > c.index));
  for (const c of torn) {
    const ks = [...free].filter((k) => isDamaged(c.text, known(k)));
    if (!ks.length) continue;
    const rivals = torn.filter((o) => o !== c && !marks.some((m) => m.index === o.index) && ks.some((k) => isDamaged(o.text, known(k))));
    if (ks.length === rivals.length + 1 || ks.every((k) => same(clusters[k], clusters[ks[0]]))) {
      free.delete(ks[0]);
      place(c, clusters[ks[0]], ks[0], "edited");
    } else { doubt(ks, [c, ...rivals]); break; }
  }

  // 3. Places: what is left, between the markers already found.
  const dropped = [];
  const lose = (k) => { free.delete(k); dropped.push({ ids: clusters[k], text: known(k), k }); };
  const sure = marks.filter((m) => m.k !== null && m.state !== "unsure").sort((a, b) => a.index - b.index);
  const inOrder = sure.every((m, i) => !i || m.k > sure[i - 1].k);
  const fences = [{ k: -1, index: -1 }, ...(inOrder ? sure : []), { k: Infinity, index: Infinity }];
  for (let i = 1; i < fences.length; i++) {
    const [a, b] = [fences[i - 1], fences[i]];
    const cs = rest.filter((c) => c.index > a.index && c.index < b.index);
    const ks = [...free].filter((k) => k > a.k && k < b.k);
    const loose = ks.filter((k) => !(found && known(k) && addresses[k]));   // its link would still be there
    ks.filter((k) => !loose.includes(k)).forEach(lose);
    if (!cs.length) loose.forEach(lose);
    else if (loose.length === cs.length) loose.forEach((k, j) => { free.delete(k); place(cs[j], clusters[k], k, known(k) ? "edited" : "ok"); });
    else if (loose.length) doubt(loose, cs);
  }

  marks.sort((a, b) => a.index - b.index || (a.k ?? Infinity) - (b.k ?? Infinity));
  dropped.sort((a, b) => a.k - b.k);
  return { marks, dropped, unsure };
}

// Reads a whole deck. `boxes`: text boxes, each {slide, top, left} plus what matchBox needs; slides are counted from
// 0 in the order they appear. Returns {boxes: [matchBox's answer for each], order: [IDs by first use], number: {id: n},
// perSlide: {slide: [IDs cited on it]}}.
export function planDeck(boxes) {
  const texts = new Map();
  for (const b of boxes) {
    (b.clusters || []).forEach((c, k) => { const t = (b.texts || [])[k]; if (t && t !== NEW_MARKER) texts.set(key(c), t); });
  }
  // A deck that had links and shows none now: the program doesn't tell, so nothing is concluded from it.
  const ours = (b, l) => linkIds(l.address).length || (b.addresses || []).some((a) => a && bare(a) === bare(l.address));
  const working = boxes.some((b) => (b.links || []).some((l) => ours(b, l)))
    || !boxes.some((b) => (b.addresses || []).some(Boolean));
  const matched = boxes.map((b) => matchBox(working ? b : { ...b, links: null }, (ids) => texts.get(key(ids)) || null));
  // A copy from another talk has that talk's number: nobody changed it by hand.
  const given = new Set(boxes.flatMap((b) => (b.clusters || []).map((c, k) => `${key(c)}\n${(b.texts || [])[k]}`)));
  matched.forEach((m, i) => m.marks.forEach((x) => {
    if (x.k === null && x.state === "edited" && given.has(`${key(x.ids)}\n${boxes[i].text.substr(x.index, x.length)}`)) x.state = "ok";
  }));
  const order = [];
  const number = {};
  const perSlide = {};
  boxes.map((b, i) => i)
    .sort((x, y) => boxes[x].slide - boxes[y].slide || boxes[x].top - boxes[y].top || boxes[x].left - boxes[y].left)
    .forEach((i) => matched[i].marks.forEach((m) => m.ids.forEach((id) => {
      if (!(id in number)) { order.push(id); number[id] = order.length; }
      const list = perSlide[boxes[i].slide] || (perSlide[boxes[i].slide] = []);
      if (!list.includes(id)) list.push(id);
    })));
  return { boxes: matched, order, number, perSlide };
}

// What Refresh does to one text box. `textFor(ids)`: the marker's text (null: leave it as it is, "": take it out); `addressFor(ids)`:
// its link (null: links are off). Returns:
//   unlink  places in the program's list of links to remove, last first, before anything else
//   texts   [{index, length, text}] last one first, for the text as it is now
//   links   [{index, length, address, n}] for the text after that; `n`: the citation's place in `after`
//   after   [{ids, text, address}] the box's citations once this is done; `address`: the link it already has
//   repairs [{kind: "restored" or "words", was, now, ids}]
//   others  [[text, nth]] what still reads like a marker and isn't one, such as "[18]" typed by hand, to remember;
//           `nth`: its place among equal texts
//   extra   [text] those of them that weren't there before
export function boxWork(box, match, textFor, addressFor) {
  const text = String(box.text || "");
  const addresses = box.addresses || [];
  const unlink = [];
  const texts = [];
  const links = [];
  const after = [];
  const repairs = [];
  const placed = [];                                         // [index, length] of each marker once this is done
  let shift = 0;
  for (const m of match.marks) {
    const stored = m.k === null ? null : addresses[m.k] || null;
    if (m.state === "unsure") { after.push({ ids: m.ids, text: (box.texts || [])[m.k] || null, address: stored }); continue; }
    const now = text.substr(m.index, m.length);
    const want = textFor(m.ids) ?? (m.length ? now : NEW_MARKER);
    const changed = now !== want;
    const lead = !m.length && m.index > 0 && !/[\s([]/.test(text[m.index - 1]) ? " " : "";
    const address = addressFor ? addressFor(m.ids) : null;
    const linked = m.link ? m.link.exact && (sameAddress(m.link.address, address) || stored === address)
      : !box.links && stored === address;
    // A marker that goes after words is written together with their last letter: a range without letters at the end of
    // a text box is one that PowerPoint may not know.
    if (changed && !m.length && m.index) texts.unshift({ index: m.index - 1, length: 1, text: text[m.index - 1] + lead + want });
    else if (changed) texts.unshift({ index: m.index, length: m.length, text: lead + want });
    if (m.link && !m.link.exact && (address || !want || m.state === "words")) unlink.push(...m.link.parts);
    const setLink = Boolean(address) && (changed || !linked);
    if (setLink) links.push({ index: m.index + shift + lead.length, length: want.length, address, n: after.length });
    if (m.state === "words") repairs.push({ kind: "words", was: m.words, now: want, ids: m.ids });
    else if (m.state === "edited" && changed) repairs.push({ kind: "restored", was: now, now: want, ids: m.ids });
    const had = m.state === "words" ? null : m.link ? m.link.address : stored;
    after.push({ ids: m.ids, text: want, address: address ? (setLink ? null : address) : had });
    placed.push([m.index + shift + lead.length, want.length]);
    shift += (changed ? lead.length + want.length - m.length : 0);
  }
  unlink.sort((a, b) => b - a);

  const written = texts.reduce((t, e) => t.slice(0, e.index) + e.text + t.slice(e.index + e.length), text);
  const moved = (i) => i + texts.reduce((n, e) => n + (e.index < i ? e.text.length - e.length : 0), 0);
  placed.push(...match.unsure.flatMap((u) => u.places).map(([i, n]) => [moved(i), n]));
  const told = (box.others || []).map(([t]) => t);
  const extra = [];
  const others = [];
  for (const c of lookalikes(written, after.map((a) => a.text))) {
    if (placed.some(([a, n]) => c.index < a + n && c.index + c.length > a)) continue;
    const i = told.indexOf(c.text);
    if (i >= 0) told.splice(i, 1); else extra.push(c.text);
    others.push([c.text, c.nth]);
  }
  return { unlink, texts, links, after, repairs, extra, others };
}

// Where a new citation typed at `where` goes among the stored ones (their marker may be gone: Refresh still has to
// report those, so they stay).
export function placeForNew(match, where) {
  const before = match.marks.filter((m) => m.k !== null && m.index < where).map((m) => m.k);
  if (before.length) return Math.max(...before) + 1;
  const later = match.marks.filter((m) => m.k !== null).map((m) => m.k);
  return later.length ? Math.min(...later) : 0;
}

// The tag TEXTS: {texts, others}, see matchBox and boxWork.
export function parseTexts(value) {
  try {
    const v = JSON.parse(value || "{}");
    const list = (x) => (Array.isArray(x) ? x : []);
    return { texts: list(v.texts), others: list(v.others).filter((o) => Array.isArray(o)) };
  } catch { return { texts: [], others: [] }; }
}

// Instant Formatting: while it is on, a text marker you type or paste, a citation you move and one you delete are taken care of a
// quiet moment later, without a click. It is on or off for each document. No Office here, so it can be tested.
//
// It must never be in the way:
// - It looks once nothing has changed for a while, and only updates when there is a new marker or the citations are others, or
//   in another order. Its own changes don't count.
// - Looking means that Word hands over every citation. In a long document that can take a while, so the pause grows with it: at
//   most a fifth of the time goes into looking. A marker doesn't have to wait that long: the paragraphs that changed are read
//   first, which is quick.
// - Nothing happens while a button is at work, and nothing while Zotero is in the middle of something.
// - It asks nothing. A citation changed by hand waits for the next click on Update.
// - Undo stays undone: a marker that an Undo has brought back isn't made a citation again until the person clicks Update. Word takes an
//   update back in several steps; on the way nothing happens, until something shows that the person has gone on writing.

import { parseCitation } from "./zotero.js?v=0.8.0";

// What decides whether there is something to do: {cites: what is cited, in order, markers: [the text of each], back: [the text of each
// marker an Undo has brought back], halfway: [the text of each marker an Undo has brought back while its citation is still there],
// unsure: [those that may be there by such an Undo], zotero: how many fields Zotero has in the text while it is at work}.
// `d`: document.js's readDocument, with the markers.
export function signatureOf(d) {
  const texts = (keep) => d.markers.filter(keep).map((m) => m.text);
  return { cites: citesOf(d.citations.map((c) => c.raw)), markers: texts((m) => m.twin !== "undone"), back: texts((m) => m.back),
    halfway: texts((m) => m.twin === "undone" || m.isHalfway), unsure: texts((m) => m.twin === "unsure"), zotero: (d.other || {}).temp || 0 };
}
export const citesOf = (raws) => raws.map(cited).join("\n");
const same = (a, b) => a.cites === b.cites && [...a.markers].sort().join("\n") === [...b.markers].sort().join("\n");
// What is in the first list and not in the second one, one for one.
const without = (list, others) => { const rest = [...others]; return list.filter((x) => { const i = rest.indexOf(x); if (i >= 0) rest.splice(i, 1); return i < 0; }); };

// Without what an update writes itself: Undo of that is no change. It also puts papers of one author and year in another order (inLetterOrder in cite.js).
const HOW = ["locator", "label", "prefix", "suffix", "suppress-author", "author-only"];
function cited(raw) {
  const { data, problem } = parseCitation(raw);
  if (problem) return raw;
  const papers = data.citationItems.map((it) => JSON.stringify([it.uris[0] || it.id, ...HOW.map((k) => it[k])]));
  return (data.properties.unsorted ? papers : papers.sort()).join();
}

// `look()`: the document's signature; `peek(paragraphs)`: the text markers in some paragraphs, or null if Word can't tell; `update()`:
// does what Update does, without windows, and returns the same (session.js). What counts are `cites`, what the document cites then, and
// the markers it left as text: those it left because Florilegium was closed or they were changing (`offline`, `again`) are tried again.
const PATIENCE = 5;                                     // so often it tries the same again, or waits for Zotero
export function createInstant({ look, update, peek = async () => null, quiet = 2000, longest = 30000, clock = Date.now,
  later = (f, ms) => setTimeout(f, ms), forget = clearTimeout }) {
  let on = false;
  let known = null;                                    // the signature after the last look
  let zotero = 0;                                      // fields Zotero has left for good, in an insert that was cut short
  let waited = 0;                                      // how often it has waited for Zotero to finish
  let changed = new Set();                             // the paragraphs that changed since the last look, by Word's names
  let pause = quiet;
  let paused = null;                                   // {at, cites}: the look that found an Undo halfway
  let failed = null;                                   // {at: signature, times, why}, while the last update didn't work
  let took = null;                                     // how long the last look and the last update took, in ms
  let timers = [];
  let last = Promise.resolve();
  const alone = (job) => { const done = last.then(job); last = done.catch(() => {}); return done; };

  function stop() { timers.forEach(forget); timers = []; }
  function plan() {
    stop();
    if (!on) return;
    timers.push(later(() => { stop(); alone(check); }, pause));
    if (pause > quiet && !failed) timers.push(later(() => { alone(glance); }, quiet));
  }

  async function measured() {
    const start = clock();
    changed = new Set();
    const now = await look();
    took = { look: clock() - start };
    pause = Math.min(longest, Math.max(quiet, 4 * took.look));
    return now;
  }

  // After an update or a button. What it says itself counts: what the person did in the meantime is new at the next look.
  async function remember(result) {
    const { cites, markers } = result || {};
    const now = cites === undefined || (!markers && !known) ? await look() : { cites };
    const left = markers ? markers.left.filter((m) => !m.offline && !m.again).map((m) => m.text) : (known || now).markers;
    // An update that has to come again (`cites: null`) still has to after a button that says nothing about the citations.
    known = { cites: cites === undefined && known && known.cites === null ? null : now.cites, markers: left };
  }

  // Is there a new marker in what changed? Then there is no need to wait for the long pause.
  async function glance() {
    if (!on || !known || !changed.size) return;
    const mine = timers;
    const markers = await peek([...changed]);
    if (!markers) { changed = new Set(); return; }     // one of them is gone, and would be in the way the next time too
    if (mine !== timers || !markers.some((text) => !known.markers.includes(text))) return;      // or there is a newer change
    stop();
    await check();
  }

  // It didn't work: the next change tries again, more and more seldom.
  function fail(at, why, isOffline = false) {
    failed = { at, times: failed && at && failed.at && same(failed.at, at) ? failed.times + 1 : 1, why, isOffline };
    pause = Math.min(longest, pause * 2 ** failed.times);
  }

  async function check() {
    if (!on) return;
    let now = null;
    try {
      now = await measured();
      if (known && now.zotero > zotero && waited < PATIENCE) {  // it is at work, or was cut short
        waited += 1;
        pause = Math.min(longest, pause * 2 ** waited);
        plan();
        return;
      }
      zotero = now.zotero;
      waited = 0;
      const news = known ? without(now.markers, known.markers) : [];
      // One that an Undo brought back before says nothing of the same words typed now.
      const typed = without(news, [...(known ? without(now.back, known.markers) : now.back), ...now.unsure]);
      // One Update has seen, and left there, is in the way no longer.
      const halves = [...now.halfway, ...(known ? without(now.unsure, known.markers) : [])];
      const at = JSON.stringify([now.markers, now.halfway]);
      const goesOn = Boolean(paused) && paused.at === at && paused.cites !== now.cites;    // a citation deleted or moved since
      paused = halves.length ? { at, cites: now.cites } : null;
      if (paused && !typed.length && !goesOn) return;
      const isUndo = news.length > 0 && !typed.length && !goesOn;
      if (known === null || isUndo || (!typed.length && now.cites === known.cites)) { known = now; failed = null; return; }
      // It writes something each time, which is a change again: without an end it would go on by itself.
      if (failed && !failed.isOffline && failed.times >= PATIENCE && failed.at && same(failed.at, now)) return;
      const start = clock();
      const result = await update();
      took.update = clock() - start;
      await remember(result);
      const left = (result && result.markers && result.markers.left) || [];
      if (left.some((m) => m.offline)) fail(now, "Florilegium isn't running", true);
      else if (left.some((m) => m.again)) fail(now, "a text marker changed meanwhile");
      else if (result && (result.odd || []).length) {  // an Undo in the middle of it, say
        fail(now, "a citation or the list isn't as it was written");
        known = { ...known, cites: null };
      }
      else failed = null;
    } catch (err) { fail(now || known, (err && err.message) || String(err)); }                   // Word is busy, or refuses it
  }

  return {
    // The document's setting. Turned on, what is in the document now counts as seen.
    set(value) {
      on = Boolean(value);
      [known, failed, paused] = [null, null, null];
      [zotero, waited] = [0, 0];
      plan();
      return on ? alone(check) : last;
    },
    isOn: () => on,
    // Word says that something in the document changed, in these paragraphs if it says so.
    touched(paragraphs = []) {
      if (on) paragraphs.forEach((id) => changed.add(id));
      plan();
    },
    // What a button does to the document goes through here: never at the same time as an update of its own, and what it did
    // counts as seen.
    async during(job) {
      return alone(async () => {
        const result = await job();
        if (on) { try { await remember(result); } catch { /* the next look sees it */ } }
        return result;
      });
    },
    // The same for what only reads: its turn comes when nothing else is at work.
    wait: (job) => alone(job),
    // For Details.
    times: () => (took ? `the last look took ${took.look} ms${took.update === undefined ? "" : `, the update ${took.update} ms`}; it waits ` +
      `${pause} ms after a change${failed ? `; the last one didn't work (${failed.times}): ${failed.why}` : ""}` : ""),
  };
}

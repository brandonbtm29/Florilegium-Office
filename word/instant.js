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
// - Undo stays undone: when the document is back at what an update started from, it isn't made again. Word takes an update back
//   in several steps; on the way it is left alone.

import { parseCitation } from "./zotero.js?v=0.8.0";

// What decides whether there is something to do: {cites: what is cited, in order, markers: [the text of each], halfway: an Undo stopped
// between a marker and its citation, unsure: [the text of each marker that may be there by such an Undo]}. null while Zotero is at
// work (it leaves fields of its own in the text meanwhile).
// `d`: document.js's readDocument, with the markers.
export function signatureOf(d) {
  if (d.other && d.other.temp) return null;
  const texts = (markers) => markers.map((m) => m.text);
  return { cites: d.citations.map((c) => cited(c.raw)).join("\n"), markers: texts(d.markers.filter((m) => m.twin !== "undone")),
    halfway: d.markers.some((m) => m.twin === "undone" || d.unfinished > 0), unsure: texts(d.markers.filter((m) => m.twin === "unsure")) };
}
const same = (a, b) => a.cites === b.cites && [...a.markers].sort().join("\n") === [...b.markers].sort().join("\n");

// Without what an update writes itself: Undo of that is no change.
const HOW = ["locator", "label", "prefix", "suffix", "suppress-author", "author-only"];
function cited(raw) {
  const { data, problem } = parseCitation(raw);
  return problem ? raw : JSON.stringify(data.citationItems.map((it) => [it.uris[0] || it.id, ...HOW.map((k) => it[k])]));
}

// `look()`: the document's signature, or null for "not now"; `peek(paragraphs)`: the text markers in some paragraphs, or null if Word
// can't tell; `update()`: does what Update does, without windows, and returns the same (session.js): what counts are the markers it
// left as text.
export function createInstant({ look, update, peek = async () => null, quiet = 2000, longest = 30000, clock = Date.now,
  later = (f, ms) => setTimeout(f, ms), forget = clearTimeout }) {
  let on = false;
  let known = null;                                    // the signature after the last look
  let started = null;                                  // the one its last update started from
  let changed = new Set();                             // the paragraphs that changed since the last look, by Word's names
  let pause = quiet;
  let failed = false;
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

  // After an update or a button: the citations as they are now, and the markers that were left. One that came in meanwhile is
  // new at the next look.
  async function remember(result) {
    const now = await look();
    if (now) known = { cites: now.cites, markers: result && result.markers ? result.markers.left.map((m) => m.text) : now.markers };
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

  async function check() {
    if (!on) return;
    try {
      const now = await measured();
      failed = false;
      if (now === null) { plan(); return; }
      // One Update has seen, and left there, is in the way no longer.
      if (now.halfway || (known && now.unsure.some((text) => !known.markers.includes(text)))) return;
      if (known === null || same(now, known) || (started && same(now, started))) { known = now; return; }
      const start = clock();
      const result = await update();
      took.update = clock() - start;
      await remember(result);
      started = now;
    } catch {                                          // Florilegium is closed, or Word is busy: the next change tries again
      failed = true;
      pause = Math.min(longest, 2 * pause);
    }
  }

  return {
    // The document's setting. Turned on, what is in the document now counts as seen.
    set(value) {
      on = Boolean(value);
      known = null;
      started = null;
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
      `${pause} ms after a change` : ""),
  };
}

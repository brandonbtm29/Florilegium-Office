// Instant Formatting: while it is on, a text marker you type or paste, a citation you move and one you delete are taken care of a
// quiet moment later, without a click. It is on or off for each document. No Office here, so it can be tested.
//
// It must never be in the way:
// - It looks once nothing has changed for a while, and only updates when there is a new marker or the citations are others, or
//   in another order. Its own changes don't count.
// - Looking means that Word hands over every citation. In a long document that can take a while, so the pause grows
//   with it: at most a tenth of the time goes into looking.
// - Nothing happens while a button is at work, and nothing while Zotero is in the middle of something.
// - It asks nothing. A citation changed by hand waits for the next click on Update.
// - Undo stays undone: when the document is back at what an update started from, it isn't made again.

// What decides whether there is something to do: {cites: which citations stand where, markers: [the text of each]}. null while
// Zotero is at work (it leaves fields of its own in the text meanwhile). `d`: document.js's readDocument; `markers`: its
// readMarkers.
export function signatureOf(d, markers) {
  if (d.other && d.other.temp) return null;
  return { cites: d.citations.map((c) => hash(c.raw)).join(" "), markers: markers.map((m) => m.text) };
}
const same = (a, b) => a.cites === b.cites && [...a.markers].sort().join("\n") === [...b.markers].sort().join("\n");

function hash(text) {
  let h = 0;
  for (let i = 0; i < text.length; i += 1) h = (Math.imul(h, 31) + text.charCodeAt(i)) | 0;
  return `${text.length}.${h >>> 0}`;
}

// `look()`: the document's signature, or null for "not now"; `update()`: does what Update does, without windows, and
// returns the same (session.js): what counts are the markers it left as text.
export function createInstant({ look, update, quiet = 2000, longest = 60000, clock = Date.now,
  later = (f, ms) => setTimeout(f, ms), forget = clearTimeout }) {
  let on = false;
  let known = null;                                    // the signature after the last look
  let started = null;                                  // the one its last update started from
  let pause = quiet;
  let timer = null;
  let last = Promise.resolve();
  const alone = (job) => { const done = last.then(job); last = done.catch(() => {}); return done; };

  function plan() {
    if (timer !== null) forget(timer);
    timer = on ? later(() => { timer = null; alone(check); }, pause) : null;
  }

  async function measured() {
    const start = clock();
    const now = await look();
    pause = Math.min(longest, Math.max(quiet, 10 * (clock() - start)));
    return now;
  }

  // After an update or a button: the citations as they are now, and the markers that were left. One that came in meanwhile is
  // new at the next look.
  async function remember(result) {
    const now = await look();
    if (now) known = { cites: now.cites, markers: result && result.markers ? result.markers.left.map((m) => m.text) : now.markers };
  }

  async function check() {
    if (!on) return;
    try {
      const now = await measured();
      if (now === null) { plan(); return; }
      if (known === null || same(now, known) || (started && same(now, started))) { known = now; return; }
      await remember(await update());
      started = now;
    } catch {                                          // Florilegium is closed, or Word is busy: the next change tries again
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
    // Word says that something in the document changed.
    touched: plan,
    // What a button does to the document goes through here: never at the same time as an update of its own, and what it did
    // counts as seen.
    async during(job) {
      return alone(async () => {
        const result = await job();
        if (on) { try { await remember(result); } catch { /* the next look sees it */ } }
        return result;
      });
    },
  };
}

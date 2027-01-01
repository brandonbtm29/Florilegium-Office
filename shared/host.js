// How the tab's buttons work, for Word and PowerPoint alike: they do their job without opening anything, and a small
// window comes only when there is something to choose, to read or to wait for.
//
// A job returns what there is to say: {lines: [{text, kind}], questions, stopped}. `kind` "problem" means the person has to
// know; other lines are left out when all went well. What was told once isn't told again after every citation, only when
// the person asks for it (`asked`, the Update button). Unless it has happened again: such a line has `isEvent`, like a citation that
// was taken out. `offer`: a choice for the window (window.js), and `onOffered` is called when it is shown.

/* global Office */

export const SLOW = 2500;                              // ms before a window says that it is still working

const problem = (text) => ({ asked: true, lines: [{ text, kind: "problem" }] });
const matters = (r) => [...((r && r.lines) || []).filter((l) => l.kind === "problem").map((l) => l.text),
  ...((r && r.questions) || []).map((q) => JSON.stringify(q))];
export const needsReading = (r, known = new Set()) => Boolean(r && (r.stopped || r.always ||
  matters(r).some((m) => r.asked || !known.has(m))));

// `windows`: dialog.js; `messageOf(err)`: Word's or PowerPoint's error in words.
export function createHost({ windows, messageOf = (err) => (err && err.message) || String(err), slowAfter = SLOW }) {
  let busy = false;
  let clicked = 0;                                     // when a button was clicked last
  let clicks = 0;                                      // and how often one was
  let asked = 0;                                       // how many windows were asked for
  let progress = "";
  let slow = null;                                     // the timer of the window that says it is still working
  let hasLeft = false;                                 // the job at work has closed our windows (`handOver`)
  let next = null;                                     // a click that came while another job ran, and must not be left out: {job, text}
  let isLast = false;                                  // the job at work is such a click itself: another one like it would do the same again
  let isBehind = false;                                // no window may open while the job at work runs, so nothing says that it does
  let later = null;                                    // the window that was asked for meanwhile: a function that opens it
  const known = new Set();                             // what the person was told already

  // `keep`: the job opened a window of its own.
  async function finish(result) {
    const news = needsReading(result, known);
    const events = new Set(((result && result.lines) || []).filter((l) => l.isEvent).map((l) => l.text));
    matters(result).filter((m) => !events.has(m)).forEach((m) => known.add(m));
    if (news && result.onOffered) result.onOffered();
    if (news) await windows.show("report", result);
    else if (!(result && result.keep)) await windows.close();
  }

  // `behind`: it leaves whatever window is open alone, also when it takes long.
  async function attempt(job, text, behind = false) {
    progress = text;
    if (!behind) slow = setTimeout(() => { windows.show("progress", { text: progress }).catch(() => {}); }, slowAfter);
    try { return await job(); } catch (err) { console.error(err); return problem(messageOf(err)); } finally { clearTimeout(slow); }
  }
  // The job that waited, right after the one before and before any other click. What the first one had to say is told together with what this
  // one says: a window for each would close the other.
  async function thenNext(first) {
    if (!next) return first;
    const { job, text } = next;
    next = null;
    isLast = true;
    const second = await attempt(job, text);
    const now = (second && second.lines) || [];
    // Whether the document is saved is said once: what the first one says of it is over.
    const isOver = (l) => now.some((x) => x.text === l.text || (x.isOfSaving && l.isOfSaving));
    const lines = ((first && first.lines) || []).filter((l) => l.kind === "problem" && !isOver(l) && (first.asked || !known.has(l.text)));
    const both = { ...second, keep: Boolean((first && first.keep) || (second && second.keep)) };
    return thenNext(lines.length ? { ...both, asked: true, lines: [...lines, ...now] } : both);
  }

  // Runs a button's job. A second click while it runs is left out: the first one does the same. With `always` it doesn't, and comes after it,
  // unless that one is an `always` job itself.
  // A click while a `behind` job runs waits for its end too: nothing on the screen says why it does nothing. The last one counts.
  async function run(job, text = "Working…", { always = false, behind = false } = {}) {
    if (busy && (isBehind ? behind : !always || isLast)) return null;
    clicked = Date.now();
    clicks += 1;
    if (busy) { next = { job, text }; later = null; return null; }
    busy = true;
    isLast = always;
    isBehind = behind;
    hasLeft = false;
    const first = await attempt(job, text, behind);
    isBehind = false;
    const result = await thenNext(first);
    busy = false;
    await finish(result);
    const then = later;
    later = null;
    if (then && !windows.isOpen()) await then();       // an open one says what went wrong
    return result;
  }

  // Office opens a window of its own now, such as for the name of a new document. Ours would stand in its way.
  async function handOver() {
    clearTimeout(slow);
    hasLeft = true;
    await windows.makeWay();
  }

  // A job a window asked for. What goes wrong is told in that window, which stays, so the person can try again. If they have closed it meanwhile,
  // another one says it.
  async function runFromWindow(job) {
    if (busy) throw new Error("Florilegium is still working on the last click. Try again in a moment.");
    busy = true;
    isLast = false;
    hasLeft = false;
    let result;
    let failed = "";
    try { result = await job(); } catch (err) { console.error(err); failed = messageOf(err); }
    if (failed && !next && !hasLeft && windows.isOpen()) { busy = false; throw new Error(failed); }
    result = await thenNext(failed ? problem(failed) : result);
    busy = false;
    await finish(result);
    return null;
  }

  // Closes our windows, and lets none open that was asked for and is still waiting for its data.
  async function clear() {
    asked += 1;
    await windows.makeWay();
  }

  // Opens a window; `data` may take a moment, and may fail. `view` may depend on it. Of two clicks in that moment the later one counts:
  // the window would start again with what was typed in it gone.
  async function open(view, data) {
    if (busy && !isBehind) return;
    clicked = Date.now();
    clicks += 1;
    if (busy) { later = () => open(view, data); next = null; return; }
    const mine = (asked += 1);
    let d;
    try { d = await data(); } catch (err) {
      console.error(err);
      if (mine === asked) await windows.show("report", problem(messageOf(err)));
      return;
    }
    if (mine !== asked) return;
    await windows.show(typeof view === "function" ? view(d) : view, d);
  }

  return { run, runFromWindow, handOver, clear, open, tell: (text) => { progress = text; windows.tell(text); }, get busy() { return busy; }, get clicked() { return clicked; }, get clicks() { return clicks; } };
}

// Opens a page of the web in the browser. Office on the web has no call of its own for that.
export function openPage(url) {
  const { ui, requirements } = Office.context;
  if (requirements && requirements.isSetSupported("OpenBrowserWindowApi", "1.1")) ui.openBrowserWindow(url);
  else window.open(url, "_blank", "noopener");
}

// Asks Florilegium itself to come forward, with a paper selected if `id` is given.
export async function goToFlorilegium({ connection, library, id = "" }) {
  const { base, status } = connection;
  if (!base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
  if (!(status && status.api >= 2)) throw new Error("This needs Florilegium 0.13.0 or later: click Update in Florilegium.");
  await library.show(base, id);
  return null;
}

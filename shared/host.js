// How the tab's buttons work, for Word and PowerPoint alike: they do their job without opening anything, and a small
// window comes only when there is something to choose, to read or to wait for.
//
// A job returns what there is to say: {lines: [{text, kind}], questions, stopped}. `kind` "problem" means the person has to
// know; other lines are left out when all went well.

export const SLOW = 2500;                              // ms before a window says that it is still working

const problem = (text) => ({ lines: [{ text, kind: "problem" }] });
export const needsReading = (r) => Boolean(r && (r.stopped || r.always || (r.questions || []).length ||
  (r.lines || []).some((l) => l.kind === "problem")));

// `windows`: dialog.js; `messageOf(err)`: Word's or PowerPoint's error in words.
export function createHost({ windows, messageOf = (err) => (err && err.message) || String(err), slowAfter = SLOW }) {
  let busy = false;
  let progress = "";

  // `keep`: the job opened a window of its own.
  async function finish(result) {
    if (needsReading(result)) await windows.show("report", result);
    else if (!(result && result.keep)) await windows.close();
  }

  // Runs a button's job. A second click while it runs is left out: the first one does the same.
  async function run(job, text = "Working…") {
    if (busy) return null;
    busy = true;
    progress = text;
    const slow = setTimeout(() => { windows.show("progress", { text: progress }).catch(() => {}); }, slowAfter);
    let result;
    try { result = await job(); } catch (err) { console.error(err); result = problem(messageOf(err)); }
    clearTimeout(slow);
    busy = false;
    await finish(result);
    return result;
  }

  // A job a window asked for. What goes wrong is told in that window, which stays, so the person can try again.
  async function runFromWindow(job) {
    if (busy) throw new Error("Florilegium is still working on the last click. Try again in a moment.");
    busy = true;
    let result;
    try { result = await job(); } catch (err) { console.error(err); throw new Error(messageOf(err)); } finally { busy = false; }
    await finish(result);
    return null;
  }

  // Opens a window; `data` may take a moment, and may fail.
  async function open(view, data) {
    if (busy) return;
    let d;
    try { d = await data(); } catch (err) { console.error(err); await windows.show("report", problem(messageOf(err))); return; }
    await windows.show(view, d);
  }

  return { run, runFromWindow, open, tell: (text) => { progress = text; windows.tell(text); }, get busy() { return busy; } };
}

// Asks Florilegium itself to come forward, with a paper selected if `id` is given.
export async function goToFlorilegium({ connection, library, id = "" }) {
  const { base, status } = connection;
  if (!base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
  if (!(status && status.api >= 2)) throw new Error("This needs Florilegium 0.13.0 or later: click Update in Florilegium.");
  await library.show(base, id);
  return null;
}

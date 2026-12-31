// How the tab's buttons work, for Word and PowerPoint alike: they do their job without opening anything, and a small
// window comes only when there is something to choose, to read or to wait for.
//
// A job returns what there is to say: {lines: [{text, kind}], questions, stopped}. `kind` "problem" means the person has to
// know; other lines are left out when all went well. What was told once isn't told again after every citation, only when
// the person asks for it (`asked`, the Update button).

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
  let showsProgress = false;
  let next = null;                                     // a click that came while another job ran, and must not be left out
  const known = new Set();                             // what the person was told already

  // `keep`: the job opened a window of its own.
  async function finish(result) {
    const news = needsReading(result, known);
    matters(result).forEach((m) => known.add(m));
    if (news) await windows.show("report", result);
    else if (!(result && result.keep)) await windows.close();
  }

  const afterwards = async () => {
    const job = next;
    next = null;
    if (job) await job();
  };

  // Runs a button's job. A second click while it runs is left out: the first one does the same. With `always` it doesn't, and comes after it.
  async function run(job, text = "Working…", { always = false } = {}) {
    if (busy) {
      if (always) next = () => run(job, text);
      return null;
    }
    busy = true;
    clicked = Date.now();
    clicks += 1;
    progress = text;
    showsProgress = false;
    slow = setTimeout(() => { showsProgress = true; windows.show("progress", { text: progress }).catch(() => {}); }, slowAfter);
    let result;
    try { result = await job(); } catch (err) { console.error(err); result = problem(messageOf(err)); }
    clearTimeout(slow);
    busy = false;
    await finish(result);
    await afterwards();
    return result;
  }

  // Office opens a window of its own now, such as for the name of a new document. Ours would stand in its way.
  async function handOver() {
    clearTimeout(slow);
    if (showsProgress) await windows.close();
    showsProgress = false;
  }

  // A job a window asked for. What goes wrong is told in that window, which stays, so the person can try again.
  async function runFromWindow(job) {
    if (busy) throw new Error("Florilegium is still working on the last click. Try again in a moment.");
    busy = true;
    let result;
    try { result = await job(); } catch (err) { console.error(err); throw new Error(messageOf(err)); } finally { busy = false; }
    await finish(result);
    await afterwards();
    return null;
  }

  // Opens a window; `data` may take a moment, and may fail. `view` may depend on it. Of two clicks in that moment the later one counts:
  // the window would start again with what was typed in it gone.
  async function open(view, data) {
    if (busy) return;
    clicked = Date.now();
    clicks += 1;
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

  return { run, runFromWindow, handOver, open, tell: (text) => { progress = text; windows.tell(text); }, get busy() { return busy; }, get clicked() { return clicked; }, get clicks() { return clicks; } };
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

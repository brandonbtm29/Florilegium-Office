// Timers that ring in time while the add-in's page is out of sight. On a Mac the page's own timers don't: the longer a page is
// hidden, the later they ring, many seconds late in the end (WebKit). A worker's timers aren't slowed down like that. Both are
// set, and the first one that rings counts.

const waiting = new Map();                             // id -> {f, own, due}
let last = 0;
let late = null;                                       // how late the last one rang, and who rang it, for Details
let worker = null;
try {
  worker = new Worker(new URL("./clock-worker.js?v=0.7.0", import.meta.url));
  worker.onmessage = ({ data }) => ring(data, "worker");
  worker.onerror = () => { worker = null; };
} catch { /* only the page's timers then */ }

function ring(id, who) {
  const t = waiting.get(id);
  if (!t) return;
  forget(id);
  late = { ms: Date.now() - t.due, who };
  t.f();
}

export function later(f, ms) {
  const id = last += 1;
  waiting.set(id, { f, own: setTimeout(() => ring(id, "page"), ms), due: Date.now() + ms });
  if (worker) worker.postMessage({ id, ms });
  return id;
}
export function forget(id) {
  const t = waiting.get(id);
  if (t) clearTimeout(t.own);
  waiting.delete(id);
}
export const howLate = () => (late ? `${late.ms} ms late (${late.who})` : "");

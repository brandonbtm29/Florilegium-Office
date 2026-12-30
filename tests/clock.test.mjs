// The clock for timers while the add-in's page is out of sight: the page's own timers may ring much too late then.
import { test } from "node:test";
import assert from "node:assert/strict";

// A clock whose timers ring when the test says so: {page: [f], worker: [id], ring(id)}.
async function clock(WorkerLike) {
  const s = { page: [], worker: [], ring: null };
  if (WorkerLike) globalThis.Worker = WorkerLike(s); else delete globalThis.Worker;
  const { later, forget, howLate } = await import(`../shared/clock.js?test=${Math.random()}`);
  const real = globalThis.setTimeout;
  return Object.assign(s, { howLate, forget, later: (f, ms) => {
    globalThis.setTimeout = (g) => { s.page.push(g); };
    try { return later(f, ms); } finally { globalThis.setTimeout = real; }
  } });
}
const ticker = (s) => class {
  constructor() { s.ring = (id) => this.onmessage({ data: id }); }
  postMessage({ id }) { s.worker.push(id); }
};

test("whoever rings first counts, the worker or the page, and it rings once", async () => {
  const s = await clock(ticker);
  let rang = 0;
  assert.equal(s.howLate(), "");
  s.later(() => { rang += 1; }, 5);
  s.ring(s.worker[0]);
  assert.equal(rang, 1);
  assert.match(s.howLate(), /^-?\d+ ms late \(worker\)$/);
  s.page[0]();
  assert.equal(rang, 1);
  s.later(() => { rang += 1; }, 5);
  s.page[1]();
  s.ring(s.worker[1]);
  assert.equal(rang, 2);
  assert.match(s.howLate(), /\(page\)$/);
});

test("without a worker the page's timers do", async () => {
  for (const none of [null, () => class { constructor() { throw new Error("no"); } }, () => class { postMessage() { this.onerror(); } }]) {
    const s = await clock(none);
    let rang = 0;
    s.later(() => { rang += 1; }, 5);
    s.page[0]();
    assert.equal(rang, 1);
  }
});

test("a timer that was taken away doesn't ring", async () => {
  const s = await clock(ticker);
  s.forget(s.later(() => assert.fail(), 5));
  s.page[0]();
  s.ring(s.worker[0]);
});

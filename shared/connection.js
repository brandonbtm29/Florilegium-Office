// Finds Florilegium on this computer.
//
// Florilegium listens on 127.0.0.1 only, so nothing outside this computer can reach it:
//   https://127.0.0.1:23121  needed by desktop PowerPoint for Mac, whose WebKit blocks plain http from an https page
//   http://127.0.0.1:23120   works in desktop PowerPoint for Windows and in PowerPoint for the web (Edge, Chrome)
// HTTPS is tried first. Some browsers hold the first request until the person allows this page to reach apps on
// this computer, so the wait is long and `onSlow` lets the pane say why it is waiting.

export const ADDRESSES = ["https://127.0.0.1:23121", "http://127.0.0.1:23120"];

export async function findFlorilegium({
  fetchImpl = globalThis.fetch,
  addresses = ADDRESSES,
  timeoutMs = 60000,
  slowAfterMs = 2500,
  onSlow = null,
} = {}) {
  const tried = [];
  for (const base of addresses) {
    const result = await probe(base, { fetchImpl, timeoutMs, slowAfterMs, onSlow });
    tried.push(result);
    if (result.ok) return { found: true, base, status: result.status, tried };
  }
  return { found: false, base: null, status: null, tried };
}

async function probe(base, { fetchImpl, timeoutMs, slowAfterMs, onSlow }) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  const slow = onSlow ? setTimeout(() => onSlow(base), slowAfterMs) : null;
  const t0 = Date.now();
  const done = (fields) => ({ base, ms: Date.now() - t0, ...fields });
  try {
    const response = await fetchImpl(base + "/api/status", { signal: controller.signal, cache: "no-store" });
    if (!response.ok) return done({ ok: false, error: "HTTP " + response.status });
    const status = await response.json();
    if (!status || status.app !== "Florilegium") return done({ ok: false, error: "something else answers there" });
    return done({ ok: true, status });
  } catch (err) {
    const error = err && err.name === "AbortError" ? "timed out" : (err && err.message) || String(err);
    return done({ ok: false, error });
  } finally {
    clearTimeout(timer);
    if (slow) clearTimeout(slow);
  }
}

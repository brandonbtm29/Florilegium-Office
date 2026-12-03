// Run with: node --test tests/
import { test } from "node:test";
import assert from "node:assert/strict";
import { findFlorilegium, ADDRESSES } from "../shared/connection.js";

const json = (body, status = 200) => ({ ok: status < 400, status, json: async () => body });
const refused = () => Promise.reject(new TypeError("Failed to fetch"));

test("HTTPS is tried first, then http", () => {
  assert.deepEqual(ADDRESSES, ["https://127.0.0.1:23121", "http://127.0.0.1:23120"]);
});

test("falls back to http when HTTPS is refused", async () => {
  const seen = [];
  const fetchImpl = (url) => {
    seen.push(url);
    return url.startsWith("https:") ? refused() : Promise.resolve(json({ app: "Florilegium", version: "0.5.0" }));
  };
  const r = await findFlorilegium({ fetchImpl });
  assert.equal(r.found, true);
  assert.equal(r.base, "http://127.0.0.1:23120");
  assert.equal(r.status.version, "0.5.0");
  assert.deepEqual(seen, ["https://127.0.0.1:23121/api/status", "http://127.0.0.1:23120/api/status"]);
  assert.equal(r.tried[0].error, "Failed to fetch");
});

test("stops at HTTPS when it answers", async () => {
  let calls = 0;
  const fetchImpl = () => { calls += 1; return Promise.resolve(json({ app: "Florilegium" })); };
  const r = await findFlorilegium({ fetchImpl });
  assert.equal(r.base, "https://127.0.0.1:23121");
  assert.equal(calls, 1);
});

test("another program on the port is not Florilegium", async () => {
  const r = await findFlorilegium({ fetchImpl: () => Promise.resolve(json({ app: "Zotero" })) });
  assert.equal(r.found, false);
  assert.equal(r.tried[1].error, "something else answers there");
});

test("a held request times out and says so; onSlow is called first", async () => {
  const slow = [];
  const fetchImpl = (url, { signal }) => new Promise((_, reject) => {
    signal.addEventListener("abort", () => reject(Object.assign(new Error("aborted"), { name: "AbortError" })));
  });
  const r = await findFlorilegium({
    fetchImpl, addresses: ["http://127.0.0.1:23120"], timeoutMs: 60, slowAfterMs: 10, onSlow: (b) => slow.push(b),
  });
  assert.equal(r.found, false);
  assert.equal(r.tried[0].error, "timed out");
  assert.deepEqual(slow, ["http://127.0.0.1:23120"]);
});

test("an HTTP error is reported", async () => {
  const r = await findFlorilegium({ fetchImpl: () => Promise.resolve(json({}, 403)) });
  assert.equal(r.tried[0].error, "HTTP 403");
});

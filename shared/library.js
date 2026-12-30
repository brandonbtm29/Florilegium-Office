// What the add-in asks Florilegium for. `base` is the address findFlorilegium() found (connection.js).
// Florilegium answers these only for this add-in's own site and only on 127.0.0.1.

async function get(base, path, { fetchImpl = globalThis.fetch, timeoutMs = 15000, method = "GET" } = {}) {
  if (!base) throw new Error("Florilegium isn't running on this computer. Start it, then try again.");
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetchImpl(base + path, { method, signal: controller.signal, cache: "no-store" });
    let body = null;
    try { body = await response.json(); } catch { body = null; }
    if (!response.ok) {
      const why = (body && body.error) || `HTTP ${response.status}`;
      throw new Error(`Florilegium: ${why}`);
    }
    return body;
  } catch (err) {
    if (err && err.name === "AbortError") throw new Error("Florilegium didn't answer in time.");
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

const q = (v) => encodeURIComponent(v);

export const library = {
  search: (base, text, limit = 25, opts) => get(base, `/api/search?q=${q(text)}&limit=${limit}`, opts)
    .then((r) => r.results || []),
  selection: (base, opts) => get(base, "/api/selection", opts).then((r) => r.results || []),
  items: (base, ids, opts) => get(base, `/api/items?ids=${ids.map(q).join(",")}`, opts),
  styles: (base, opts) => get(base, "/api/styles", opts),
  style: (base, id, opts) => get(base, `/api/style?id=${q(id)}`, opts),
  locale: (base, lang, opts) => get(base, `/api/locale?lang=${q(lang)}`, opts),
  // Florilegium's window comes forward, with that reference selected (Florilegium 0.13.0 and later).
  show: (base, id = "", opts) => get(base, `/api/show${id ? `?id=${q(id)}` : ""}`, { ...opts, method: "POST" }),
};

// "Kim and Lee (2020) · Water Research" for a search result. Titles come with their markup (CO<sub>2</sub>), which a
// list shows without.
export function describe(r) {
  const who = r.creator || "Unknown";
  const year = r.year ? ` (${r.year})` : "";
  const title = String(r.title || "").replace(/<\/?(?:i|b|em|strong|sub|sup|sc|span)\b[^>]*>/gi, "");
  return { title: title || "(no title)", line: `${who}${year}${r.container ? " · " + r.container : ""}` };
}

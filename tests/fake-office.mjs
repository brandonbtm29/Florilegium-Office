// Stands in for what the tab's page needs of Office, for the tests: the buttons, the small windows and the panel. And for
// Florilegium's local server. `install` keeps what the stand-ins for Word and PowerPoint have already set up.
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

export function installOffice({ platform = "Mac" } = {}) {
  const fake = { buttons: {}, windows: [], opened: 0, hidden: 0, links: [], refuse: 0, closedLate: false, panelTakes: 0, startup: "None", startups: [],
    seen: () => {} };                                  // tells who listens that the page is shown or hidden; the person can do both
  // One list of listeners for all windows, as in Office's own script (word-mac-16.00.debug.js, December 2026): what comes while
  // nobody listens waits, and a "closed" event takes the listeners away once they have heard it.
  const listeners = { message: [], event: [] };
  const queued = { message: [], event: [] };
  const fire = (type, arg) => {
    const heard = listeners[type];
    if (!heard.length) queued[type].push(arg);
    if (type === "event") { listeners.message = []; listeners.event = []; }
    return Promise.all(heard.map((f) => f(arg)));
  };
  const forget = () => { listeners.message = []; listeners.event = []; };
  const old = globalThis.Office || {};
  globalThis.location = { origin: "https://addin.test" };
  globalThis.Office = {
    ...old,
    StartupBehavior: { load: "Load", none: "None" },
    EventType: { ...(old.EventType || {}), DialogMessageReceived: "message", DialogEventReceived: "event", DialogParentMessageReceived: "parent" },
    onReady: (f) => { if (f) f({}); return Promise.resolve({}); },
    actions: { associate: (name, run) => { fake.buttons[name] = run; } },
    addin: { hide: async () => { fake.hidden += 1; fake.seen("Hidden"); }, 
      showAsTaskpane: async () => {
        if (fake.panelTakes) await new Promise((resolve) => { setTimeout(resolve, fake.panelTakes); });
        // The first time in a document, Word for Mac loses the windows that are open then: none of them can be closed or heard any more (2026-12-31).
        if (!fake.opened) fake.windows.forEach((w) => { w.isLost = true; });
        fake.opened += 1;
        fake.seen("Taskpane");
      },
      onVisibilityModeChanged: async (f) => { fake.seen = (visibilityMode) => f({ visibilityMode }); return async () => {}; },
      getStartupBehavior: async () => fake.startup, setStartupBehavior: async (how) => { fake.startup = how; fake.startups.push(how); } },
    context: { ...(old.context || {}), diagnostics: { host: "Test", platform, version: "1" }, requirements: { isSetSupported: (set, v) => (
      set === "OpenBrowserWindowApi" ? platform !== "OfficeOnline" : Boolean(old.context && old.context.requirements && old.context.requirements.isSetSupported(set, v))) }, ui: {
      openBrowserWindow: (url) => fake.links.push(url),
      displayDialogAsync: (url, options, done) => {
        if (fake.refuse > 0 || fake.windows.some((w) => w.open)) {
          fake.refuse -= 1;
          done({ status: "failed", error: { code: 12007, message: "already opened" } });
          return;
        }
        const say = (m) => (w.open && !w.isLost ? fire("message", { message: JSON.stringify(m) }) : null);
        const last = (type) => w.got.filter((m) => m.type === type).pop();
        // Like shared/window.js: it says "ready" until it is shown something.
        const knock = () => { if (w.open && !last("show")) { say({ type: "ready" }); setTimeout(knock, 3); } };
        const w = { url, options, open: true, got: [], say,
          closedByPerson: () => { w.open = false; fire("event", { error: 12006 }); },
          press: (name, ...args) => say({ type: "call", id: w.got.length + 100, name, args }),
          get view() { return (last("show") || {}).view; },
          get data() { return (last("show") || {}).data; },
          get answer() { return last("answer"); },
        };
        fake.windows.push(w);
        forget();
        queued.message = [];
        queued.event = [];
        done({ status: "succeeded", value: {
          addEventHandler: (type, f) => {
            listeners[type].push(f);
            while (queued[type].length) fire(type, queued[type].shift());
          },
          messageChild: (s) => w.got.push(JSON.parse(s)),
          close: () => {
            if (!w.open) throw new Error("closed already");
            if (w.isLost) return;
            w.open = false;
            forget();
            if (fake.closedLate) setTimeout(() => fire("event", { error: 12006 }), fake.closedLate);
          },
        } });
        knock();
      },
    } },
  };
  Object.defineProperty(fake, "window", { get: () => fake.windows.find((w) => w.open) || null });
  // Clicks a button of the tab and waits until its work is done.
  fake.click = async (name) => {
    let returned = 0;
    await fake.buttons[name]({ completed: () => { returned += 1; } });
    if (returned !== 1) throw new Error(`${name}: Office got its click back ${returned} times`);
    return fake.window;
  };
  return fake;
}

// `papers`: id -> CSL-JSON; `styles`: id -> XML. Files of the add-in are read from disk.
export function installFlorilegium({ papers, styles, api = 2 }) {
  const flor = { running: true, api, selected: [], shown: [], asked: [], default: Object.keys(styles)[0] };
  const reply = (status, body) => ({ ok: status < 400, status, json: async () => body, text: async () => String(body) });
  globalThis.fetch = async (address, { method = "GET" } = {}) => {
    const url = new URL(address);
    if (url.protocol === "file:") return reply(200, readFileSync(fileURLToPath(url), "utf8"));
    flor.asked.push(`${method} ${url.pathname}`);
    if (!flor.running) throw new TypeError("Load failed");
    const get = (k) => url.searchParams.get(k);
    switch (url.pathname) {
      case "/api/status": return reply(200, { app: "Florilegium", version: "0.13.0", api: flor.api });
      case "/api/selection": return reply(200, { results: flor.selected.map((id) => ({ id, title: papers[id].title })) });
      case "/api/items": {
        const ids = get("ids").split(",");
        return reply(200, { items: ids.filter((i) => papers[i]).map((i) => papers[i]), missing: ids.filter((i) => !papers[i]), retracted: [] });
      }
      case "/api/styles": return reply(200, { default: flor.default, styles: Object.keys(styles).map((id) => ({ id, title: id.toUpperCase() })) });
      case "/api/style": return styles[get("id")] ? reply(200, { id: get("id"), title: get("id").toUpperCase(), xml: styles[get("id")], default_locale: "" })
        : reply(404, { error: "The style isn't installed." });
      case "/api/show":
        if (method !== "POST") return reply(405, { error: "POST" });
        flor.shown.push(get("id") || "");
        return reply(200, {});
      default: return reply(404, { error: "not found" });
    }
  };
  return flor;
}

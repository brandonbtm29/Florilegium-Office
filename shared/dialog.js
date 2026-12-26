// The small windows the tab's buttons open (Office's dialogs), seen from the add-in's own page. A window shows and asks
// (window.js); everything that touches the document happens here, because Office lets a dialog do no more than send text.
//
//   windows.show("cite", data)   opens a window with that view, or changes the view of the one that is open
//   windows.close()
// `calls`: name -> function(...args) the window may ask for; what it returns (or its error) goes back to the window.

/* global Office */

const CLOSED_BY_PERSON = 12006;
const ALREADY_OPEN = 12007;
const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

// In points of the screen; Office wants a share of it.
export const SIZES = { cite: [620, 600], edit: [560, 600], style: [460, 420], preferences: [520, 460], small: [460, 300] };
export function share([width, height], screen = globalThis.screen || {}) {
  const of = (px, all, usual) => Math.min(95, Math.max(12, Math.ceil((100 * px) / (all > 0 ? all : usual))));
  return { width: of(width, screen.availWidth, 1440), height: of(height, screen.availHeight, 860) };
}

export function createWindows({ address, calls = {}, sizes = SIZES, pause = 150 }) {
  let dialog = null;
  let size = null;                                     // of the open window: a dialog can't be resized from here
  let isReady = false;                                 // the window's page has loaded and listens
  let latest = null;                                   // what it should show
  let turn = Promise.resolve();                        // opening and closing, one after the other

  const send = (message) => { if (dialog && isReady) dialog.messageChild(JSON.stringify(message)); };
  const inTurn = (work) => { const done = turn.then(work); turn = done.catch(() => {}); return done; };

  function shut() {
    const old = dialog;
    dialog = null;
    isReady = false;
    if (old) try { old.close(); } catch { /* it is gone already */ }
  }

  const start = () => new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(address, { ...share(size), displayInIframe: true }, (r) => {
      if (r.value && r.status !== "failed") { resolve(r.value); return; }
      const { code, message } = r.error || {};
      reject(Object.assign(new Error(`Office didn't open Florilegium's window: ${message || code || "no reason given"}`), { code }));
    });
  });

  async function open() {
    for (let tries = 0; ; tries += 1) {                // right after one closes, Office may still count it as open
      try { dialog = await start(); break; } catch (err) {
        if (err.code !== ALREADY_OPEN || tries >= 20) throw err;
        await wait(pause);
      }
    }
    const mine = dialog;
    mine.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => receive(mine, arg));
    mine.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
      if (mine === dialog && arg.error === CLOSED_BY_PERSON) { dialog = null; isReady = false; }
    });
  }

  async function receive(from, arg) {
    if (from !== dialog) return;                       // a window that is closing
    let m;
    try { m = JSON.parse(arg.message); } catch { return; }
    if (m.type === "ready") { isReady = true; send(latest); return; }
    if (m.type === "close") { shut(); return; }
    if (m.type !== "call") return;
    let answer;
    try {
      if (!Object.hasOwn(calls, m.name)) throw new Error(`Florilegium's window asked for "${m.name}", which isn't there.`);
      answer = { value: await calls[m.name](...(m.args || [])) };
    } catch (err) {
      console.error(err);
      answer = { error: (err && err.message) || String(err) };
    }
    if (from === dialog) send({ type: "answer", id: m.id, ...answer });
  }

  return {
    show: (view, data = {}) => inTurn(async () => {
      latest = { type: "show", view, data };
      const wanted = sizes[view] || sizes.small;
      if (dialog && size === wanted) { send(latest); return; }
      shut();
      size = wanted;
      await open();
    }),
    close: () => inTurn(shut),
    tell: (text) => send({ type: "progress", text }),
    get isOpen() { return Boolean(dialog); },
  };
}

// The small windows the tab's buttons open (Office's dialogs), seen from the add-in's own page. A window shows and asks
// (window.js); everything that touches the document happens here, because Office lets a dialog do no more than send text.
//
//   windows.show("cite", data)   opens a window with that view, or changes the view of the one that is open
//   windows.close()             and windows.makeWay(), before Office opens a window of its own
// `calls`: name -> function(...args) the window may ask for; what it returns (or its error) goes back to the window.
// `onClosed(heard)`: a window has closed, and none takes its place; `heard`: when the person did something in it last, or 0.
//
// Office keeps one list of listeners for all windows of a page. When a window closes, its "closed" message can come after
// the next window has opened (Word for Mac 16.121): Office gives it to the next window's listeners, then takes those away.
// So a window that seems closed is listened to again, and counts as open as soon as it says something.
// Word for Mac doesn't close a window whose page hasn't loaded yet (seen on 2026-12-31: "Working…" stayed for good), and once it was asked to, Office's
// own script tells nothing more of what that window says. So such a window is asked to close only when it says that it is there, however long that takes.

/* global Office */

const CLOSED_BY_PERSON = 12006;
const ALREADY_OPEN = 12007;
const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

// In points of the screen; Office wants a share of it.
// A view without a size of its own is shown in whatever window is open, or in a small one.
export const SIZES = { cite: [620, 600], edit: [560, 600], listed: [560, 420], style: [460, 420], preferences: [520, 460], small: [460, 300] };
export function share([width, height], screen = globalThis.screen || {}) {
  const of = (px, all, usual) => Math.min(95, Math.max(12, Math.ceil((100 * px) / (all > 0 ? all : usual))));
  return { width: of(width, screen.availWidth, 1440), height: of(height, screen.availHeight, 860) };
}

// `patience`: how long to wait for the page of a window that is in the way. If the person has closed it, it never comes: nobody waits longer than `doubt` then.
export function createWindows({ address, calls = {}, sizes = SIZES, pause = 150, patience = 10000, doubt = 1000, onClosed = () => {} }) {
  let dialog = null;
  let lost = null;                                     // instead of it: a window Office called closed, but that may have been about the one before
  let handled = new Set();                             // the calls of the open window that were answered or are being worked on
  let size = null;                                     // of the open window: a dialog can't be resized from here
  let isReady = false;                                 // the page of either has loaded and listens
  let leaves = false;                                  // it hasn't, and it closes as soon as that is so
  let arrived = () => {};                              // called then
  let latest = null;                                   // what it should show
  let opened = 0;                                      // how many there have been
  let heard = 0;                                       // when the person did something in it last
  let turn = Promise.resolve();                        // opening and closing, one after the other

  const send = (message) => { if (dialog && isReady) dialog.messageChild(JSON.stringify(message)); };
  const inTurn = (work) => { const done = turn.then(work); turn = done.catch(() => {}); return done; };

  function shut() {
    const old = dialog || lost;
    if (old && !isReady) { leaves = true; return; }
    dialog = null;
    lost = null;
    isReady = false;
    leaves = false;
    if (old) try { old.close(); } catch { /* it is gone already */ }
  }
  // Office takes a moment to close a window, and to say that the person did. Meanwhile the next one may open.
  let news = null;
  function gone() {
    clearTimeout(news);
    const which = opened;
    news = setTimeout(() => { news = null; inTurn(() => { if (!dialog && which === opened) onClosed(heard); }); }, pause);
  }
  function finish() {
    const wasOpen = Boolean(dialog);
    shut();
    if (leaves && lost) isItGone(lost); else if (wasOpen && !leaves) gone();
  }
  // Only the page of a window can say that it is still there.
  const isItGone = (mine) => setTimeout(() => { if (lost === mine && leaves) { arrived(); gone(); } }, doubt);

  // Comes back when a window that goes with its page has closed, or after a while without that: then the page probably never comes.
  const left = () => new Promise((resolve) => {
    if (!leaves) { resolve(); return; }
    const timer = setTimeout(resolve, lost ? doubt : patience);
    arrived = () => { clearTimeout(timer); resolve(); };
  });

  const start = () => new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(address, { ...share(size), displayInIframe: true }, (r) => {
      if (r.value && r.status !== "failed") { resolve(r.value); return; }
      const { code, message } = r.error || {};
      reject(Object.assign(new Error(`Office didn't open Florilegium's window: ${message || code || "no reason given"}`), { code }));
    });
  });

  async function open() {
    const begun = Date.now();
    for (let tries = 0; ; tries += 1) {                // right after one closes, Office may still count it as open
      try { dialog = await start(); break; } catch (err) {
        // It is open if it was in doubt, and goes with its page.
        if (err.code !== ALREADY_OPEN || (tries >= 20 && !(lost && Date.now() - begun < patience))) throw err;
        await wait(pause);
      }
    }
    lost = null;
    isReady = false;
    leaves = false;
    handled = new Set();
    opened += 1;
    heard = 0;
    listen(dialog);
  }

  function listen(mine) {
    mine.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => receive(mine, arg));
    mine.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
      if ((mine !== dialog && mine !== lost) || arg.error !== CLOSED_BY_PERSON) return;
      dialog = null;
      lost = mine;
      setTimeout(() => { if (lost === mine) listen(mine); }, 0);       // after Office has taken the listeners away
      if (isReady) gone(); else if (leaves) isItGone(mine);            // while it loads, the message may be about the window before
    });
  }

  async function receive(from, arg) {
    if (from === lost && !dialog) { dialog = lost; lost = null; }      // it is there after all
    if (from !== dialog) return;                       // a window that is closing
    isReady = true;
    let m;
    try { m = JSON.parse(arg.message); } catch { return; }
    if (m.type !== "ready") heard = Date.now();
    if (m.type === "ready") { arrived(); if (leaves) finish(); else send(latest); return; }
    if (m.type === "close") { finish(); return; }
    if (m.type !== "call" || handled.has(m.id)) return;
    handled.add(m.id);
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
      if (dialog && (size === wanted || !sizes[view])) { leaves = false; send(latest); return; }
      if (dialog || lost) {
        shut();
        if (dialog) await left();
        await wait(pause);
      }
      size = wanted;
      await open();
    }),
    close: () => inTurn(finish),
    isOpen: () => Boolean(dialog) && !leaves,
    // Closes it and comes back when `onClosed` is done too: Office opens a window of its own next, and that has to stay in front.
    makeWay: () => inTurn(async () => {
      if (!dialog && !lost && !news) return;
      shut();
      await left();
      clearTimeout(news);
      news = null;
      await wait(pause);
      await onClosed(heard);
    }),
    tell: (text) => send({ type: "progress", text }),
  };
}

// The small windows and what opens them: shared/dialog.js and shared/host.js.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { SIZES, createWindows, share } from "../shared/dialog.js";
import { createHost, goToFlorilegium, needsReading } from "../shared/host.js";
import { installOffice } from "./fake-office.mjs";

const quietly = async (work) => {
  const { error } = console;
  console.error = () => {};
  try { return await work(); } finally { console.error = error; }
};
const later = (ms) => new Promise((r) => { setTimeout(r, ms); });

test("a window gets its view when it is ready; another view of the same size stays in it, another size opens anew", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/window.html", pause: 1 });
  await windows.show("report", { lines: [] });
  assert.deepEqual([office.window.view, office.window.options.displayInIframe], ["report", true]);
  await windows.show("progress", { text: "a" });
  assert.deepEqual([office.windows.length, office.window.view], [1, "progress"]);
  windows.tell("b");
  assert.deepEqual(office.window.got.at(-1), { type: "progress", text: "b" });
  await windows.show("cite", {});
  assert.deepEqual([office.windows.length, office.windows[0].open, office.window.view], [2, false, "cite"]);
  await windows.close();
  assert.equal(office.window, null);
  windows.tell("nobody listens");
});

test("Office still counts the last window as open for a moment: it is tried again", async () => {
  const office = installOffice();
  office.refuse = 3;
  const windows = createWindows({ address: "https://x/", pause: 1 });
  await windows.show("report", {});
  assert.equal(office.window.view, "report");
  globalThis.Office.context.ui.displayDialogAsync = (_u, _o, done) => done({ status: "failed", error: { code: 12004, message: "no" } });
  await assert.rejects(windows.show("cite", {}), /didn't open Florilegium's window: no/);
});

test("a window that the person closed opens again; one that is closing has no say", async () => {
  const office = installOffice();
  const asked = [];
  const windows = createWindows({ address: "https://x/", calls: { ask: (x) => { asked.push(x); return x * 2; }, fail: () => { throw new Error("no"); } } });
  await windows.show("report", {});
  await office.window.press("ask", 4);
  assert.equal(office.window.answer.value, 8);
  await quietly(() => office.window.press("fail"));
  assert.equal(office.window.answer.error, "no");
  await quietly(() => office.window.press("constructor"));
  assert.match(office.window.answer.error, /isn't there/);
  const first = office.window;
  first.closedByPerson();
  await windows.show("report", {});
  assert.equal(office.windows.length, 2);
  await first.press("ask", 5);
  assert.deepEqual(asked, [4]);
  await office.window.say({ type: "close" });
  assert.equal(office.window, null);
});

test("the last window's \"closed\" comes late, while the next one is open: that one still works, and works once", async () => {
  const office = installOffice();
  const asked = [];
  const windows = createWindows({ address: "https://x/", pause: 1, calls: { ask: (x) => { asked.push(x); return x * 2; } } });
  office.closedLate = 6;                               // Word for Mac 16.121: the window stayed at "One moment…"
  await windows.show("edit", {});
  await windows.show("style", {});
  await later(30);
  assert.deepEqual([office.windows.length, office.window.view], [2, "style"]);
  await office.window.press("ask", 3);
  await later(5);
  assert.deepEqual([office.window.answer.value, asked], [6, [3]]);
  office.windows[1].got.length = 0;
  await windows.show("edit", {});                      // and one that only seems closed goes when the next one comes
  await later(30);
  await windows.show("style", {});
  assert.deepEqual([office.windows.filter((w) => w.open).length, office.window.view], [1, "style"]);
  await windows.close();
  assert.equal(office.window, null);
});

test("a closed message for the window before, while the next one still loads: that one isn't closed", async () => {
  const office = installOffice();
  const closed = [];
  const windows = createWindows({ address: "https://x/", pause: 5, onClosed: () => closed.push(1) });
  await windows.show("preferences", {});
  const { ui } = globalThis.Office.context;
  const open = ui.displayDialogAsync;
  const start = Date.now();
  ui.displayDialogAsync = (url, options, done) => open(url, options, (r) => {       // its page takes a moment to load
    const add = r.value.addEventHandler;
    r.value.addEventHandler = (type, f) => add(type, type === "message" ? (arg) => (Date.now() - start > 150 ? f(arg) : undefined) : f);
    done(r);
  });
  office.closedLate = 20;
  await windows.show("cite", {});
  await later(100);
  assert.deepEqual(closed, []);
  await later(150);
  assert.equal(office.window.view, "cite");
  office.closedLate = 0;
  await windows.close();
  await later(30);
  assert.equal(closed.length, 1);
});

test("a window that has nothing to say anymore while its page still loads: Word for Mac closes it only once it is there", async () => {
  const office = installOffice();
  const closed = [];
  const windows = createWindows({ address: "https://x/", pause: 5, patience: 200, onClosed: () => closed.push(1) });
  office.loads = 30;
  await windows.show("progress", { text: "Working…" });
  await windows.close();                               // the work was done just then
  assert.equal(windows.isOpen(), false);
  await later(80);
  assert.deepEqual([office.window, closed.length, office.windows[0].got], [null, 1, []]);

  await windows.show("progress", {});                  // another one takes its place meanwhile, of its size or not
  await windows.close();
  await windows.show("report", {});
  await later(60);
  assert.deepEqual([office.windows.length, office.window.view, windows.isOpen()], [2, "report", true]);
  await windows.close();
  await windows.show("progress", {});
  await windows.close();
  await windows.show("cite", {});
  await later(60);
  assert.deepEqual([office.windows.filter((w) => w.open).length, office.window.view], [1, "cite"]);
  await windows.close();
  await later(30);
  closed.length = 0;

  await windows.show("progress", {});                  // Word opens a window of its own next
  await windows.makeWay();
  assert.equal(office.window, null);
  await later(30);
  assert.equal(closed.length, 1);

  await windows.show("progress", {});                  // the person was quicker
  await windows.close();
  office.window.closedByPerson();
  await windows.show("cite", {});
  await later(60);
  assert.equal(office.window.view, "cite");
  await windows.close();

  await later(30);
  closed.length = 0;
  office.loads = 260;                                  // its page takes longer than anybody waits: it goes all the same
  await windows.show("progress", {});
  await windows.close();
  await later(300);
  assert.deepEqual([office.window, closed.length], [null, 1]);
});

test("a \"closed\" that is meant for the window before, while the next one loads: that one goes with its page, and others open", async () => {
  const state = (office) => office.windows.map((w) => `${w.open ? "open" : "closed"}:${w.view || "blank"}`);
  // The late message comes after 10 ms, the page after `loads`; then `next` happens.
  const after = async (loads, next, { late = 10, wait = 25, ...options } = {}) => {
    const office = installOffice();
    const closed = [];
    const windows = createWindows({ address: "https://x/", pause: 5, patience: 300, doubt: 60, onClosed: () => closed.push(1), ...options });
    await windows.show("cite", {});
    office.closedLate = late;
    office.loads = loads;
    await windows.show("preferences", {});
    office.closedLate = 0;
    await later(wait);
    const done = await next(windows, office);
    return { office, windows, closed, done };
  };
  let r = await after(80, (w) => w.show("style", {}));                  // the same button again, or another one
  await later(100);
  assert.deepEqual(state(r.office), ["closed:cite", "closed:blank", "open:style"]);
  r = await after(50, (w) => w.close());                                // a quick job
  await later(120);
  assert.deepEqual([state(r.office), r.closed.length], [["closed:cite", "closed:blank"], 1]);
  r = await after(150, (w) => w.close(), { late: 30, wait: 0 });        // that was done before the message came, and the page takes its time
  assert.equal(r.windows.isOpen(), false);
  await later(200);
  assert.deepEqual(state(r.office), ["closed:cite", "closed:blank"]);
  await r.windows.show("style", {});
  r = await after(40, async (w, office) => { await w.makeWay(); return state(office); });          // Word opens a window of its own next
  assert.deepEqual(r.done, ["closed:cite", "closed:blank"]);
  r = await after(0, async (w, office) => { await w.makeWay(); return state(office); });           // also when the page was there before the message
  assert.deepEqual(r.done, ["closed:cite", "closed:preferences"]);
  r = await after(80, async (w, office) => { office.window.closedByPerson(); await w.show("style", {}); return state(office); });   // or it was the person
  assert.deepEqual(r.done.slice(0, 2), ["closed:cite", "closed:blank"]);
  assert.equal(r.office.windows.length, 3);
});

test("the add-in hears when the last window has closed, whoever closed it, and not when another one takes its place", async () => {
  const office = installOffice();
  const closed = [];
  const windows = createWindows({ address: "https://x/", pause: 5, onClosed: (heard) => closed.push(heard) });
  const start = Date.now();
  await windows.show("cite", {});
  await windows.show("style", {});                     // another size: the first one closes for it
  office.window.closedByPerson();
  await windows.show("cite", {});
  await later(30);
  assert.deepEqual(closed, []);
  await office.window.say({ type: "close" });
  await later(30);
  assert.equal(closed.length, 1);
  assert.ok(closed[0] >= start && closed[0] <= Date.now());       // the person's last click in it
  await windows.close();                               // none is open
  await later(30);
  assert.equal(closed.length, 1);
  await windows.show("cite", {});
  office.window.closedByPerson();
  await later(30);
  await windows.show("cite", {});
  await windows.close();
  await later(30);
  assert.equal(closed.length, 3);
});

test("what there is to read comes in the window that is open; a click that is heard twice counts once", async () => {
  const office = installOffice();
  let times = 0;
  const windows = createWindows({ address: "https://x/", pause: 1, calls: { ask: () => { times += 1; } } });
  await windows.show("edit", {});
  await windows.show("report", { lines: [] });
  assert.deepEqual([office.windows.length, office.window.view], [1, "report"]);
  await office.window.say({ type: "call", id: 7, name: "ask" });
  await office.window.say({ type: "call", id: 7, name: "ask" });
  assert.equal(times, 1);
});

test("a notice comes once, and again when the person asks with Update", async () => {
  const office = installOffice();
  const host = createHost({ windows: createWindows({ address: "https://x/", pause: 1 }) });
  const notice = { lines: [{ text: "Left as text: [[flor: x]]", kind: "problem" }], questions: [{ name: "a", now: "b" }] };
  await host.run(async () => notice);
  assert.equal(office.window.view, "report");
  await host.run(async () => notice);
  assert.equal(office.window, null, "said already");
  await host.run(async () => ({ ...notice, asked: true }));
  assert.equal(office.window.view, "report");
  await host.run(async () => ({ ...notice, lines: [...notice.lines, { text: "New.", kind: "problem" }] }));
  assert.equal(office.window.data.lines.length, 2);
  for (let i = 0; i < 2; i += 1) {
    await quietly(() => host.run(async () => { throw new Error("Nothing is selected."); }));
    assert.equal(office.window.data.lines[0].text, "Nothing is selected.", "an error is the answer to a click");
    await windowsGone(host);
  }
  async function windowsGone(h) { await h.run(async () => null); assert.equal(office.window, null); }
});

test("a window's share of the screen", () => {
  assert.deepEqual(share([620, 600], { availWidth: 1240, availHeight: 1000 }), { width: 50, height: 60 });
  assert.deepEqual(share([620, 600], { availWidth: 300, availHeight: 300 }), { width: 95, height: 95 });
  assert.ok(share(SIZES.small, {}).width > 12);
});

test("a job that goes well shows nothing; one with something to say, or slow, does; a second click is left out", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/", pause: 1 });
  const host = createHost({ windows, slowAfter: 20 });
  await host.run(async () => ({ lines: [{ text: "3 citations.", kind: "ok" }] }));
  assert.equal(office.windows.length, 0);
  await host.run(async () => ({ lines: [{ text: "Look here.", kind: "problem" }] }));
  assert.deepEqual(office.window.data.lines[0].text, "Look here.");
  await quietly(() => host.run(async () => { throw new Error("broke"); }));
  assert.deepEqual(office.window.data.lines, [{ text: "broke", kind: "problem" }]);
  await host.run(async () => null);
  assert.equal(office.window, null, "and it goes when the next job goes well");

  const slow = host.run(async () => { host.tell("Halfway"); await later(60); return null; }, "Starting");
  assert.equal(await host.run(async () => { throw new Error("never runs"); }), null);
  await later(40);
  assert.deepEqual([office.window.view, office.window.data.text], ["progress", "Halfway"]);
  await assert.rejects(host.runFromWindow(async () => null), /still working/);
  await slow;
  assert.equal(office.window, null);

  const done = [];
  const first = host.run(async () => { await later(5); done.push("first"); });
  assert.equal(await host.run(async () => { done.push("second"); }, "Saving", { always: true }), null);
  assert.deepEqual(done, []);
  await first;
  assert.deepEqual(done, ["first", "second"], "one that must not be left out comes afterwards, once");
  await host.run(async () => null);
  assert.equal(done.length, 2);
});

test("a click that must not be left out: right after the job it waited for, before any other, and both are told in one window", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/", pause: 5, calls: { go: () => host.runFromWindow(async () => { await later(5); throw new Error("The cursor is inside a citation."); }) } });
  const host = createHost({ windows, slowAfter: 1000 });
  const texts = () => office.window.data.lines.map((l) => l.text);
  const done = [];
  const save = (lines = []) => () => host.run(async () => { done.push("saved"); return { asked: true, lines }; }, "Saving", { always: true });

  // The first one fails: it runs all the same, and once.
  const first = host.run(async () => { await later(5); throw new Error("Nothing is selected."); });
  save()();
  save([{ text: "The document is saved.", kind: "ok" }])();                                  // clicked twice
  await quietly(() => first);
  assert.deepEqual([done.splice(0), texts()], [["saved"], ["Nothing is selected.", "The document is saved."]]);
  await host.run(async () => null);
  assert.deepEqual([done, office.window], [[], null]);

  // From a window.
  await host.open("cite", async () => ({}));
  await quietly(() => Promise.all([office.window.press("go"), save([{ text: "Changed by hand.", kind: "problem" }])()]));
  assert.deepEqual([done.splice(0), texts()], [["saved"], ["The cursor is inside a citation.", "Changed by hand."]]);
  await host.run(async () => null);
  assert.deepEqual([done, office.window], [[], null]);

  // A click while the windows of the first one close or open isn't in its way, and what was told already isn't told again.
  const notice = { lines: [{ text: "Changed by hand.", kind: "problem" }] };
  const one = host.run(async () => { await later(5); return notice; });
  save()();
  await later(7);
  const other = host.run(async () => { done.push("other"); });
  await Promise.all([one, other]);
  assert.ok(done.includes("saved"));
  assert.equal(office.window, null);
});

test("the same such button clicked twice does its job once, and whether the document is saved is said once", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/", pause: 5, calls: { go: () => host.runFromWindow(async () => { await later(5); return first; }) } });
  const host = createHost({ windows, slowAfter: 1000 });
  const [not, is] = [{ text: "The document isn't saved yet.", kind: "problem", isOfSaving: true }, { text: "The document is saved.", kind: "ok", isOfSaving: true }];
  const first = { asked: true, lines: [{ text: "Changed by hand.", kind: "problem" }, not] };
  let count = 0;
  const save = (r) => host.run(async () => { count += 1; await later(5); return r; }, "Saving", { always: true });
  await Promise.all([save({ asked: true, lines: [not] }), save({ asked: true, lines: [is] })]);
  assert.deepEqual([count, office.window.data.lines], [1, [not]]);
  await Promise.all([host.run(async () => { await later(5); return null; }), save({ asked: true, lines: [is] }), save({ asked: true, lines: [is] })]);
  assert.equal(count, 2);
  await host.open("cite", async () => ({}));
  await Promise.all([office.window.press("go"), save({ asked: true, lines: [is] })]);
  assert.deepEqual([count, office.window.data.lines.map((l) => l.text)], [3, ["Changed by hand.", "The document is saved."]]);
});

test("a window closed while its job runs: what goes wrong is said in another one", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/", pause: 5, calls: { go: () => host.runFromWindow(async () => { await later(30); throw new Error("Word stopped."); }) } });
  const host = createHost({ windows, slowAfter: 1000 });
  await host.open("cite", async () => ({}));
  const w = office.window;
  const job = quietly(() => w.press("go"));
  await later(5);
  w.closedByPerson();
  await job;
  await later(50);
  assert.deepEqual([office.window && office.window.view, office.window.data.lines.map((l) => l.text)], ["report", ["Word stopped."]]);
});

test("a job that leaves windows alone shows none that says it is still working", async () => {
  const office = installOffice();
  const host = createHost({ windows: createWindows({ address: "https://x/", pause: 1 }), slowAfter: 10 });
  await host.open("edit", async () => ({}));
  await host.run(async () => { await later(40); return { keep: true }; }, "", { behind: true });
  assert.deepEqual([office.window.view, office.window.got.filter((m) => m.type === "show").length], ["edit", 1]);
});

test("before Office opens a window of its own, ours is closed, and the keyboard is where it belongs", async () => {
  const office = installOffice();
  const heard = [];
  const windows = createWindows({ address: "https://x/", pause: 5, onClosed: async () => { heard.push("closed"); await later(5); heard.push("done"); } });
  await windows.makeWay();
  assert.deepEqual(heard, []);                         // there was none
  await windows.show("report", { lines: [] });
  await windows.makeWay();
  assert.deepEqual([office.window, heard.splice(0)], [null, ["closed", "done"]]);
  await windows.show("report", { lines: [] });
  office.window.closedByPerson();                      // just before
  await windows.makeWay();
  assert.deepEqual(heard, ["closed", "done"]);
  await later(20);
  assert.equal(heard.length, 2, "once");
});

test("while Office shows a window of its own, there is none that says it is still working", async () => {
  const office = installOffice();
  const host = createHost({ windows: createWindows({ address: "https://x/", pause: 1 }), slowAfter: 20 });
  for (const before of [0, 40]) {
    let seen = "";
    await host.run(async () => { await later(before); seen = office.window && office.window.view; await host.handOver(); await later(40); assert.equal(office.window, null); });
    assert.equal(seen, before ? "progress" : null);
  }
  await host.open("report", async () => ({ lines: [] }));                                    // the job of a window: that one goes too
  await quietly(() => host.runFromWindow(async () => { await host.handOver(); assert.equal(office.window, null); throw new Error("It broke."); }));
  assert.equal(office.window.data.lines[0].text, "It broke.");                               // and an error is told in a new one
});

test("a window's own job: the window stays with the error, and goes when it worked", async () => {
  const office = installOffice();
  const windows = createWindows({ address: "https://x/", calls: { go: (ok) => host.runFromWindow(async () => { if (!ok) throw new Error("The cursor is inside a citation."); }) } });
  const host = createHost({ windows });
  await host.open("cite", async () => ({ base: "b" }));
  await quietly(() => office.window.press("go", false));
  assert.deepEqual([office.window.view, office.window.answer.error], ["cite", "The cursor is inside a citation."]);
  await office.window.press("go", true);
  assert.equal(office.window, null);
  await quietly(() => host.open("edit", async () => { throw new Error("Click in a citation first."); }));
  assert.equal(office.window.data.lines[0].text, "Click in a citation first.");
});

test("what has to be read", () => {
  assert.equal(needsReading(null), false);
  assert.equal(needsReading({ lines: [{ text: "ok", kind: "ok" }, { text: "by the way" }] }), false);
  for (const r of [{ stopped: true }, { questions: [1] }, { always: true }, { lines: [{ kind: "problem" }] }]) assert.equal(needsReading(r), true);
});

test("Go to Florilegium: needs it running, and new enough", async () => {
  const shown = [];
  const library = { show: async (base, id) => { shown.push([base, id]); } };
  await assert.rejects(goToFlorilegium({ connection: { base: null }, library }), /isn't running/);
  await assert.rejects(goToFlorilegium({ connection: { base: "b", status: { api: 1 } }, library }), /0\.13\.0 or later/);
  await goToFlorilegium({ connection: { base: "b", status: { api: 2 } }, library, id: "R1" });
  assert.deepEqual(shown, [["b", "R1"]]);
});

test("the window's page: every view the add-in opens exists, and its text can be read, light and dark", () => {
  const read = (p) => readFileSync(new URL(`../${p}`, import.meta.url), "utf8");
  const page = read("shared/window.js");
  const views = /const VIEWS = \{ ([^}]+) \}/.exec(page)[1].split(", ");
  for (const app of ["word", "powerpoint"]) {
    const host = read(`${app}/host.js`);
    for (const [, v] of host.matchAll(/(?:host\.open|windows\.show)\("(\w+)"/g)) assert.ok(views.includes(v), v);
  }
  const answered = (app) => [.../createWindows\(\{[\s\S]*?\n\}\);/.exec(read(`${app}/host.js`))[0].matchAll(/^ {4}(\w+)[:,]/gm)].map((m) => m[1]);
  const all = new Set([...answered("word"), ...answered("powerpoint")]);
  for (const [, name] of page.matchAll(/call\("(\w+)"/g)) assert.ok(all.has(name), name);
  const css = read("shared/window.css");
  const [light, dark] = [css.slice(0, css.indexOf("@media")), css.slice(css.indexOf("@media"), css.indexOf("* {"))].map((part) => (
    Object.fromEntries([...part.matchAll(/--(\w+): (#[0-9a-f]{6})/g)].map((m) => [m[1], m[2]]))));
  const lum = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    .map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)).reduce((s, c, i) => s + c * [0.2126, 0.7152, 0.0722][i], 0);
  const ratio = (a, b) => { const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };
  for (const set of [light, { ...light, ...dark }]) {
    for (const name of ["text", "quiet", "link", "ok", "problem"]) {
      for (const on of ["back", "field"]) assert.ok(ratio(set[name], set[on]) >= 4.5, `${name} on ${on}: ${ratio(set[name], set[on]).toFixed(1)}`);
    }
    assert.ok(ratio(set.text, set.chosen) >= 4.5 && ratio(set.quiet, set.chosen) >= 4.5, `chosen ${ratio(set.quiet, set.chosen).toFixed(1)}`);
    assert.ok(ratio("#ffffff", set.accent) >= 4.5);
  }
});

// As much of a page as shared/window.js needs to draw its views. Returns what the tab's page does: `show` a view; and what the
// window sent.
async function installPage(again = "") {
  class Node {
    constructor(tag) { Object.assign(this, { tag, value: "", children: [], attributes: {}, heard: {} }); }
    setAttribute(name, value) { this.attributes[name] = value; }
    addEventListener(type, f) { (this.heard[type] ||= []).push(f); }
    append(...some) { this.children.push(...some); }
    replaceChildren(...some) { this.children = some; }
    removeAttribute(name) { delete this.attributes[name]; }
    focus() { globalThis.document.activeElement = this; }
    get lastElementChild() { return this.children[this.children.length - 1]; }
    querySelectorAll(tags) { return tags.split(", ").flatMap((tag) => this.all(tag)); }
    all(tag) { return this.children.flatMap((c) => (c instanceof Node ? [...(c.tag === tag ? [c] : []), ...c.all(tag)] : [])); }
    // What the browser asks before it changes the text; false when the page said no.
    may(inputType, data = null) {
      const e = { type: "beforeinput", inputType, data, target: this, stopped: false, preventDefault() { this.stopped = true; } };
      (this.heard.beforeinput || []).forEach((f) => f(e));
      return !e.stopped;
    }
  }
  const view = new Node("main");
  const sent = [];
  let receive = null;
  const old = { document: globalThis.document, Office: globalThis.Office, HTMLButtonElement: globalThis.HTMLButtonElement };
  const keys = [];
  globalThis.HTMLButtonElement = class { static [Symbol.hasInstance](x) { return x.tag === "button"; } };
  globalThis.document = { getElementById: (id) => (id === "view" ? view : null), createElement: (tag) => new Node(tag), addEventListener: (_type, f) => keys.push(f),
    body: { style: {} } };
  // As in a browser: a space or Enter clicks the button that has the keyboard, unless the page takes the key.
  const press = (key) => {
    const target = globalThis.document.activeElement || globalThis.document.body;
    let isTaken = false;
    keys.forEach((f) => f({ key, target, preventDefault: () => { isTaken = true; } }));
    if (!isTaken && target.tag === "button" && [" ", "Enter"].includes(key)) target.heard.click.forEach((f) => f());
  };
  globalThis.Office = { EventType: {}, onReady: (f) => f(), context: { ui: {
    messageParent: (m) => sent.push(JSON.parse(m)), addHandlerAsync: (_type, f) => { receive = f; },
  } } };
  await import(`../shared/window.js${again}`);
  return { view, sent, press, show: (name, data) => receive({ message: JSON.stringify({ type: "show", view: name, data }) }),
    tell: (text) => receive({ message: JSON.stringify({ type: "progress", text }) }),
    remove: () => Object.assign(globalThis, old) };
}

test("Edit Citation keeps what is typed: a Mac may not make \"see\" into \"See\"", async (t) => {
  const page = await installPage();
  t.after(page.remove);
  const item = { title: "Paper RA", line: "Adams 2020", label: "page", locator: "", prefix: "", suffix: "" };
  page.show("edit", { model: { items: [item, { ...item }] }, locators: ["page", "chapter"] });
  const fields = page.view.all("input").filter((x) => x.type === "text");
  assert.equal(fields.length, 6);                      // number, text before, text after: for two papers
  for (const f of fields) {
    assert.deepEqual([f.attributes.autocorrect, f.attributes.autocapitalize, f.spellcheck, f.autocomplete], ["off", "off", false, "off"]);
    f.value = "see Müller and Mu";
    assert.equal(f.may("insertReplacementText", "See"), false);
    // A letter picked by holding a key comes the same way, and so may dictation; what is typed or pasted doesn't.
    for (const [type, text] of [["insertReplacementText", "ü"], ["insertReplacementText", "compare"], ["insertReplacementText", null],
      ["insertText", "S"], ["insertFromPaste", "See"]]) assert.equal(f.may(type, text), true, `${type} ${text}`);
  }
});

test("while it works: the bar follows the numbers in the text, and only moves where there are none", async (t) => {
  const page = await installPage("?progress");
  t.after(page.remove);
  page.show("progress", { text: "Working…" });
  const bar = () => page.view.all("div").find((x) => x.attributes.role === "progressbar");
  const now = () => [page.view.all("p")[0].textContent, bar().className, bar().attributes["aria-valuenow"], bar().children[0].style];
  assert.deepEqual(now(), ["Working…", "bar", undefined, ""]);
  page.tell("Writing citations: 30 of 120…");
  assert.deepEqual(now(), ["Writing citations: 30 of 120…", "bar known", "25", "width: 25%"]);
  page.tell("Writing the reference list: 100%…");
  assert.deepEqual(now().slice(1), ["bar known", "100", "width: 100%"]);
  page.tell("Asking Florilegium…");
  assert.deepEqual(now().slice(1), ["bar", undefined, ""]);
  page.show("progress", { text: "Turning 0 of 0…" });
  assert.equal(bar().className, "bar");
  page.show("pick", { papers: [] });
  page.tell("too late");                               // the window shows something else by now
});

test("the question about Number as you go comes while the person types: no key chooses, only a button", async (t) => {
  const page = await installPage("?offer");
  t.after(page.remove);
  page.show("report", { lines: [{ text: "Something." }] });
  page.press("Enter");                                 // an ordinary one goes with any key
  assert.deepEqual(page.sent.splice(0).filter((m) => m.type !== "ready"), [{ type: "close" }]);
  page.show("progress", { text: "Working…" });
  page.show("report", { offer: { title: "Citing takes long", text: "…", choices: [{ value: "", text: "Not now" }, { value: "off", text: "Number as you go", isMain: true }] } });
  for (const key of ["i", " ", "Enter"]) page.press(key);
  assert.deepEqual([page.sent, globalThis.document.activeElement.textContent], [[], "Citing takes long"]);
  page.view.all("button")[1].focus();                  // with the Tab key
  page.press("Enter");
  assert.deepEqual(page.sent.map((m) => [m.name, m.args]), [["takeOffer", ["off"]]]);
  page.press("Escape");
  assert.equal(page.sent.pop().type, "close");
});

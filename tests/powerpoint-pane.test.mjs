// The old panel of PowerPoint (powerpoint/taskpane.js), for manifests from before 0.6.0: what it shows of a presentation. Goes with it.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { Doc } from "./fake-powerpoint.mjs";
import { installFlorilegium, installOffice } from "./fake-office.mjs";
import { LIBRARY, setup, mark, titles, session, doc as deckDoc } from "./slides-fake.mjs";

const read = (p) => readFileSync(new URL(p, import.meta.url), "utf8");
const styles = { "american-chemical-society": read("./fixtures/american-chemical-society.csl"), apa: read("./fixtures/apa.csl") };

// As much of a page as the panel needs. A select shows the option that was chosen last, or its first one.
class Element {
  constructor(tag) { Object.assign(this, { tag, kids: [], heard: {}, style: {}, classList: { toggle() {} }, held: "" }); }
  append(...nodes) { this.kids.push(...nodes); if (this.tag === "select") this.now = this.kids.filter((o) => o.selected).pop() || this.kids[0]; }
  replaceChildren(...nodes) { this.kids = []; this.append(...nodes); }
  get options() { return this.kids; }
  get children() { return this.kids; }
  get textContent() { return this.kids.map((k) => (k instanceof Element ? k.textContent : k)).join(""); }
  set textContent(t) { this.kids = t ? [String(t)] : []; }
  get value() { return this.tag === "select" ? (this.now || {}).held : this.held; }
  set value(v) { if (this.tag === "select") this.now = this.kids.find((o) => o.held === v); else this.held = v; }
  setAttribute() {}
  focus() {}
  addEventListener(type, f) { this.heard[type] = f; }
  tell(type) { return this.heard[type]({}); }
}

let round = 0;
async function openPanel() {
  const ids = Object.fromEntries([...read("../powerpoint/taskpane.html").matchAll(/<(\w+)[^>]*\sid="([^"]+)"/g)].map(([, tag, id]) => [id, new Element(tag)]));
  ids.markers.append(...["numbers", "author-year"].map((v) => Object.assign(new Element("option"), { held: v })));
  ids.links.checked = true;
  globalThis.document = { getElementById: (id) => ids[id], createElement: (tag) => new Element(tag), body: new Element("body") };
  globalThis.window = { addEventListener() {}, innerHeight: 800 };
  globalThis.ResizeObserver = class { observe() {} };
  globalThis.localStorage = { getItem: () => null, setItem() {} };
  console.error = () => {};
  installOffice({ platform: "Mac" });
  const flor = installFlorilegium({ papers: LIBRARY, styles });
  await import(`../powerpoint/taskpane.js?test=${round++}`);
  const settle = async () => { for (let n = 0; n < 200 && (ids.style.disabled !== false || !ids.style.now); n++) await new Promise((r) => { setTimeout(r, 5); }); };
  await settle();
  return { flor, style: () => ids.style.now.textContent, said: () => ids["deck-status"].textContent, lines: () => ids.repairs.kids.map((k) => k.textContent),
    press: async (id) => { await ids[id].tell("click"); }, choose: async (id, v) => { ids[id].value = v; await ids[id].tell("change"); } };
}

test("a presentation with markers and no style: the panel shows the style that the next citation gets", async () => {
  setup({});
  await mark(0, ["P1"]);
  deckDoc.tags.clear();
  const pane = await openPanel();
  assert.equal(pane.style(), "AMERICAN-CHEMICAL-SOCIETY");
  setup({});
  assert.equal((await openPanel()).style(), "Paper titles at the foot");
});

test("a style that is refused: the panel says why, and shows the file's own again", async () => {
  setup({});
  await titles([0, ["P1"]]);
  const pane = await openPanel();
  const had = pane.style();
  assert.match(had, /^Paper titles at the foot/);
  await pane.choose("style", "apa");
  assert.match(pane.said(), /can't tell where in the text they belong/);
  assert.equal(pane.style(), had);
});

test("Refresh says what is good to know, a citation doesn't", async () => {
  setup({});
  await titles([0, ["P1"]]);
  await session.addReferences();
  deckDoc.duplicate(4);
  await session.refresh();
  const pane = await openPanel();
  await pane.press("refresh");
  assert.equal(pane.lines().length, 1);
  assert.match(pane.lines()[0], /^Slide 6: nothing is left for the References list there/);
  pane.flor.selected = ["P2"];
  deckDoc.open = deckDoc.slides[1].id;
  await pane.press("use-selection");
  await pane.press("insert");
  assert.match(pane.said(), /2 references on 2 slides/);
  assert.deepEqual(pane.lines(), []);
});

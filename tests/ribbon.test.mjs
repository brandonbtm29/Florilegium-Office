// The Florilegium tab: its buttons in the manifests, and what they start in the pane.
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { connectRibbon } from "../shared/ribbon.js";

const root = new URL("../", import.meta.url);
const read = (p) => readFileSync(new URL(p, root), "utf8");
const names = {
  powerpoint: ["Insert Citation", "Insert Selected Citation(s)", "Go to Florilegium", "Update Citations and References", "Citation Style",
    "Citations in the Text", "Add References Slide", "Preferences", "Help"],
  word: ["Cite", "Cite Selected", "Edit Citation", "Citations Panel", "Update", "Style", "Open Paper", "More"],
};
const more = ["Update and Save", "Insert Reference List", "Turn All Citations into Text", "Turn This Citation into Text", "Turn Text Back into Citations", "Settings…", "Help"];
const styles = { powerpoint: ["Paper Titles at the Foot", "ACS", "APA", "Nature", "More Styles…"], word: ["ACS", "APA", "Nature", "More Styles…"] };

for (const app of ["powerpoint", "word"]) {
  const xml = read(`manifest/${app}.xml`);
  const text = Object.fromEntries([...xml.matchAll(/<bt:(?:String|Url|Image) id="([^"]+)" DefaultValue="([^"]*)"/g)].map((m) => [m[1], m[2]]));

  test(`${app}: one tab, named Florilegium, with its buttons`, () => {
    const tab = /<CustomTab id="Florilegium\.Tab">([\s\S]*?)<\/CustomTab>/.exec(xml)[1];
    assert.equal(text[/<Label resid="([^"]+)"\/>\s*$/.exec(tab)[1]], "Florilegium");       // the label comes last
    assert.ok(!/<OfficeTab|TaskpaneId/.test(xml));
    const buttons = [...tab.matchAll(/<Control [^>]*>\s*<Label resid="([^"]+)"/g)].map((m) => text[m[1]]);
    assert.deepEqual(buttons, names[app]);
    const menu = (name) => [...new RegExp(`id="Florilegium\\.${name}">[\\s\\S]*?<Items>([\\s\\S]*?)</Items>`).exec(tab)[1]
      .matchAll(/<Item [^>]*>\s*<Label resid="([^"]+)"/g)].map((m) => text[m[1]]);
    assert.deepEqual(menu("Style"), styles[app]);
    if (app === "word") assert.deepEqual(menu("More"), more);
    const ids = [...xml.matchAll(/<(?:CustomTab|Group|Control|Item)\b[^>]* id="([^"]+)"/g)].map((m) => m[1]);
    assert.equal(new Set(ids).size, ids.length);
  });

  test(`${app}: every button and every item of a menu has a picture in all sizes (Word for Mac draws a dark blue one otherwise, also on dark gray)`, () => {
    for (const part of xml.split(/<(?:Item|Control) /).slice(1)) {
      const own = part.slice(0, part.search(/<Action|<Items>/));
      assert.deepEqual([...own.matchAll(/<bt:Image size="(\d+)" resid="\w+\.\1"/g)].map((m) => Number(m[1])), [16, 20, 24, 32, 40, 48, 64, 80], /id="([^"]+)"/.exec(part)[1]);
    }
  });

  test(`${app}: every button has something to do in the add-in's page`, () => {
    const wanted = [...new Set([...xml.matchAll(/<FunctionName>(\w+)</g)].map((m) => m[1]))];
    const block = /connectRibbon\(\{([\s\S]*?)\n\}, Promise/.exec(read(`${app}/host.js`))[1];
    assert.deepEqual([...block.matchAll(/^ {2}(\w+):/gm)].map((m) => m[1]).sort(), wanted.slice().sort());
  });

  test(`${app}: the buttons run in the add-in's page, and every text and picture is there`, () => {
    assert.match(xml, /<Runtime resid="Host\.Url" lifetime="long"\/>/);
    assert.match(xml, /<FunctionFile resid="Host\.Url"\/>/);
    assert.ok(text["Host.Url"].endsWith(`/${app}/host.html`) && xml.includes(`<SourceLocation DefaultValue="${text["Host.Url"]}"/>`));
    assert.match(xml, /<Requirements>[\s\S]*<Set Name="SharedRuntime"\/>[\s\S]*<\/Requirements>\s*<DefaultSettings>/);
    for (const [, id] of xml.matchAll(/resid="([^"]+)"/g)) { assert.ok(text[id], id); assert.ok(id.length <= 32, id); }
    for (const [, id, value] of xml.matchAll(/<bt:String id="([^"]+)" DefaultValue="([^"]*)"/g)) assert.ok(value.length <= (/Tip|Description/.test(id) ? 250 : 125), id);
    for (const [id, url] of Object.entries(text).filter(([, v]) => /\.png$/.test(v))) {
      const file = url.split("/Florilegium-Office/")[1];
      assert.ok(existsSync(new URL(file, root)), file);
      const size = readFileSync(new URL(file, root)).readUInt32BE(16);                    // a PNG's width
      assert.equal(String(size), id.split(".")[1], file);
    }
    assert.ok(existsSync(new URL(`${app}/commands.html`, root)));     // manifests from before 0.4.0 still ask for it
  });
}

test("a button opens the pane, gives Office its click back, waits for the pane, then works", async () => {
  const log = [];
  const buttons = {};
  globalThis.Office = { actions: { associate: (name, fn) => { buttons[name] = fn; } },
    addin: { showAsTaskpane: async () => { log.push("open"); } } };
  try {
    let isReady;
    const ready = new Promise((r) => { isReady = r; });
    assert.equal(connectRibbon({ go: () => { log.push("go"); }, fail: () => { throw new Error("no"); } }, ready), true);
    const run = buttons.go({ completed: () => log.push("completed") });
    await new Promise((r) => { setTimeout(r, 5); });
    assert.deepEqual(log, ["open", "completed"]);
    isReady();
    await run;
    assert.deepEqual(log, ["open", "completed", "go"]);

    globalThis.Office.addin.showAsTaskpane = async () => { throw new Error("not here"); };
    const { warn, error } = console;
    console.warn = console.error = () => {};
    try {
      await buttons.go({ completed() {} });
      await buttons.fail({ completed() {} });          // nothing is thrown at Office
    } finally { Object.assign(console, { warn, error }); }
    assert.equal(log.at(-1), "go");
    globalThis.Office = {};                            // an old manifest or an old Office: the pane works without the tab
    assert.equal(connectRibbon({ go() {} }), false);
  } finally { delete globalThis.Office; }
});

// The files Word loads: the manifest, and the pages it points to.
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { ADDIN_VERSION } from "../shared/version.js";

const root = new URL("../", import.meta.url);
const read = (p) => readFileSync(new URL(p, root), "utf8");
const manifest = read("manifest/word.xml");
const SITE = "https://brandonbtm29.github.io/Florilegium-Office/";

test("the manifest is Word's own, with the add-in's version", () => {
  const id = (xml) => /<Id>([0-9a-f-]{36})<\/Id>/.exec(xml)[1];
  assert.notEqual(id(manifest), id(read("manifest/powerpoint.xml")));
  assert.equal(/<Version>([^<]+)</.exec(manifest)[1], `${ADDIN_VERSION}.0`);
  assert.match(manifest, /<Host Name="Document"\/>/);
  assert.match(manifest, /<Host xsi:type="Document">/);
  assert.match(manifest, /<CustomTab id="Florilegium.Tab">/);
  assert.ok(!/powerpoint|Presentation/i.test(manifest));
  const defined = new Set([...manifest.matchAll(/<bt:\w+ id="([^"]+)"/g)].map((m) => m[1]));
  for (const m of manifest.matchAll(/resid="([^"]+)"/g)) assert.ok(defined.has(m[1]), m[1]);
  const open = [];                                     // every tag is closed, in order
  for (const [, slash, name, own] of manifest.replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g, "").matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
    if (slash) assert.equal(open.pop(), name); else if (!own) open.push(name);
  }
  assert.deepEqual(open, []);
});

test("every button and every item of the menus has its own icon, in all sizes: without one Word for Mac draws a dark blue one, also on dark gray", () => {
  const parts = manifest.split(/<(?:Item|Control) /).slice(1);
  assert.equal(parts.length, 19);
  for (const part of parts) {
    const own = part.slice(0, part.search(/<Action|<Items>/));
    assert.deepEqual([...own.matchAll(/<bt:Image size="(\d+)" resid="\w+\.\1"/g)].map((m) => Number(m[1])), [16, 20, 24, 32, 40, 48, 64, 80], /id="([^"]+)"/.exec(part)[1]);
  }
});

test("every page and file the add-in asks for exists, with the current version in its address", () => {
  for (const [url] of manifest.matchAll(/https:\/\/brandonbtm29\.github\.io\/Florilegium-Office\/[^"<]+/g)) {
    assert.ok(existsSync(new URL(url.slice(SITE.length), root)), url);
  }
  const html = read("word/taskpane.html");
  for (const [, file, v] of html.matchAll(/(?:href|src)="((?!https)[^"?]+)(?:\?v=([\d.]+))?"/g)) {
    assert.ok(existsSync(new URL("word/" + file, root)), file);
    if (/\.(js|css)$/.test(file)) assert.equal(v, ADDIN_VERSION, file);
  }
  for (const name of ["taskpane", "host", "session", "plan", "cite", "document", "richtext", "zotero", "typed", "unformatted", "shown", "instant", "overview", "panel"]) {
    for (const [, file, v] of read(`word/${name}.js`).matchAll(/from "([^"?]+)(?:\?v=([\d.]+))?"/g)) {
      assert.ok(existsSync(new URL("word/" + file, root)), `${name}: ${file}`);
      assert.equal(v, ADDIN_VERSION, `${name}: ${file}`);
    }
  }
  const ids = new Set([...html.matchAll(/ id="([^"]+)"/g)].map((m) => m[1]));
  for (const [, id] of read("word/taskpane.js").matchAll(/\$\("([^"]+)"\)/g)) assert.ok(ids.has(id), id);
});

test("text colors of the pane: at least 4.5:1, light and dark", () => {
  const css = read("word/taskpane.css");
  const [light, dark] = [css.slice(0, css.indexOf("@media")), css.slice(css.indexOf("@media"))];
  const colors = (part) => Object.fromEntries([...part.matchAll(/--(\w+): (#[0-9a-f]{6})/g)].slice(0, 9).map((m) => [m[1], m[2]]));
  const lum = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    .map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)).reduce((s, c, i) => s + c * [0.2126, 0.7152, 0.0722][i], 0);
  const ratio = (a, b) => { const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };
  for (const set of [colors(light), { ...colors(light), ...colors(dark) }]) {
    for (const name of ["text", "quiet", "link", "ok", "problem"]) assert.ok(ratio(set[name], set.back) >= 4.5, `${name} ${ratio(set[name], set.back).toFixed(1)}`);
    assert.ok(ratio("#ffffff", set.accent) >= 4.5);
  }
});

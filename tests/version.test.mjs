// One version everywhere: a file that Office keeps from an older release breaks the pane.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
import { ADDIN_VERSION } from "../shared/version.js";

const read = (p) => readFileSync(new URL(`../${p}`, import.meta.url), "utf8");

test("the manifest, the changelog and every ?v= carry the add-in's version", () => {
  for (const app of ["powerpoint", "word"]) assert.ok(read(`manifest/${app}.xml`).includes(`<Version>${ADDIN_VERSION}.0</Version>`), app);
  assert.match(read("CHANGELOG.md"), new RegExp(`^## ${ADDIN_VERSION.replaceAll(".", "\\.")} - \\d{4}-\\d\\d-\\d\\d$`, "m"));
  for (const dir of ["shared", "powerpoint", "word"]) {
    for (const f of readdirSync(new URL(`../${dir}`, import.meta.url)).filter((x) => /\.(js|html)$/.test(x))) {
      const text = read(`${dir}/${f}`);
      for (const [, v] of text.matchAll(/\?v=([\d.]+)/g)) assert.equal(v, ADDIN_VERSION, `${dir}/${f}`);
      for (const [line] of text.matchAll(/^(?:import|export) .*from "\.[^"]*";$/gm)) assert.match(line, /\?v=/, `${dir}/${f}: ${line}`);
      // The page in the add-in's windows as well: an old one beside a new add-in, or the other way round, leaves out what the other says.
      if (dir === "word") for (const [address] of text.matchAll(/new URL\("[^"]*"/g)) assert.match(address, /\?v=/, `${dir}/${f}: ${address}`);
    }
  }
});

// Safari reads (?<=…) and (?<!…) since 16.4 only, and Word and PowerPoint for Mac use the Safari of the Mac: there the whole page wouldn't start.
test("no lookbehind in what runs in Office", () => {
  for (const dir of ["shared", "powerpoint", "word"]) {
    for (const f of readdirSync(new URL(`../${dir}`, import.meta.url)).filter((x) => /\.js$/.test(x))) assert.doesNotMatch(read(`${dir}/${f}`), /\(\?<[=!]/, `${dir}/${f}`);
  }
});

// Citations as plain text: what counts as one, and what it says.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { parseMarker } from "../word/typed.js";

const A = "RAB12CD34E";
const B = "RK4QG6M7SERLG";

test("papers, pages, words around them", () => {
  assert.deepEqual(parseMarker(`[[flor: Kim et al. 2020 #${A}]]`), [{ id: A }]);
  assert.deepEqual(parseMarker(`[[FLOR:#${A};Lee and Park 2021 #${B}]]`), [{ id: A }, { id: B }]);
  assert.deepEqual(parseMarker(`[[flor: see | -Kim 2020 #${A}, pp. 12-14; Lee #${B} ch. 3]]`), [
    { id: A, locator: "12-14", label: "page", prefix: "see", "suppress-author": true }, { id: B, locator: "3", label: "chapter" }]);
  assert.deepEqual(parseMarker(`[[flor: Kim #${A}, and others]]`), [{ id: A, suffix: " and others" }]);
});

test("everything else is the person's own text", () => {
  for (const text of ["[[flor: Kim 2020]]", "[[flor: Kim 2020 #12]]", `[[flor: Kim #${A}; Lee 2021]]`, "[[note]]", `{Kim, 2020 #${A}}`,
    `\\[ x = {${A}} \\]`, `[[flora: Kim #${A}]]`, `[[flor: Kim #${A}`, `[flor: Kim #${A}]`, "[[flor: ]]", ""]) assert.equal(parseMarker(text), null, text);
});

test("Word never searches with wildcards: it can hang for good on them (Word for Mac 16.121)", () => {
  for (const file of ["document", "session", "host", "taskpane"]) {
    assert.doesNotMatch(readFileSync(new URL(`../word/${file}.js`, import.meta.url), "utf8"), /matchWildcards/i, file);
  }
});

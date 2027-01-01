// A reference list per talk: which papers go in which list, and their numbers (shared/talks.js).
import { test } from "node:test";
import assert from "node:assert/strict";
import { talksOf, talkAt, numbersOf } from "../shared/talks.js";

const CITED = { 1: ["A", "B"], 2: ["B", "C"], 6: ["C", "D"], 8: ["A"], 12: ["E"] };

test("no list, or one: the whole presentation is one talk, wherever the list stands", () => {
  const ids = ["A", "B", "C", "D", "E"];
  assert.deepEqual(talksOf(CITED), [{ from: 0, to: Infinity, lists: [], ids }]);
  for (const s of [0, 4, 13]) assert.deepEqual(talksOf(CITED, [s]), [{ from: 0, to: Infinity, lists: [s], ids }]);
  assert.deepEqual(talksOf({}), [{ from: 0, to: Infinity, lists: [], ids: [] }]);
});

test("a list per talk: what is cited since the list before it", () => {
  assert.deepEqual(talksOf(CITED, [9, 4, 13]), [
    { from: 0, to: 4, lists: [4], ids: ["A", "B", "C"] },
    { from: 5, to: 9, lists: [9], ids: ["C", "D", "A"] },
    { from: 10, to: 13, lists: [13], ids: ["E"] },
  ]);
});

test("slides behind the last list belong to no list yet, and don't get lost", () => {
  const talks = talksOf(CITED, [4, 9]);
  assert.deepEqual(talks[2], { from: 10, to: Infinity, lists: [], ids: ["E"] });
  assert.equal(talksOf({ 1: ["A"], 6: ["B"] }, [4, 9]).length, 2, "nothing is cited there");
});

test("References slides right behind each other are one list that goes on", () => {
  assert.deepEqual(talksOf(CITED, [13, 14]), [{ from: 0, to: Infinity, lists: [13, 14], ids: ["A", "B", "C", "D", "E"] }]);
  assert.deepEqual(talksOf(CITED, [3, 4, 5, 9]).map((t) => [t.lists, t.ids]), [[[3, 4, 5], ["A", "B", "C"]], [[9], ["C", "D", "A"]], [[], ["E"]]]);
});

test("a slide put between two slides of one list doesn't make them two", () => {
  const cited = { 1: ["A"], 4: ["B"], 7: ["C"] };
  assert.deepEqual(talksOf(cited, [3, 5, 8], { 3: "a", 5: "a", 8: "b" }).map((t) => [t.from, t.to, t.lists, t.ids]), [[0, 5, [3, 5], ["A", "B"]], [6, 8, [8], ["C"]]]);
  assert.equal(talksOf(cited, [3, 5, 8], { 3: "a", 5: "c", 8: "b" }).length, 3, "a list the person made is one of its own");
});

test("the rest of a list whose first slide is gone doesn't join the list before it", () => {
  const cited = { 1: ["A"], 4: ["B"], 7: ["C"] };
  assert.deepEqual(talksOf(cited, [2, 5, 6], { 2: "a", 5: "gone", 6: "gone" }).map((t) => [t.lists, t.ids]), [[[2], ["A"]], [[5, 6], ["B"]], [[], ["C"]]]);
  assert.deepEqual(talksOf(cited, [2, 5, 8], { 2: "a", 5: "gone", 8: "gone" }).map((t) => t.lists), [[2], [5, 8]]);
});

test("slides that go count for nothing: what stood between the pages of a list belongs to the next talk", () => {
  const cited = { 1: ["A"], 3: ["B"], 6: ["C"] };
  const keys = { 2: "a", 4: "a", 5: "a", 7: "b" };
  assert.deepEqual(talksOf(cited, [2, 4, 7], keys).map((t) => [t.lists, t.ids]), [[[2, 4], ["A", "B"]], [[7], ["C"]]]);
  assert.deepEqual(talksOf(cited, [2, 4, 7], keys, new Set([4])).map((t) => [t.lists, t.ids]), [[[2], ["A"]], [[7], ["B", "C"]]]);
  assert.equal(talksOf({ 1: ["A"] }, [2, 3, 4], {}, new Set([3])).length, 1, "2 and 4 stand next to each other then");
});

test("slide numbers as text, as the keys of an object are", () => {
  assert.deepEqual(talksOf({ 1: ["A"], 6: ["B"] }, ["4", "5", "10"]).map((t) => [t.lists, t.ids]), [[[4, 5], ["A"]], [[10], ["B"]]]);
});

test("a new list before anything is cited is empty", () => {
  assert.deepEqual(talksOf({ 1: ["A"] }, [2, 7]).map((t) => t.ids), [["A"], []]);
});

test("numbers start at 1 in every talk", () => {
  const talks = talksOf(CITED, [4, 9]);
  assert.deepEqual(numbersOf(talkAt(talks, 2)), { A: 1, B: 2, C: 3 });
  assert.deepEqual(numbersOf(talkAt(talks, 8)), { C: 1, D: 2, A: 3 });
  assert.deepEqual(numbersOf(talkAt(talks, 30)), { E: 1 });
  assert.deepEqual(numbersOf(talkAt(talksOf({ 1: ["A"] }, [2, 7]), 9)), {});
});

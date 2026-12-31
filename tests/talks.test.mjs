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
  assert.deepEqual(talksOf(cited, [3, 5, 8], [5]).map((t) => [t.from, t.to, t.lists, t.ids]), [[0, 5, [3, 5], ["A", "B"]], [6, 8, [8], ["C"]]]);
  assert.equal(talksOf(cited, [3, 5, 8]).length, 3, "a list the person made is one of its own");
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

// Several talks in one presentation, each with its own References slide. No Office here, so it can be tested.
//
// A list holds what is cited on the slides since the list before it. With one list, or none, the whole presentation is one
// talk, wherever the list stands. References slides right behind each other are one list that goes on: a long one doesn't
// fit on one slide. Slides are counted from 0.

// `perSlide`: {slide: [IDs cited on it, in order]} (markers.js, planDeck); `refSlides`: the slides that have a reference list.
// `more`: those of refSlides that Refresh made for the rest of a long list: they stay with it when a slide has come in between.
// Returns the talks in order: [{from, to, lists, ids}]. `lists`: the slides of its list, none for what comes after the last
// list; `ids`: by first use in the talk, so the paper with number n is ids[n - 1].
export function talksOf(perSlide, refSlides = [], more = []) {
  const rest = new Set(more.map(Number));
  const lists = [];
  for (const s of [...new Set(refSlides.map(Number))].sort((a, b) => a - b)) {
    const last = lists[lists.length - 1];
    if (last && (last[last.length - 1] === s - 1 || rest.has(s))) last.push(s); else lists.push([s]);
  }
  const end = (list) => list[list.length - 1];
  const talks = lists.length < 2 ? [{ from: 0, to: Infinity, lists: lists[0] || [] }]
    : [...lists.map((l, i) => ({ from: i ? end(lists[i - 1]) + 1 : 0, to: end(l), lists: l })),
      { from: end(lists[lists.length - 1]) + 1, to: Infinity, lists: [] }];
  const slides = Object.keys(perSlide).map(Number).sort((a, b) => a - b);
  return talks.map((t) => ({ ...t, ids: [...new Set(slides.filter((s) => s >= t.from && s <= t.to).flatMap((s) => perSlide[s]))] }))
    .filter((t) => t.lists.length || t.ids.length || talks.length === 1);
}

// The talk a slide belongs to, and the numbers of its papers: {id: n}, from 1 in every talk.
export const talkAt = (talks, slide) => talks.find((t) => slide >= t.from && slide <= t.to) || null;
export const numbersOf = (talk) => Object.fromEntries((talk ? talk.ids : []).map((id, k) => [id, k + 1]));

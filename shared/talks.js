// Several talks in one presentation, each with its own References slide. No Office here, so it can be tested.
//
// A list holds what is cited on the slides since the list before it. With one list, or none, the whole presentation is one
// talk, wherever the list stands. References slides right behind each other are one list that goes on: a long one doesn't
// fit on one slide. Slides are counted from 0.

// `perSlide`: {slide: [IDs cited on it, in order]} (markers.js, planDeck); `refSlides`: the slides that have a reference list.
// `keys`: {slide: key} the slides that Refresh made for the rest of a long list have the key of its first slide: they stay with
// it when a slide has come in between, but don't join another list. `gone`: slides that this Refresh takes out.
// Returns the talks in order: [{from, to, lists, ids}]. `lists`: the slides of its list, none for what comes after the last
// list; `ids`: by first use in the talk, so the paper with number n is ids[n - 1].
export function talksOf(perSlide, refSlides = [], keys = {}, gone = new Set()) {
  const end = (list) => list[list.length - 1];
  const next = (a, b) => { while (gone.has(a + 1)) a += 1; return a + 1 === b; };
  const lists = [];
  for (const s of [...new Set(refSlides.map(Number))].filter((x) => !gone.has(x)).sort((a, b) => a - b)) {
    const last = lists[lists.length - 1];
    const same = last && last.some((x) => keys[x] !== undefined && keys[x] === keys[s]);
    if (last && (same || next(end(last), s))) last.push(s); else lists.push([s]);
  }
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

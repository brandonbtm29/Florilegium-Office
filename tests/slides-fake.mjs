// For the tests of long reference lists, a list per talk and the slide style without markers: made-up papers, and the real
// session and refresh on the stand-in for PowerPoint. `doc` and `session` are those of the test that runs.
import { test, afterEach } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { Doc } from "./fake-powerpoint.mjs";
import { lineCount } from "../shared/fit.js";
import { roomIn } from "../powerpoint/slide-styles.js";

export const deck = await import("../powerpoint/deck.js");
const { createDeckSession } = await import("../powerpoint/session.js");
Object.assign(deck.timing, { settle: 0, wait: 0 });

const SURNAMES = ["Abel", "Brun", "Carr", "Dole", "Egan", "Falk", "Gore", "Hahn", "Ives", "Jung"];
export const paper = (n) => ({ id: `P${n}`, type: "article-journal", title: `Sorption of made-up dye ${n} on carbon and on other things`,
  author: [{ family: `${SURNAMES[n % 10]}${"abcdefgh"[Math.floor(n / 10)]}`, given: "J." }, { family: "Lee", given: "M." }],
  "container-title": "Journal of Examples", volume: String(n + 1), page: `${n}1`, issued: { "date-parts": [[2000 + (n % 20)]] }, DOI: `10.1000/p${n}` });
export const LIBRARY = Object.fromEntries(Array.from({ length: 90 }, (_x, n) => [`P${n}`, paper(n)]));
const read = (p) => readFileSync(new URL(p.split("?")[0], new URL("../powerpoint/", import.meta.url)), "utf8");
const library = {
  items: async (_base, ids) => ({ items: ids.filter((i) => LIBRARY[i]).map((i) => LIBRARY[i]), missing: ids.filter((i) => !LIBRARY[i]) }),
  styles: async () => ({ default: "american-chemical-society", styles: [] }),
  style: async (_base, id) => ({ id, xml: read(`../tests/fixtures/${id}.csl`) }),
  locale: async () => null,
};
export let doc;
export let session;
export const setup = (options, slides = 4) => {
  doc = new Doc(Array.from({ length: slides }, (_x, i) => `Slide ${i} says this.`), options).install();
  session = createDeckSession({ deck, library, fetchText: async (p) => read(p) });
  session.connect("http://127.0.0.1");
};
afterEach(() => assert.deepEqual(doc.stray, []));             // nothing written on a slide that isn't open, on the web
export function both(name, fn, slides) {
  test(name, async () => { setup({}, slides); await fn(); });
  test(`${name} (web)`, async () => { setup({ web: true }, slides); await fn(); });
}

export const open = (i) => { doc.open = doc.slides[i].id; };
export const feet = (i) => doc.slides[i].shapes.filter((s) => s.tags.has("FLOR_SOURCES"));
export const lists = () => doc.slides.flatMap((s, i) => (s.shapes.some((x) => x.tags.has("FLOR_REFLIST")) ? [i] : []));
export const listBox = (i) => doc.slides[i].shapes.find((x) => x.tags.has("FLOR_REFLIST"));
export const entries = (i) => listBox(i).string.split("\n").slice(1).filter((l) => l !== "\u00A0" && !l.startsWith("doi.org/"));
export const titles = async (...cites) => {
  await session.changeStyle("slide-titles");
  for (const [slide, ids] of cites) { open(slide); await session.insert(ids); }
};
export const mark = async (slide, ids) => {          // a citation at the end of a slide's text, as numbers
  if (!doc.tags.has("FLOR_STYLE")) await session.changeStyle("american-chemical-society");
  open(slide);
  doc.at(doc.slides[slide].shapes[0], "this");
  return session.insert(ids);
};
// How high a list comes out, its heading included.
export const high = (i) => {
  const { text, width } = listBox(i);
  let at = 0;
  return 7.2 + text.toString().split("\r").reduce((sum, line) => {
    const size = text.look("size", at, Math.max(1, line.length));
    at += line.length + 1;
    return sum + lineCount(line, roomIn(width), { size, font: doc.font }) * size * 1.2;
  }, 0);
};
export const quiet = async (stays = null) => {          // a second Refresh writes nothing, and has nothing to say but `stays`
  await session.refresh();
  doc.writes.length = doc.tagWrites.length = doc.opened.length = 0;
  const r = await session.refresh();
  assert.deepEqual([doc.writes, doc.tagWrites, doc.opened, r.repairs.filter((l) => !stays || !stays.test(l.text))], [[], [], [], []]);
  return r;
};
// What an Undo can leave: `steps` gets a function for each round trip that wrote something, which makes the presentation what it was
// before it. `tags`: an Undo takes the tags back as well; nobody knows whether PowerPoint's does.
export const undoable = (steps, { tags = true } = {}) => {
  const copyOf = (t) => new Map(t);
  const snap = () => {
    const slides = doc.slides.map((s) => ({ s, tags: copyOf(s.tags), shapes: s.shapes.map((x) => ({ x, tags: copyOf(x.tags), top: x.top, height: x.height, chars: x.text && x.text.chars.map((c) => ({ ...c })) })) }));
    const own = copyOf(doc.tags);
    return () => {
      doc.slides.splice(0, doc.slides.length, ...slides.map(({ s }) => s));
      slides.forEach((o) => {
        o.s.shapes.splice(0, o.s.shapes.length, ...o.shapes.map(({ x }) => x));
        if (tags) o.s.tags = copyOf(o.tags);
        o.shapes.forEach((y) => {
          Object.assign(y.x, { top: y.top, height: y.height });
          if (y.chars) y.x.text.chars = y.chars.map((c) => ({ ...c }));
          if (tags) y.x.tags = copyOf(y.tags);
        });
      });
      if (tags) doc.tags = copyOf(own);
    };
  };
  let had = -1;
  doc.onSync = () => { const n = doc.writes.length; if (n !== had) steps.push(snap()); had = n; };
};

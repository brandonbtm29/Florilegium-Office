// What the pane says after a Refresh, in plain words. No Office here, so it can be tested.

import { shortName } from "../shared/cite.js?v=0.8.0";

const count = (n, one, many = one + "s") => `${n} ${n === 1 ? one : many}`;
const list = (names, word) => (names.length < 2 ? names.join("") : `${names.slice(0, -1).join(", ")} ${word} ${names[names.length - 1]}`);

// For a list, or `n` of them, that nothing is left for.
const noneLeft = (n) => "nothing is left for the References list there, because the one before it has all papers of the talk. You can delete " +
  `${n === 1 ? "that list, or the slide if nothing else is on it" : "those lists, or the slides if nothing else is on them"}.`;

const slides = (numbers) => `${numbers.length === 1 ? "Slide" : "Slides"} ${list(numbers.map(String), "and")}`;

// One line per thing Refresh found changed by hand. `problem`: the person has something to check. `isEvent`: it is said once, by the
// Refresh that found it, so the same words a second time are news.
export function repairLines({ repairs = [], gone = [], cited = [] }, items) {
  const name = (id) => shortName(items[id]);
  const names = (ids, word = "and") => list([...new Set(ids.map(name))], word);
  const lines = repairs.filter((r) => !["moved", "stays"].includes(r.kind)).map((r) => {
    const say = (text, problem = false) => ({ text: `Slide ${r.slide}: ${text}`, problem, ...(problem && ["dropped", "restored", "went"].includes(r.kind) ? { isEvent: true } : {}) });
    if (r.kind === "empty") return say(noneLeft(1), true);
    if (r.kind === "tall") return say("the lines at the foot need more room than the slide has. Take some papers out, or make the letters smaller.", true);
    if (r.kind === "long") return say("the References list runs off its slide. Move its box up, or make its letters smaller.", true);
    if (r.kind === "dropped" && r.foot) {
      return r.ids.every((id) => cited.includes(id)) ? say(`the line of ${names(r.ids)} isn't at the foot any more. It's still cited elsewhere in the presentation.`, !r.wasMoved)
        : say(`the line of ${names(r.ids)} isn't at the foot any more, so that citation was taken out. To put it back, insert it again.`, true);
    }
    if (r.kind === "dropped") {
      const shown = r.was && r.was !== "[?]" ? ` ${r.was}` : "";
      const marker = `the marker${shown}${/\p{L}/u.test(shown) ? "" : ` for ${names(r.ids)}`}`;
      return r.ids.every((id) => cited.includes(id))
        ? say(`${marker} isn't in this text box any more. It's still cited elsewhere in the presentation.`)
        : say(`${marker} isn't in the text any more, so that citation was taken out. To put it back, insert it again.`, true);
    }
    if (r.kind === "restored" && r.foot) return say(`the line of ${names(r.ids)} was changed by hand: “${r.was}”. It's as the style has it again.`, true);
    if (r.kind === "restored") return say(`“${r.was}” was changed by hand. It's ${r.now} again.`);
    if (r.kind === "went") return say(`“${r.was}” went out of the text together with its citation. If you need your words in it, type them again.`, true);
    if (r.kind === "words") return say(`the words “${r.was}” were typed over a citation. They stay, and ${r.now} now comes after them.`);
    if (r.kind === "unsure") {
      return say(`a marker was deleted, and Florilegium can't tell whether “${r.was}” is ${names(r.ids, "or")}. It was left as it is: ` +
        "delete it and insert the citation again.", true);
    }
    return say(`“${r.was}” looks like a citation but has no reference behind it. It was left as it is.`);
  });
  const moved = [...new Set(repairs.filter((r) => r.kind === "moved").map((r) => r.slide))];
  if (moved.length) {
    lines.push({ text: `${slides(moved)}: the citations went out of the text and to the foot of the slide, as this presentation's style has them.`, problem: true, moved: true });
  }
  const stays = repairs.filter((r) => r.kind === "stays");
  if (stays.length) {
    lines.push({ text: `${slides([...new Set(stays.map((r) => r.slide))])}: ${list([...new Set(stays.map((r) => r.was))], "and")} ${stays.length === 1 ? "stays" : "stay"} ` +
      "in the text, because this file doesn't have all of the papers. Start Florilegium, then click Update Citations and References. If your library doesn't have " +
      "them either, add them there and cite them again.", problem: true });
  }
  if (gone.length) lines.push({ text: `No longer cited in this presentation: ${names(gone)}.`, problem: true, isEvent: true });
  return lines;
}

// What isn't wrong, but good to know for a person who asks: one line each.
export function newsLines({ unlisted = null, strange = [], empty = [], removed = 0 }) {
  const lines = [];
  if (unlisted) {
    const { references: n, from, to } = unlisted;
    const where = from === to ? `Slide ${from} comes` : `Slides ${from} to ${to} come`;
    lines.push(`${where} after the last References slide, so ${n === 1 ? "the reference" : `the ${n} references`} there ${n === 1 ? "is" : "are"} in no list. ` +
      `To give ${n === 1 ? "it" : "them"} a list, click the last slide of that talk, then Add References Slide.`);
  }
  if (empty.length) lines.push(`${slides(empty)}: ${noneLeft(empty.length)}`);
  if (removed) {
    lines.push(`A reference list is shorter now, so ${removed === 1 ? "a slide that only had the end of it was" : `${removed} slides that only had the end of it were`} deleted.`);
  }
  if (strange.length) {
    lines.push(`${slides(strange)}: the references at the foot come from a presentation with another style. They stay as they are, and this presentation's ` +
      "list doesn't have them. To cite them here, insert them again, then delete those lines at the foot.");
  }
  return lines;
}

// The line above them: what the presentation cites now, and what stands in the way.
export function statusLine(r) {
  const lists = r.lists > 1 ? `, in ${r.lists} lists${r.numbered ? " with their own numbers" : ""}` : "";
  const parts = [r.references ? `${count(r.references, "reference")} on ${count(r.slides, "slide")}${lists}.` : "No citations yet."];
  if (r.changedMeanwhile.length) {
    parts.push(`Slide ${r.changedMeanwhile.join(", ")} changed meanwhile and was left alone. Click Update Citations and References again.`);
  }
  if (r.isFull) {
    parts.push("A reference list is too long for its slide, and PowerPoint didn't open a new one for the rest. Click Update Citations and References again.");
  }
  if (r.isSplit) {
    parts.push(`Each References slide has only the papers of its own talk now${r.numbered ? ", and the numbers start at 1 in each" : ""}.`);
  }
  if (r.missing.length) {
    parts.push(`${count(r.missing.length, "cited reference isn't", "cited references aren't")} stored in this file. ` +
      "Start Florilegium, then click Update Citations and References.");
  }
  return { text: parts.join(" "), problem: r.changedMeanwhile.length > 0 || r.isFull || Boolean(r.isSplit) || r.missing.length > 0 };
}

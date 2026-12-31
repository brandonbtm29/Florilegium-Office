// What a citation's hidden data notes of the text it shows: Zotero's `formattedCitation` (RTF) and `plainCitation`. No Office here, so it can
// be tested.
//
// In a style with numbers, Florilegium notes a "#" where a number stands: "[#, p. 4]". A new citation far in front gives all others another number,
// and Update writes only the numbers in the text then. The data stays as it is: it holds the whole reference, and in Word for Windows
// it took 1.2 of the 2.8 seconds that the numbers of 138 citations took (2026-12-31), far more in a document that Word has become slow with.
//
// Zotero takes a text that isn't the `plainCitation` for one changed by hand, and leaves a citation alone if its `formattedCitation` is what it
// would write. So an old number may stand in neither. With "#" in the one and without the other, Zotero writes its own text and both notes at its
// next Refresh, and asks nothing (10.0.11 and 11.0).

import { plainText, rtfRuns, runsRtf, sameText } from "./richtext.js?v=0.8.0";

const OPEN = "#";
// Whether the data leaves the numbers open. Zotero always notes a `plainCitation`.
export const isOpen = (props) => !props.plainCitation && String(props.formattedCitation || "").includes(OPEN);

// The numbers that `text` has where `noted` leaves them open: ["3", "5"], or null if anything else is different. Kinds of space don't count: Word
// changes some on their way in.
const SPACES = "[\\s\\u00a0\\u200b\\u200e\\u200f]";
const patternOf = (noted, number = "(\\d+)") => noted.split(OPEN)
  .map((part) => part.split(new RegExp(`${SPACES}+`)).map((s) => s.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&")).join(`${SPACES}*`)).join(number);
function numbersOf(noted, text) {
  const m = new RegExp(`^${patternOf(noted)}${SPACES}*$`).exec(String(text || ""));
  return m && m.slice(1);
}

// Whether a citation shows what its data notes (or its data notes nothing). In a style with numbers a number typed over by hand isn't seen: the
// next Update puts it right. Any other change is.
export function isAsNoted(props, text) {
  if (props.plainCitation) return sameText(props.plainCitation, text);
  return !isOpen(props) || Boolean(numbersOf(plainText(rtfRuns(props.formattedCitation)), text));
}

// What `text` still has of the noted text, when the person has typed something beside it or into its brackets: "[see 2]" -> "2". null if that isn't in it, or
// if it could be in more than one place.
export function notedIn(props, text) {
  const noted = (isOpen(props) ? plainText(rtfRuns(props.formattedCitation)) : props.plainCitation || "").replace(/^[^\p{L}\d#]+|[^\p{L}\d#]+$/gu, "");
  if (!noted) return null;
  const all = [...String(text || "").matchAll(new RegExp(`(^|[^\\p{L}\\d])(${patternOf(noted, isOpen(props) ? "\\d+" : OPEN)})(?![\\p{L}\\d])`, "gu"))];
  return all.length === 1 ? all[0][2] : null;
}

// The noted text as runs, with the numbers that the citation shows, `text`.
export function notedRuns(props, text) {
  const runs = rtfRuns(props.formattedCitation || "");
  const numbers = isOpen(props) ? numbersOf(plainText(runs), text) : null;
  let k = 0;
  return numbers ? runs.map((r) => ({ ...r, text: r.text.split(OPEN).reduce((all, part) => all + numbers[k++] + part) })) : runs;
}

// Notes a text, `runs`. `open`: the same with a "#" for each number, or null for a text that has none.
export function note(props, runs, open = null) {
  props.formattedCitation = runsRtf(open || runs);
  if (open) delete props.plainCitation; else props.plainCitation = plainText(runs);
}

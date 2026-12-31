// What citeproc gives for the reference list, with each text at its own reference. No Office here.
//
// citeproc names every reference (`entry_ids`), but leaves out the text of one for which the style prints nothing: a web page with only an address, in a style that
// lists authors, title and journal. The texts of all others after it would stand at the wrong reference then, and the last ones would have none.

// null (the style has no list) or {meta: what citeproc says of the whole list, entries: [{id, text}] in its order, with "" for one that prints nothing}.
export function bibliographyOf(engine) {
  const made = engine.makeBibliography();
  if (!made) return null;
  const [meta, texts] = made;
  const ids = meta.entry_ids.map((group) => String(group[0]));
  if (texts.length === ids.length) return { meta, entries: ids.map((id, i) => ({ id, text: String(texts[i]) })) };
  const alone = new Map(ids.map((id) => [id, String(engine.makeBibliography({ select: [{ field: "id", value: id }] })[1][0] || "")]));
  const printed = ids.filter((id) => alone.get(id));
  // As they stand in the list, where they can be told apart: a dash may take the place of names that the entry before has too.
  const text = printed.length === texts.length ? new Map(printed.map((id, i) => [id, String(texts[i])])) : alone;
  return { meta, entries: ids.map((id) => ({ id, text: text.get(id) || "" })) };
}

const plain = (text) => String(text || "").replace(/<[^>]*>/g, "").trim();
const peopleOf = (item) => (item.author || item.editor || []).map((p) => p.family || p.literal || p.given || "").filter(Boolean);
const yearOf = ({ issued }) => (issued && ((issued["date-parts"] && issued["date-parts"][0] && issued["date-parts"][0][0]) || issued.literal)) || "";
const addressOf = ({ DOI, URL }) => (DOI ? "https://doi.org/" + String(DOI).replace(/^https?:\/\/(dx\.)?doi\.org\//i, "") : String(URL || "").trim());

// Whether an entry (without its formats) says nothing: it is empty, or only a number.
export const saysNothing = (text) => /^[^\p{L}\p{N}]*(?:\d+[^\p{L}\p{N}]*)?$/u.test(text);
// Whether a style may print nothing for a reference because there is nothing to print. With authors and title it does that on purpose: APA cites a letter or an interview in the text only.
export const isBare = (item) => !plain(item.title) && !peopleOf(item).length;
// What stands for a reference for which the style prints nothing: what it has, "Kim 2020. A letter. https://example.org". `said`: what the style has printed all the same, a number or a sign. That
// may be the title ("1984") or a name, which isn't said twice.
export function bareOf(item, said = "") {
  const people = peopleOf(item);
  const who = people.length > 2 ? `${people[0]} et al.` : people.join(" and ");
  const all = [who && `${who} ${yearOf(item)}`.trim(), plain(item.title), addressOf(item)].filter(Boolean);
  const letters = (text) => text.replace(/[^\p{L}\p{N}]/gu, "");
  const isSaid = (text) => Boolean(said) && (letters(text) ? letters(text) === letters(said) : said.includes(text));
  return all.length ? all.filter((text) => !isSaid(text)).join(". ") : "(a reference without authors, title or address)";
}

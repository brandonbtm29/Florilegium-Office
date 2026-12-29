// What a document may carry of a reference. The person's own remarks sit in some of its fields (`note` is Zotero's Extra
// box), and a document is shared with others, so those stay in the library.

const PRIVATE = ["abstract", "annote", "keyword", "citation-key", "call-number"];

// A copy without the abstract and the private fields. Of the note only PMID and PMCID lines stay: some styles print
// those. An old name of the short title becomes today's, as Zotero does it. A copy of a copy is the same.
export function itemForDocument(item) {
  const out = JSON.parse(JSON.stringify(item));
  for (const key of PRIVATE) delete out[key];
  if (out.shortTitle) out["title-short"] = out.shortTitle;
  delete out.shortTitle;
  if (out.note !== undefined) {
    const kept = String(out.note).split(/\r?\n/).map((s) => s.trim()).filter((s) => /^(PMID|PMCID):\s*\S+$/i.test(s));
    if (kept.length) out.note = kept.join("\n"); else delete out.note;
  }
  return out;
}

// The same for references by ID.
export const itemsForDocument = (items) => Object.fromEntries(Object.entries(items || {})
  .filter(([, item]) => item && typeof item === "object").map(([id, item]) => [id, itemForDocument(item)]));

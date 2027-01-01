# Florilegium for Office

Office add-ins for Florilegium, a free citation manager:
citations in PowerPoint, and a first version for Word.

**Status: early.** Version 0.8.0 cites in PowerPoint: search your library and cite on a slide, with the paper's title at the foot
of the slide or with a marker in its text (a number, or author and year), and get References slides in the style you pick. The Word add-in is new and still being tested: use it on copies of your documents
([`word/CHECK.md`](word/CHECK.md) lists what to try).

## Using it

Everything is on the **Florilegium** tab. The buttons work without a panel; a small window opens only to choose something, or
when there is something you need to know.

1. Start Florilegium, open a presentation and go to the slide. A new presentation has the style *Paper titles at the foot*, which puts nothing in
   the text. With any other style, click in the slide's text where the citation goes.
2. **Insert Citation** opens a search window: type, tick one or more papers (or choose one with the arrow keys) and press Enter.
   Papers you ticked stay chosen while you search for more. **Insert Selected Citation(s)** cites what is selected in
   Florilegium's list right away.
3. After moving, copying or deleting slides or text, click **Update Citations and References**. It numbers the citations again
   and repairs markers that were changed by hand.
4. **Add References Slide** adds a full list at the end. A list that is too long for one slide goes on to the next, unless you
   have made it fit with closer lines or two columns. A presentation can hold several talks, each with its own list: go to the last slide of
   a talk and click the button again. A list has the papers since the list before it, and the numbers start at 1 in each talk. As long as
   there is only one list, it has all papers, wherever it stands.
5. **Citation Style** sets how everything looks. With a style such as APA, *Citations in the Text* chooses between
   "(Kim et al., 2020)" and numbers.
6. **Go to Florilegium** brings it to the front.

With *Paper titles at the foot*, the lines at the foot of a slide are its citations: first author, title, journal, year. Delete a line to take
that paper out, copy the box to another slide to cite its papers there, or write words of your own in it: they stay. A title that is too long for the line is
cut. Going over from a style with markers takes them out of the text, and the add-in can't put them back, so it asks first. If you want numbers, or
author and year, in the text, choose such a style before the first citation: later you have to delete the lines and cite the papers again.

The presentation keeps the references it cites and the style, so anyone it is shared with can Refresh it with
the add-in, even without Florilegium.

## Word (first version)

Word citations are stored in Zotero's own format, so coauthors can refresh the document in Zotero, and Florilegium
refreshes theirs. In Word for the web the add-in only reads for now, and the citations panel lists no text markers.

- **Cite** opens the search window, **Cite Selected** cites what is selected in Florilegium's list.
- **Edit Citation** adds a page or words before or after, or leaves out the author or the year. Click in the citation first.
- **Citations Panel** opens a list of all citations beside the text, in the order of the text or by paper, with a search. Click
  one to go to it. It marks what needs a look, such as a citation you changed by hand or a retracted paper.
- **Update** numbers everything again and never overwrites a citation you changed by hand without asking. (Only a number you typed over is
  put right without a question, in styles with numbers.)
- **Style** sets how citations and the reference list look.
- **Open Paper** opens the paper of the citation at the cursor in Florilegium. Anywhere else it brings your library to the front.
- **More > Insert Reference List** puts the reference list at the cursor.

**Cite** can show a paper in other ways too, under *Show as*: in a sentence ("Kim et al. (2020)"), without the author,
without the year, or only in the reference list. To take a paper out that is only in the list, click in the list and choose
**Edit Citation**.

**More > Turn All Citations into Text** (or *This Citation*) makes text markers of them, for heavy editing, Track Changes or Google
Docs; **Update** makes them citations again.

**More > Settings** sets for each document when citations are updated:

- *While you write*: a moment after you stop typing. After you open a document, this begins with your first click on the Florilegium tab.
- *At each click*: the usual way. Every button that changes a citation also puts the others and the reference list in order.
- *Number as you go*: the quickest in a long document. **Cite** puts in the new citation and changes nothing else: a paper that is cited
  already keeps its number, a new one gets the next free number. Until you click **Update**, the numbers don't follow the order of
  the text, and new papers aren't in the reference list. The citations panel says how many citations wait. Choosing another setting puts
  everything in order at once.

**More > Update and Save** updates everything and then saves the document. Word doesn't tell add-ins when you save or close a
document, so with *Number as you go* use this before you send it to someone.

A document with EndNote citations: choose **Library > Convert a Word document…** in Florilegium. It makes a copy with the
same text whose citations Florilegium and Zotero can refresh.

Citations typed as text: `[[flor: Kim et al. 2020 #RAB12CD34E]]` becomes a citation when you click **Update**. In
Florilegium, right-click references > **Copy as text marker**. Several papers go in one marker with `;` between them. Put
words in front with `|` and a page behind the ID (`[[flor: see | Kim 2020 #RAB12CD34E, p. 12]]`), and `-` before the name
to leave out the author, or before the year to leave that out. Only the ID after `#` counts, and only if the paper is in your library.

With Track Changes on, a citation you delete keeps its number and its entry in the list until the deletion is accepted, because it is still in
the document until then. A text marker in which you deleted letters stays text until you accept or reject that. If Word shows deletions in balloons, it
becomes the citation you see.

## How it works

The add-in is a web page served from this repository (GitHub Pages), so it works in PowerPoint on Windows,
on Mac and on the web, for anyone the presentation is shared with. It talks only to Florilegium on **your own
computer**, at `127.0.0.1` (HTTPS on port 23121, or http on port 23120). Nothing from your library is sent anywhere
else, and nothing outside your computer can reach Florilegium.

Presentations carry the data of the references they cite (CSL-JSON in hidden tags, without abstracts, keywords or your
own notes) and the style, so citations stay readable, and can be refreshed, for people who don't have Florilegium. Formatting runs in the add-in with
citeproc-js, the same engine as Florilegium and Zotero.

## Install (sideload)

The manifest is [`manifest/powerpoint.xml`](manifest/powerpoint.xml) (download it first). For Word it is
[`manifest/word.xml`](manifest/word.xml); the steps are in [`word/CHECK.md`](word/CHECK.md).

- **PowerPoint for the web:** Home > Add-ins > Advanced (or *More add-ins*) > My add-ins > **Upload My Add-in**,
  then choose the manifest.
- **PowerPoint for Mac:** copy the manifest into
  `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef` (create the `wef` folder if needed), restart
  PowerPoint, then Home > Add-ins and pick Florilegium. The **Florilegium** tab is there until you quit PowerPoint; pick
  the add-in again after a restart.
- **PowerPoint for Windows:** put the manifest in a shared folder, add that folder under File > Options > Trust
  Center > Trust Center Settings > Trusted Add-in Catalogs (tick *Show in Menu*), restart PowerPoint, then
  Home > Add-ins > Advanced > Shared Folder.

Florilegium itself will set this up on its first run later on.

## Development

Plain HTML, CSS and JavaScript modules: no build step. Office.js loads from Microsoft's CDN. Tests run with Node:

```
node --test 'tests/*.test.mjs'
```

## Third-party files

- `vendor/citeproc.js`: citeproc-js by Frank Bennett (https://github.com/Juris-M/citeproc-js), dual-licensed
  CPAL 1.0 or AGPL 3.0 (`vendor/LICENSE-citeproc-js.txt`); used here under the AGPL. The same version Florilegium
  bundles, with its last line changed from `module.exports = CSL` to `export default CSL;`.
- `assets/cite-*.png`, `edit-*`, `help-*`, `library-*`, `preferences-*`, `refresh-*`, `references-*`, `selected-*`, `style-*`,
  `text-*`, `instant-*`, `unformat-*` and `assets/tab/`: icons from Lucide (https://lucide.dev), ISC
  license (`assets/LICENSE-lucide.txt`), colored for this project.
- `vendor/locales-en-US.xml`: the CSL US English locale (https://github.com/citation-style-language/locales),
  CC BY-SA 3.0.
- `tests/fixtures/*.csl`: CSL styles from https://github.com/citation-style-language/styles (CC BY-SA 3.0; authors
  listed in each file), for the tests only.
- `styles/*.csl` are this project's own.

## License

GNU Affero General Public License v3.0 or later (AGPL-3.0-or-later), the same as Florilegium. See [LICENSE](LICENSE).

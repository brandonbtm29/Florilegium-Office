# Changelog

All notable changes to the Florilegium add-ins are listed here, newest first. Versions follow
[Semantic Versioning](https://semver.org/).

## Not released yet

### Fixed

- Word: a paper that Cite puts behind an entry in another paragraph style, or in the place of the first or the last one, gets the style of the
  list right away. Before, it got the style of that entry until the next Update. Entries that you gave another style keep it with Cite.
- Word: you type words into an entry, choose a style without numbers, and the change stops because you go on typing. The next Update
  names the words you typed. Before, it named the whole beginning of the entry, with its old number.
- Word: a number or a word typed in front of an entry's own number stays with Cite, and Update names it. Before, the entry ended up with two numbers, or
  the wrong one was named.
- Word: a document that Florilegium 0.6.5 or older has updated lost its own copy of the papers that are *Only in the reference list*, and Zotero's Refresh could then
  take them out of the list for good. The next update puts the copy back, if Florilegium is running.
- Word: right after a new version comes out, an old window can't open beside the new add-in anymore, or the other way round.
- PowerPoint: an article with nothing but a year and a DOI showed only the year at the foot of a slide. Now it shows the DOI too.

## 0.8.0 - 2026-12-31

A new Florilegium tab in Word, and a panel that lists the citations of the document. Both need the new `manifest/word.xml`: put it in
the place of the old one and restart Word. With the old one everything still works, but messages use the names of the new buttons.

### Added

- **Citations Panel**: a list of all citations beside the text, footnotes included, under the headings of your document. Click
  one and Word goes to it; click in a citation in the text and the panel marks it. From the list you can edit a citation or open its paper.
  - *By paper* shows each cited paper once, with every place where it is cited, and can cite it again at the cursor.
  - Search by author, title, year or your own text. Accents don't matter.
  - *Need a look* shows only what may be wrong: a citation you changed by hand, one that can't be read, a retracted paper, a text marker
    whose paper isn't in your library.
  - It follows what you write a moment after you stop, and stays where you scrolled to. Word opens it on the right.
  - Close it before the last save of a document. Word keeps an open panel in the file, and may say "This add-in is no longer available" when the file
    is opened again. That message does no harm, and the panel tells you about it until you click *Got it*.
- **Open Paper** opens the paper of the citation you are in. Anywhere else it brings your library to the front.
- **Number as you go**, for long documents (More > Settings). Cite puts in the new citation with its number and changes nothing
  else. It still reads the document first, but it writes no more in a long one than in a short one. A paper that is cited already
  keeps its number, a new one gets the next free number. Letters go the same way: a second paper of (Kim, 2020) is (Kim,
  2020b). Until you click Update, the numbers don't follow the order of the text, and new papers aren't in the reference list. Edit Citation changes only that one citation too. The citations panel says how many
  citations wait, with a link to update them. It takes the place of *Only when you click Update*, which put in text markers. *At
  each click* stays the usual setting.
  When Cite or While you write takes longer than five seconds for the second time, in a document with 20 citations or more, a window asks once whether
  you want this setting. You can also say that it shouldn't ask again in this document.
- **More > Update and Save** updates everything and then saves the document. Word doesn't tell add-ins when you save or close a
  document, so the update can't run by itself then. If the update stops, the document isn't saved, and a window says why. A new document
  that has no name yet is saved too: Word asks for the name. If the update has something to tell you, that comes first.

### Changed

- **The tab has eight big buttons in three groups**, with new icons: *Cite* (Cite, Cite Selected, Edit Citation), *This Document*
  (Citations Panel, Update, Style) and *Florilegium* (Open Paper, More).

  | Until now | Now |
  |---|---|
  | Insert Citation, Insert Selected Citation(s) | Cite, Cite Selected |
  | Update Citations and Bibliography | Update |
  | Go to Florilegium, Edit Library Reference | Open Paper |
  | Insert Bibliography | More > Insert Reference List |
  | Convert Citations | More > Turn All Citations into Text, Turn This Citation into Text, Turn Text Back into Citations |
  | Instant Formatting | More > Settings, "When citations are updated in this document" |
  | Preferences, Help | More > Settings, More > Help |

- **Updates in a long document are quicker.** When a paper comes or goes, only the entries of the reference list that change are written,
  not the whole list. That also means far fewer steps to undo. The first Update after you open a document looks at the whole list too, and
  writes only the entries that aren't as the style has them. Only a new style still writes all of it.
- **A new style, and the first update after Word has started, should no longer take up to 50 seconds** in a list of 150 entries in Word for
  Windows. Nearly all of that went into asking Word about the indents and spacing of each entry. Florilegium now reads the list in one go.
- **A new number no longer rewrites a citation's hidden data**, only the number in the text. That was close to half of the time an update
  took in Word for Windows, and more in a document that Word has become slow with. It also halves the steps to undo. One thing works in
  another way now, in styles with numbers: if you type over just the number, the next update puts the right one back without asking.
  Any other change by hand is still asked about. Zotero 10 and 11 cope with such documents, but in these styles their Refresh writes over words
  you typed into a citation and doesn't ask. So click Update in Florilegium first and choose *Keep mine*.
- **When much of the reference list changes, or anything in a list of 40 entries or more, it is written in one piece**: one to two seconds for
  140 entries in Word for Windows, one to five in Word for Mac, and one step to undo, not one for each number. Florilegium looks at the list afterwards. If Word did anything else with it, it takes that back and
  writes entry by entry as before. That is also what it does for a list with something of yours in it, such as a comment. Tracked changes in other
  entries stay as they are.
- **Words you typed into an entry of the reference list stay when you cite.** Cite, Edit Citation and While You Write only give that entry its new
  number. Update still writes the list as the style has it, but now a window says which words it took out, and where. The same goes for another style,
  and for words you type in the list while an update runs. If an update has to stop, its window names the
  words that had already gone. To change an entry for good, change the reference in Florilegium.
  A journal name that you made shorter counts as yours too, and a number you typed in front of an entry in a style without numbers. So does an entry with words of yours in it when you no longer cite its paper: it stays until Update.
- **A line of your own in the reference list stays when you cite**, and Update names it when it takes it out. After you open a document, Florilegium can't
  always tell such a line from the entry of a paper you no longer cite. So the first Cite leaves what it isn't sure of and names it in a window, and Update takes
  it out. In a style with numbers, that is only an entry at the end of the list: further up, the numbers tell.
- A text marker that stands in the reference list stays there when you cite, and a window says so once. Update takes it out and names it. Citations belong in the text.
- **Papers with the same author and year stand in the order of their letters**: (Kim, 2020a, 2020b), also when you picked b first. Update puts the
  citations right that you have already. *Keep this order* in Edit Citation still keeps yours.
- Update also puts an entry of the reference list right that has got another paragraph style, such as Normal, the first and the last one too.
- The list is no longer emptied before it is written, so saving in the middle of an update no longer stores half a list. With a new style,
  which may put the papers in another order, one may be missing or stand there twice until the update is done.
- While it works, the bar in the window shows how far it is.
- PowerPoint's tab is the same as before.

### Fixed

- **Word froze for good at Update** when letters inside a text marker, `[[flor: Kim 2020 #ID]]`, had been deleted with Track Changes on. Seen
  in Word for Mac. The cause is Word's own search with wildcards, so the add-in now searches for plain text only. It also no longer asks Word
  about tracked changes near a link, a cross-reference or another field, which may freeze Word too.
- **After Edit Citation, the next word you type goes behind the citation.** With the cursor in a number it went into the citation.
- **PowerPoint: a reference with only a DOI or an address put wrong papers at the foot of slides.** The short style prints authors, title and journal. For a web page
  that has none of them, the papers after it moved up by one, and the last one read "undefined". Now such a reference shows its address, and all others
  keep their own text. Click *Update Citations and References* in presentations that have one. In Word, most styles print the address. If a
  style has nothing to print for such a paper, a window now says so.
- The Close button of a window with much to say stays in sight. The text above it scrolls.
- **What you type or cite in a leftover "[?]" stays.** Undo right after Cite may stop at a citation that says only "[?]". If you typed on or cited
  again with the cursor in it, the next Update took that out together with the "[?]". Now only the "[?]" goes, also when you typed several
  paragraphs there.
- **No window stays open for good when you open the citations panel for the first time** in Word for Mac. Word can't close a window then that was
  already open. So Citations Panel now closes the open one first, and shows none until the panel is there.
- When you chose *Use the style's* for a number you had changed by hand, it came back, but wasn't raised.
- What you choose about a citation you changed by hand counts for that update only. If you changed it the same way again later, it was written over
  without a question.
- When a button's job failed after you had closed its window, nothing said so.
- With another style, the last entry of the reference list kept the space above it and the right indent that it had of its own.
- *Only in the reference list* for a cited paper that Zotero's Edit Bibliography had taken out of the list puts it back.
- A text marker without its `]]` at the end, or with a square bracket in it, was skipped without a word. Update now names it and says why.
- A text marker with a link or a cross-reference between its brackets stays text, and Update says so. The link went with the marker before.
- *In a sentence* right behind a word puts a space first.
- An entry of the reference list that you changed by hand in Zotero gets its present number. It kept the one it had when you changed it.
- "This add-in is no longer available", in a document from an older version with While You Write, goes away with the first button that changes
  the document. Until now only Update and Preferences did that.

## 0.7.0 - 2026-12-30

Never published by itself: all of it came out with 0.8.0.

More ways to cite in Word, and citations as plain text for heavy editing. The two new menus on the tab need the new
`manifest/word.xml`: put it in the place of the old one and restart Word. Everything else is there without it.

### Added

- **Citations in a sentence, in Insert Citation under "Show as".** *In a sentence* writes "Kim et al. (2020)": the name is your own
  text, and the citation behind it follows the style, so with numbers it is "Kim et al. [1]". *Without the author* gives
  "(2020)", *Without the year* gives "(Kim et al.)", which Edit Citation can now do too.
- **Papers only in the reference list**, also under "Show as". The document has to have a list already. To take one out again,
  click in the list and choose Edit Citation. Zotero's Refresh takes out papers it doesn't know; Update Citations and Bibliography
  puts them back.
- **Convert Citations** (new menu): all citations, or the one you clicked in, become text such as `[[flor: Kim 2020 #RAB12CD34E]]`, for
  moving much text around, a coauthor's Track Changes, or Google Docs. Update Citations and Bibliography makes them citations
  again, with their pages and words. Citations you changed by hand, and papers that aren't in your library, stay citations. It
  needs Word 16.100 or later on a Mac, version 2508 or later on Windows.
- **Instant Formatting** (new menu, also in Preferences), for each document:
  - *While You Write*: a text marker you type becomes a citation a few seconds after you stop, and the numbers follow when
    you move or delete a citation. It asks nothing; a citation changed by hand waits for Update. After you open a document it begins
    with your first click on the Florilegium tab.
  - *At Each Click*: as until now. This stays the usual way.
  - *Only When You Click Update*: Insert Citation puts in a text marker, which is quick in a long document. While citations are
    text, the document is set to this by itself, and Update sets it back.

### Changed

- When Word can't put a citation where a text marker is, such as right behind an equation, that marker stays as text and the others
  still become citations. Until now the whole update stopped.
- The cursor stays behind a text marker that becomes a citation, so you can go on typing.
- A text marker also stays as text, and Update says why, when it has a footnote, a citation or a picture in it, or tracked changes. One in
  the reference list is named too, because the list is written anew.

### Fixed

- In a text marker, words behind a paper such as "passim" or "personal communication" were read as a page, and so was "part 3". Words
  stay words now, and "part 3", "line 4" or "note 2" are the part, the line and the note.
- A text marker that Word made to start with a capital, `[[Flor: …]]`, is found.
- An insert that was cut short left "[?]" in the text for good. Update takes it out and says so.
- Update asks before it changes a citation you had changed by hand in Mendeley.
- Edit Citation could say "This citation changed or was deleted meanwhile" when only its number had changed.

### Good to know

- After a change between a style with raised numbers and another one, check the space behind a name in a sentence: it is your own
  text, so "Kim et al." and its raised number have none in between. A message reminds you when there are such citations.
- Undo takes back what *While You Write* did in several steps, about four for a text marker. A marker that Undo has brought back stays
  text until you click Update. In between, the marker and its citation stand side by side. If you click Update then, it takes the marker
  out and says so. When it can't tell whether the two belong together, it leaves both and says that too.

## 0.6.5 - 2026-12-30

### Fixed

- **Word froze for good at Update** when letters inside a text marker, `[[flor: Kim 2020 #ID]]`, had been deleted with Track Changes on. Seen
  in Word for Mac. The cause is Word's own search with wildcards, so the add-in now searches for plain text only. Such a marker stays as text,
  and the message says to accept or reject the change first.
- A text marker that was deleted with Track Changes on no longer comes back as a citation.
- A text marker with a citation, a link or another field inside its brackets stays as it is. Update used to take that out with it.

## 0.6.4 - 2026-12-29

Florilegium and Zotero in the same Word document.

### Fixed

- **Adding a citation from the Zotero tab after a style change in Florilegium.** Zotero stopped each time with "experienced an
  error updating your document" until you clicked its Refresh, and left {Citation} in the text. It now adds the citation. If a
  {Citation} is still in a document, delete it, or click in it and choose Add/Edit Citation on the Zotero tab.
- **Zotero undid changes made with Florilegium.** When Zotero added its next citation, a paper removed with Edit Citation came
  back, corrected details of a paper that isn't in your Zotero library went back to the old ones, and a paper cited with both
  programs could be listed twice.
- **The reference list takes the line spacing and indents of a new style.** It kept those of the first one. To put a list right
  that has the wrong ones: choose its style once more. Your own changes to the list's style stay until you choose a style again.
  This also works in a document converted from EndNote, where each entry has indents of its own.
- **American English again after Nature.** Nature and other British styles left the document in British English, so APA then had
  ‘single quotes’ around titles, and Zotero offered English (UK). To put such a document right: Zotero tab > Document Preferences,
  choose English (US), then Update Citations and Bibliography.
- **A language you choose in Zotero's Document Preferences stays.** Florilegium's next Update changed it back.
- When a reference list with one entry got a second one, the new entry could take the style of the paragraph after the list.
- **Edit Citation keeps "see" as you type it.** On a Mac it became "See".
- After a style with footnotes and then one without, in a document that had no citations yet, Zotero put its first citation in a
  footnote.

### Changed

- Word can't take a citation right behind an equation. The message now says what to do: press the Right arrow once, type a space,
  then insert the citation. You can delete the space afterwards.

## 0.6.3 - 2026-12-26

### Fixed

- **Journal abbreviations in Zotero.** A document started with Florilegium told Zotero to use its own list of abbreviations. New
  documents no longer do, so Zotero uses the ones Florilegium gives. In a document you already have: Zotero tab > Document
  Preferences, and turn off "Use MEDLINE journal abbreviations".
- The message about a single citation changed by hand says "it", not "them".

## 0.6.2 - 2026-12-26

### Fixed

- **The first reference list of a new document.** It stopped after a few words with "Word didn't take the new reference list".
  Lists that came from EndNote or Zotero were never affected. To finish a list that stopped: Update Citations and Bibliography.

### Changed

- Messages use the names on the tab (Update Citations and Bibliography, Insert Citation, Edit Citation).
- Edit Citation says that some numbered styles don't print page numbers, and a message after an edit no longer claims that
  everything was already up to date.

## 0.6.1 - 2026-12-25

Fixes from the first test of the new tab in real Word.

### Fixed

- **Edit Citation and Edit Library Reference** find a citation when the cursor is at its edge or just beside it. In Word for Mac
  they said "Click in a citation in the text first", always for a one-digit number, because there is no middle to click in.
- After Edit Citation, the window with a message could stay at "One moment…". Messages now come in the window that is already
  open, and a window works again when Word reports it closed by mistake.

### Changed

- A notice, such as a text marker that isn't in your library, comes once, and again when you click Update Citations and
  Bibliography. It no longer comes back after every citation.
- The styles in the Citation Style menu have no icons, so the menu is smaller. Only this needs the new manifests.

## 0.6.0 - 2026-12-25

The tab works like EndNote's, and the panel on the right is gone.

### Changed

- **No panel.** The buttons do their work without opening anything. A small window comes only to search for a paper, to edit a
  citation, or when there is something you need to know. Work that takes longer than a few seconds shows how far it is.
- **The Florilegium tab** in Word: Insert Citation, Insert Selected Citation(s), Go to Florilegium, Edit Citation, Edit Library
  Reference; Citation Style with ACS, APA, Nature and More Styles…; Update Citations and Bibliography, Insert Bibliography,
  Preferences and Help. PowerPoint has the same where it applies, plus Citations in the Text (numbers, or author and year)
  and Add References Slide. **It needs the new manifests:** install them again (README).

### Added

- **Insert Selected Citation(s):** cites the papers selected in Florilegium's list, without searching.
- **Go to Florilegium** and **Edit Library Reference** bring Florilegium forward, with the paper of the citation at the cursor.
  They need Florilegium 0.13.0.
- The search window works from the keyboard: type, choose with the arrow keys, Enter inserts, Escape closes.

## 0.5.1 - 2026-12-25

### Fixed

- Word: a new citation, a new reference list and a converted text marker showed their hidden code, and the number stood
  behind them instead of in them. Refresh then took them for changed by hand. To repair one made with 0.5.0 or earlier:
  delete it and cite again. Citations made in Zotero, or converted from EndNote, were never affected.
- Word: the add-in now reads a new citation back from the document before it counts as done.
- Word: the cause of "InvalidArgument" after a Refresh. Word names no style for the paragraph a reference list starts in,
  and refused that empty name.
- The search box no longer corrects what you type.

## 0.5.0 - 2026-12-25

Fixes from the first test on a real thesis in Word (116 citations, 103 references), and citations typed as text.

### Added

- **Word: citations typed as text.** A marker like `[[flor: Kim et al. 2020 #RAB12CD34E]]` becomes a real citation at the
  next Refresh. Florilegium 0.13.0 copies them (right-click a reference > Copy as text marker), so you can cite in notes,
  Google Docs or Markdown and paste the text into Word later. Add a page or words around it in the marker:
  `[[flor: see | Kim 2020 #RAB12CD34E, p. 12]]`. A marker counts only when every paper in it is in your library; other
  text in brackets or braces is never touched, and the pane says which markers it left and why.

### Fixed

- Word for Mac: an entry of the reference list that starts in italics, such as a report without an author in APA, was
  joined to the entry before it.
- Word for Mac: a reference list taken over from EndNote or Zotero got an empty line at its end each time it was rewritten.
- Word: a Refresh that had written everything could still end with "InvalidArgument". The pane now goes on if Word doesn't
  take the style of the list's paragraphs, and says so.
- Word's own errors say where they happened, under Details too.

## 0.4.0 - 2026-12-25

### Added

- **A Florilegium tab** in the ribbon of PowerPoint and Word, like the ones Zotero and EndNote have: Insert citation,
  Refresh, Add references and Style, and Edit citation in Word. A button opens the pane, and the pane says what it did.
  The tab replaces the Citations button on the Home tab. **It needs the new manifest:** install it again (README).
- **Word documents with EndNote citations:** the pane says how many there are and how to change them into Florilegium's,
  in a copy (Library > Convert a Word document… in Florilegium 0.13.0).

## 0.3.3 - 2026-12-24

Fixes from the first test of 0.3.0 in real PowerPoint.

### Fixed

- Typing into the middle of a citation no longer makes Refresh write it twice or take it out: it gets its text back, and
  the pane says so. PowerPoint for Mac reports such a citation's link in pieces, or not at all, until the file is saved.
- PowerPoint for the web: the pane shows from the start how the presentation cites (numbers, or author and year), not
  only after a Refresh.

## 0.3.0 - 2026-12-24

Formatted references, author-year citations, a Refresh that copes with what people do to a slide by hand, and a first
version for Word.

### Added

- **Word, first version (being tested, use copies).** Search your library, insert citations, add a reference list and
  change the style. Citations are stored in Zotero's own format, so coauthors can refresh the document in Zotero, and
  Florilegium refreshes theirs. Edit a citation to add a page or words around it, leave out the author or change the
  order. A citation changed by hand is never overwritten without asking. In Word for the web the pane only reads.
- **Italics, bold, subscripts and superscripts** in the References slide and in the lines at the bottom of each slide,
  as the style writes them. The References heading is now bold and larger. Refresh only touches formatting that isn't
  right, so a name you made bold in the list stays bold until the list changes.
- **Author and year in the text:** with a style such as APA, citations read "(Kim et al., 2020)", with a and b where two
  papers need them and both papers in one pair of brackets. Changing the style changes every slide. *Citations in the
  text* in the pane goes back to numbers. Presentations made before this version keep their numbers until you choose.
- **Refresh repairs what was changed by hand and says what it did, slide by slide.** A deleted marker takes its citation
  out, an edited one gets its text back, words typed over one stay with the marker after them. Copied slides, copied
  text boxes, text moved to another box and grouped boxes keep their citations. If Refresh can't tell which citation a
  marker is, it leaves it alone and says so. References that left with a deleted slide are named too.
- **The papers you ticked stay in view** while you search for more, each with a button to take it out.

### Changed

- After *Insert citation* the cursor stands behind the new marker, so typing on doesn't replace it.
- The search results use the free height of the pane, with titles cut to two lines, and no longer push the status line
  out of sight. The green and orange text is lighter in dark mode.

### Fixed

- **Your own remarks no longer travel with a presentation.** Earlier versions stored each cited reference with its notes
  (Zotero's Extra field), keywords and call number. Only PMID and PMCID lines of the notes are kept now, and one Refresh
  cleans a presentation made before. Copies you already shared keep what they had.
- "Use what's selected in Florilegium" with nothing selected says so, and clears the old search.
- A slow answer to an earlier search no longer replaces the results of a later one.
- With styles that number their list without a period, the number is no longer printed twice.

## 0.2.1 - 2026-12-22

Fixes from the first test in real PowerPoint for the web.

### Fixed

- **PowerPoint for the web: citing no longer puts another slide's text on the slide you're on.** PowerPoint for the web
  draws a change to another slide on the open one, and could save it there. Refresh now opens each slide it has to
  change, then goes back to yours. You may see slides flash by.
- **Refresh writes only what changed:** citations, links, footers and the References list that are already right are left
  alone, so most citations touch only the slide you're on.
- With several citations in one text box, links landed a few letters off when an earlier number got longer.
- A slide that changes while Refresh runs is left alone, and the pane says so.

## 0.2.0 - 2026-12-11

Citing in PowerPoint: the pane searches your Florilegium library and puts citations in your slides.

### Added

- **Search your library** from the pane (author, title, year, words from the abstract or notes; a DOI finds its
  paper), or **use what's selected in Florilegium's window**. Tick one or more references.
- **Insert citation** puts a marker such as [1] or [1, 3] where the cursor is in a slide's text. Several ticked
  references make one citation.
- **Refresh** numbers the citations in order of first use, slide by slide, and puts a short reference line at
  the bottom of each slide that cites something (for example "[1] Kim et al., Water Res. 2020, 175, 115678").
  Moving, adding or deleting slides is handled by the next Refresh. Inserting a citation refreshes by itself.
- **Add References slide** adds a slide at the end listing every reference in full, in the style you pick
  (your Florilegium styles; the first one is Florilegium's Copy as reference style).
- **Links:** each citation links to its paper's DOI (a click opens the paper for anyone), with the reference IDs
  kept in the link. You can turn this off in the pane.
- **The file carries its own references and style,** so a presentation still refreshes for someone who doesn't
  have Florilegium (a labmate opening it from OneDrive): references are formatted in the add-in by citeproc-js,
  the same engine Florilegium uses.
- If a citation marker was deleted or typed by hand, Refresh says on which slide.

### Changed

- On the Mac, the hint for a missing connection now points to Florilegium's Settings › PowerPoint for Mac ›
  Trust… instead of saying HTTPS comes in Florilegium 0.6.

## 0.1.1 - 2026-12-09

The add-in has a new web address, because its repository was renamed to Florilegium-Office.

### Changed

- The pages are now served from https://brandonbtm29.github.io/Florilegium-Office/. The old address
  (.../florilegium-office/) no longer works, so PowerPoint needs the new manifest: remove the add-in and add it
  again from `manifest/powerpoint.xml`.

## 0.1.0 - 2026-12-03

The first PowerPoint add-in: it opens and finds Florilegium.

### Added

- A **Citations** button in a Florilegium group on PowerPoint's Home tab opens the Florilegium pane.
- The pane looks for Florilegium on this computer (HTTPS on port 23121 first, then http on port 23120) and says
  whether it is connected, with the version and the number of references. If PowerPoint or the browser asks
  whether the add-in may reach apps on this computer, the pane says to choose Allow.
- Details at the bottom of the pane show the add-in and Office versions and what each address answered.

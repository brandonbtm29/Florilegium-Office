# Florilegium-Office (code)

Public repo: the Office add-ins for Florilegium (a citation manager; its own repo is private). The pages are served
by GitHub Pages from `main` at https://brandonbtm29.github.io/Florilegium-Office/, so **every push to `main` is live
for everyone who has the add-in**.

## Rules
- Public: no computer names, network addresses other than 127.0.0.1/localhost, user names, personal paths, emails,
  library data or lab data in tracked files.
- No build step: plain HTML, CSS and ES modules. Office.js from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js`.
- The add-in talks only to Florilegium on 127.0.0.1 (HTTPS 23121, then http 23120). Library data stays on the computer.
- Documents must keep working without Florilegium or the add-in: the presentation carries the cited references'
  CSL-JSON and the style. Never the person's own remarks: every item goes through `shared/private.js` before it is stored.
- Tests: `node --test 'tests/*.test.mjs'`. No Office in tests: `tests/fake-powerpoint.mjs` stands in for PowerPoint, on
  the desktop and on the web, and follows Office.js's load-and-sync rules. Node 22 doesn't take a bare folder.
- PowerPoint for the web draws a change to a slide that isn't open on the open one. Everything that changes a text box
  goes through `refresh` in `powerpoint/deck.js`, which opens the slide first; the tests fail on any other write.
- Commits are SSH-signed (configured globally). Never force-push `main` or move a pushed tag.

## Where things are
- `shared/` has no Office in it: `citations.js` (tags, markers, numbering, lines), `markers.js` (finding citations again
  after hand edits), `rich.js` (italics and bold as pieces of text), `cite.js` (citeproc), `bibliography.js` (its reference list, each text at its paper), `foot.js` (the box at the foot of a slide in a slide style),
  `fit.js` (how wide text comes out, and cutting a title to fit), `talks.js` (which slides a References slide is for), `library.js` and
  `connection.js` (Florilegium), `ribbon.js` (the tab's buttons, which run in the add-in's page: a shared runtime).
- **The work needs no panel since 0.6.0.** `word/host.html` and `powerpoint/host.html` are the add-in's page, out of sight: `host.js` there
  says what each button does. In Word it can be shown as the citations panel: `word/overview.js` (what it lists, no Office),
  `word/panel.js` (its page; `tests/fake-dom.mjs` stands in for the browser). Word decides on which side it opens. `shared/host.js`: a window only when there is something to choose, to read or to wait for.
  The Word tab has eight big buttons since 0.8.0 (icons in `assets/tab/`); a new icon gets a new file name, because Office keeps
  old ones by their address. The names of the old buttons stay in `host.js` for old manifests.
  `shared/dialog.js` opens the windows, `shared/window.*` is the page in them, built with `shared/dom.js`; an Office dialog can only send and receive
  text, so it asks the host for everything that touches the document. `taskpane.*` is the old panel, for manifests from
  before 0.6.0: remove it once nobody has one.
- `powerpoint/`: `deck.js` (the presentation), `session.js` (what the buttons do), `messages.js` (what is said afterwards), `slide-styles.js` (the styles made for
  slides: which CSL files, where the box goes, how large, and the pages of a long list).
- **A slide style** (`slide-styles.js`; the first one is what a new presentation gets) puts nothing in the text. The box at the foot (tag `FLOR_SOURCES`: `[[ID, line], …]`) *is*
  the slide's citation, so what the person does to it counts: a deleted line is a paper taken out, a changed one is written again and said, their own words stay.
  `readFoot` finds the lines again, `writeFoot` changes as little as it can. The other boxes at the foot (`FLOR_FOOTER`, styles with markers) are only written, never read.
  Nobody knows where in the text a line at the foot belongs, so there is no way back to markers while papers are cited (`changeStyle`), and `losesMarkers` asks before.
- **A list per talk**: a References slide has what is cited since the one before it (`talksOf`); with one or none the file is one talk, wherever it stands. The slides Refresh
  adds for a long list have the tag `FLOR_REFSLIDE` "2:" and the ID of the list's first slide (up to its "#"): slides of one list belong together also with something in between, and
  never join another one. They go again when it gets shorter and nothing else is on them (`planTalks`, before anything is written; `hasOnlyList` looks again right before). Numbers and
  the letters after a year start anew in each talk.
- **What a Refresh in a slide style must never lose**: a marker whose paper has no data in the file stays, with the line the slide has for it (`waiting`); lines at the foot are written
  before markers and boxes go, so a stop in between leaves a paper twice; a paper to insert whose box is being typed in is tried again on the same slide (`missed`, `on`).
- PowerPoint for the web can lose the tag of a box that is cut and pasted (office-js #3784). So the presentation keeps the lines of all boxes (tag `FLOR_LINES`), and a text box with such
  lines can be a box at the foot again. It can also be the person's own: a caption that quotes a line, a label with the words of a web page's title. `isFoot` in `planCitations` tells them
  apart: by the name the add-in gives its boxes (which a paste keeps, as far as is known), by all the words and the width of another such box, else mostly by whether the line still stands in the box it
  came from. Never a placeholder.
- With several slides selected PowerPoint for the web gives the open one last (#3618), the desktop first: `openSlideId` gives none on the web then, and Insert asks for a click.
  `setSelectedSlides` never answered in some builds of December 2026 (#7111): `select` waits 5 seconds in a `PowerPoint.run` of its own, then takes `goToByIdAsync`, from then on at once.
- What an Update has done by the time it stops is told all the same: `repairs` goes with every error of `refresh`, and a slide's own go in before its first write. A marker's text and its tags
  go in one round trip: without links nobody could tell afterwards that the new text is a marker.
- How high a list comes out is reckoned, and the person can make it lower than that (closer lines, columns, smaller letters by PowerPoint). So a list that has one slide stays on it as long as the
  box's real height says so (`dense` in `planLists`). Only there: with that measure in the page breaks a second Refresh would write again. The height of a box that PowerPoint doesn't fit
  ("Do not Autofit") says nothing of how much may go in: that goes down to what stands below it (`edgeBelow`), or to the slide's edge. But what was in such a box may have fitted it before, so its
  own height counts for a little more where the reckoning makes this text higher than the box (by less than 6.5 %: more is columns or closer lines, and nobody can tell those from a box that is
  too small. Such a list is split then, which is known). Where a list can't go on, what runs off the slide is said (`isLong`), and of the box at the foot `tooTall`.
- The tag `FLOR_TALKS` says that the lists are for their own talks already. Without it, two equal lists are from before 0.9.0, when each had all papers, and it is said once that this has changed.
- `top` and `height` of a shape go in two round trips (#6183). A box's text may be higher or lower than reckoned, so its lower edge is set after the text.
- A box that fits its text keeps its upper edge when the person types or deletes, and when an Undo stops between its text and its place. So the tag `FLOR_PLACE` has the lower edge that the
  last Refresh gave it, and the upper edges it has had with that (`parsePlace` in `shared/foot.js`). With the newest of them, or with that lower edge, nobody has moved the box, and it goes back to
  the lower edge (`hasSunk` when nothing else is to be written, and only upwards). An older upper edge says so only while the new lines have no italics (`findPlaces`): these are written last, so an
  Undo has stopped halfway. Otherwise the person has put the box there, a line's height away or back under a picture. Any other upper edge is their choice too, and the box ends where it ends then.
  Nobody knows whether PowerPoint's Undo takes tags back: both ways are tested. Only a slide's first box has a place: another may be a copy.
- A box that is only put back in its place doesn't get its looks anew (`onlyPlace`): that would take the bold the person gave a word.
- A window opens by itself only for a line with `problem: true`. So whatever a Refresh writes over in a line at the foot, or finds gone from it, is one. Not a line that was only moved (`wasMoved`),
  that stands in another box of the slide, or that Refresh had written itself before an Undo. What was told once isn't told again, but for what happens again with the same words (`isEvent` in `shared/host.js`).
- Random presentations found most of this: people's edits and all buttons in random order on the stand-in, and a model of what has to be there afterwards. `tests/slides-odd.test.mjs` has one test for each fault, `tests/slides-hand.test.mjs` those
  that came up when the hand tests were gone through.
- `word/`: `zotero.js` (Zotero's field format), `typed.js` (text markers, `[[flor: Kim 2020 #ID]]`), `richtext.js`, `cite.js` (citeproc), `plan.js` (what a Refresh writes), `noted.js` (what a citation's data says of its text), `byhand.js` (words typed into an entry of the list), `entries.js` (what of a reference list), `onepiece.js` (the list in one piece, in Word's XML, and what that says of its looks), `alone.js` (one citation by itself, for Number as you go),
  `shown.js` (in a sentence, without the year), `unformatted.js` (citations as text and back, papers only in the list), `instant.js`
  (updates while the person writes),
  `document.js` (the only file with Word API calls), `session.js` (what the buttons do). Hand test:
  `word/CHECK.md`. Tests use `tests/word-fake.mjs`; `tests/fake-office.mjs` stands in for the tab, the windows and Florilegium.
- Seen in Word for Mac 16.121, and in the stand-in since 0.5.0: text added at the end of a range goes in front of a
  paragraph mark that ends it, and replacing a range's text leaves that mark there. So no piece of text ends in a line
  break (`breaksFirst`), and the list's last breaks are counted before any are added.
- Also seen there: an Addin field made with `insertField` has no place for text (its result lands behind it, and the field
  object says it is in it), so `addField` makes a Quote field and changes its code, then reads the document again.
  `paragraph.style` is "" for the paragraph a list's field starts in.
- And: the range that `insertText(…, "End")` is called on has the new text in it from then on, though no other range that ended
  there has. So `insertPieces` works from the last piece to the first.
- And: whoever loads a collection again in the same `Word.run` can't use the objects it gave before ("GeneralException at
  Document._GetObjectByReferenceId"). Office.js still releases them at the end of the run, and if Word refuses that, all others stay in Word
  too (about 1,700 after one Update, in a simulation with Microsoft's library). So a second look at the document takes another `Word.run`
  (`inTurns`); in the stand-in Word hangs when a collection is loaded twice in one.
- **What can freeze Word for good**, so that nothing in JavaScript can stop it (the stand-in's `hang`): a search with wildcards when letters of
  what it finds were deleted with Track Changes (Word for Mac 16.121, also in Word's own Find window); asking for the tracked changes
  or the reviewed text of a range in which a field ends inside a tracked change (office-js #7085, open in December 2026). So `startsIn` searches
  for plain text, `reviewed` never asks with a field of any kind in the range (a cross-reference, a link), and a citation deleted with Track
  Changes counts until that is accepted. And a crash: the "Original" text of a range, in a document with a form field (#6085).
- **Number as you go** (`instant` is "off" in the document): Cite and Edit Citation write one citation and nothing else. Its numbers are read from what the
  document shows (`word/alone.js`), and nothing about the order is stored: an Undo, a deleted citation or Zotero would make such a note wrong. "off" together
  with `before` means that all citations are text just now, and only then Cite puts in text markers (`isText` and `waits` in `session.js`). One citation into
  text sets no `before`. Letters of a year go the same way as numbers: "2020b" stays, a new paper gets the next free letter.
  Whose letter is whose isn't guessed from the text: `cite.js` prints the citation once more with a mark in the place of each letter (it changes citeproc's `Suffixator`), and
  `alone.js` makes a pattern of that. Choosing another setting
  runs an Update at once: nothing would say later that the numbers are out of order.
- The fields this call has just put in don't count when `insertPieces` looks whether the cursor is inside a citation: in a style with italics in its
  citations (Science, Harvard) the second piece was refused because of the first.
- `document.save("Prompt")` only for a document that has no file yet, and plain `save()` only for one that has: Microsoft says that "Prompt" has no effect
  for the others, and Word names a new document itself without it. `Office.context.document.url` is the address from when the page started, so
  a new document that has got a name is known by `getFilePropertiesAsync` (`isNamed`). Not saved is always said in a window, but not for a new
  document that Word has just asked the name of: Word for Mac answers while its own window is still open, with a GeneralException, and ours stood in front of it. So what an
  update has to say comes before Word asks. And `saved` is loaded in the same round trip as the saving: a letter typed later makes it false.
- A click that comes while another job runs and must not be left out (`always` in `shared/host.js`) runs right after it, whatever became of the first
  job, and one window tells what both have to say. A second one of its kind while it runs (a double click) is left out. Before Word opens a window
  of its own, `handOver` closes ours, whichever it is. If the person has closed the window a job came from, what went wrong is said in another one.
- What the person chooses about a citation changed by hand counts for one update (`answers` in `word/host.js`): the same words later are asked about again.
- Raised and lowered are one thing in Word: `font.subscript = false` on raised text makes it plain. So `writeRuns` never sets the one when the other is on.
- No lookbehind in a regular expression (`(?<=`, `(?<!`): Word for Mac uses the Mac's Safari, which has it since 16.4 only. `tests/version.test.mjs` checks.
- Word has no event for saving or closing that an add-in on a person's computer could use (looked up on 2026-12-31: `onDocumentOpened` alone, and only for add-ins
  an administrator installs). So an update when saving is a button of its own, Update and Save, and saving comes last in it.
- A text marker never goes silently: it becomes a citation, stays as text, or Update says that it took it out (`twins` in
  `word/document.js`). When in doubt, both stay.
- In a style with numbers a citation's code has a "#" for each number and no `plainCitation` (`noted.js`), so another number is one write and not two, and
  the long one stays away. `cite.js` tells the numbers of papers from other digits: citeproc prints them in code points of their own (`open`). An old number must
  never stand in the code: Zotero would ask, or leave a wrong number alone. So whatever reads the text a code notes asks `isAsNoted` or
  `notedRuns`, never `plainCitation` itself. A number typed over by hand can't be seen this way, and Update puts it right.
- Every write is an Undo step of its own; Office.js can't join them. An Undo can stop anywhere, so each state on the way has to be
  known: a field that is still a Quote (`unfinished`), a marker beside its citation (`twin`), a citation that says "[?]".
- Nothing the person has typed or cited is ever deleted, also not in what an Undo left: the cursor may be in there. So `clearUnfinished` takes
  the letters "[?]" out one by one, makes text of whatever else is in the field, and leaves it alone with another field in it, or when "[?]" stands there
  twice. A field like that can hold several paragraphs, so it is looked for in the whole body or note. While You Write doesn't touch it.
- Undo steps can leave text and code of a citation that don't fit: `createOurs` in `word/plan.js` knows what Florilegium wrote for each
  citation, so that isn't taken for a change by hand. A marker that Undo has brought back (`back`) waits for Update.
- Word writes an open panel into the file when it saves (`visibility="1"` in `word/webextensions/taskpanes.xml`), and says "This add-in is no longer available" when that file is
  opened before the add-in was started, or without it. Closed, it writes "0", and nothing is said (Word for Mac 16.121, 2026-12-31). An add-in hears of no save, so the panel tells the person.
- The add-in never starts with a document (`setStartupBehavior`): Word writes the add-in's name and version into the file then, and says "This
  add-in is no longer available" to whoever has another version or none (seen on 2026-12-30). `startOnlyByClick` takes it back.
- A reference list is written entry by entry where it can be (`entries.js`, `writeChanges`): each entry takes about ten writes, and the
  whole list of a long document took over 40 seconds on a Mac (2026-12-30). Only a new style gets
  all of it, or a list that isn't as this session wrote it when the person clicks Update, and then each entry is written in its place: the
  person may save at any moment, and a list written from nothing is half a list for a while. That (`writeList`) is only for a new
  list, for a list of one entry, and when writing each entry in its place failed; after that has failed twice in a row nothing else is tried
  (`createWritten`). Details in Settings say which way it was. The order of the steps matters (`changesOf`): what a stop leaves must have
  another text than the list should, or no Update repairs it.
- From about 40 writes on, and with 40 entries or more whatever changes (`LONG` in `entries.js`: 3 or 4 changed entries of 149 took Word for Windows 14 seconds
  one by one, 1.3 in one piece, 2026-12-31), the list is written in one piece (`onepiece.js`, `inOnePiece` in `document.js`): Word's own XML of it, with the new texts in, goes
  back in with one `insertOoxml`. `onepiece.js` refuses whatever it doesn't know, so nothing of the person's gets lost there. Until Word
  has done it right once in this session (`isTrusted`) the list's look is compared too, and a fault goes back with one `document.undo(1)`. So it needs
  WordApiDesktop 1.4, and While You Write uses it only when it is trusted: an Undo there would take the person's letters. Seen on both
  computers (2026-12-31).
- What a paragraph looks like (`style`, `leftIndent`, `spaceAfter`…) takes Word for Windows about 10 ms for each property of each paragraph, or more: 10 seconds and more
  for a list of 150 (worked out from the times of 2026-12-31: a list in one piece took 1.5 s when trusted, 20 s with such a look before and after). All of the list's XML takes 0.13 s. So `stylesOf` and
  `looksOf` read the XML, and only the first and the last entry are asked (`setListLayout`), and one that should look as before (`lookOf`, `alike` in `onePiece`). The
  stand-in counts such questions (`log.asked`).
- With a new style the entries lose their own indents and spacing in the XML (`restyle` in `onePiece`): only their paragraph style has them then.
- The first Update of a session doesn't know how the list was written: `compare` (`entries.js`) gets that from the XML, so only entries in other formats are written, and
  `evenStyle` asks about each entry only when it would change something: `usualStyle` decides for both, from the XML's styles (`stylesOf`) and those of the first and last entry. With Update that is
  looked at also when nothing else is to be written (`evenLists`). The XML has the English name of a style, and Word's `style` the one in Word's own language: `stylesNow` asks the second entry to
  know which is which, and `listStyles` asks for the names of the list's own styles. And `getRange("Start").style` may be the character style of a letter there (Strong): that says nothing of the paragraph (`endStyles`).
- A new entry in the XML looks like most of the others (`usual` in `onePiece`), never like the first one, which may have a page break in front of it.
- An offer of Number as you go (`isSlow` in `session.js`, `offerFor` in `host.js`) comes after the second slow update that nobody asked for with Update, and never while the person writes: a
  window takes the keyboard. No key chooses in it, for the same reason. It counts as asked only once it is shown (`onOffered`). `staysSlow` in the document: don't ask.
- `getOoxml` of a list gives its last paragraph without its mark, and Word for Mac then gives no style for it (2026-12-31). In a list of one
  paragraph that is the only one, and all entries of a list inserted again looked like body text. So `onePiece` takes no look from there (`first`), and
  `evenStyle` looks at such a list once more.
- Tracked changes in the list go through `onePiece` (`settled`, `tracked`): entries that keep their text keep them, letter by letter, and `trackedIn` is compared afterwards. One in an entry's
  number, or in what is said of a whole paragraph, is refused. While the person writes, a list with tracked changes doesn't go in one piece: nobody could take it back if Word did it wrong.
- The person may type into the list while it is written. So its text is looked at right before each write (`Moved` in `document.js`), and what they typed stays or Update says that it took it
  out. Was something typed right before a write that replaces all of the list, `giveBack` puts the words at the end of their entry: no Undo, because that takes their last letters first. Where Word
  itself did the list wrong, `takeBack` undoes one step, and does it again in the very next round trip if that took the person's letters and not the list. Then the update stops and says so.
- What was typed into a list is told by comparing its lines with the entries (`typedInto` in `byhand.js`, the rules are above it). In a list that this session has written, it knows every
  line (`wrote` in `session.js`: the text of each entry and its paper; `inLists`: the papers of the last list), and whatever is new was typed: a word in an entry, though the reference may
  know it too, or a line of the person's own, however much it looks like an entry. The best pairs of line and entry come first. In a list that this session hasn't written yet, an entry counts
  as typed into only if it is nearly the style's (its words, or its numbers): a paper by the same people looks much the same.
- A number in front of an entry isn't compared (`nameOf`): it is the list's own. Only in a style without numbers it was typed by the person (`isCounted`), unless this session has written that entry with
  one, or most lines of a list from before have one. With the entry of a paper that is cited no more such a number goes without a word.
- A line that fits no entry is the person's own (`entry: null`): Cite leaves it where it is, Update takes it out and says so. The same for an entry with words typed into it whose paper is
  cited no more. In a list that this session hasn't written yet such a line may also be just the entry of a paper that is cited no more, and nobody can tell: a reference pasted by hand looks
  the same. So nothing goes without a word. Cite leaves it and says so once (`stays`, `theirs`), Update names it. Only a line whose number fits the row it stands in is surely an entry. Asking
  Florilegium's library was tried and given up: one citeproc run for each paper found (up to a second in APA), a search that doesn't always find the paper, and pasted references that went silently.
- An update that stops says what it had taken out by then, text markers too (`err.also`, `alsoGone` in `session.js`): the list may be written already, and the next Update finds nothing to name.
  It reads the document again for that, and only if the list was begun (`isListBegun`): before that the person took the words out themselves.
  `wrote` is filled before anything is written, with the old style's entries too: an update that stops halfway leaves them in the list, and the settings name the new style by then.
- citeproc names each reference of a list, but leaves out the text of one for which the style prints nothing. So never pair `entry_ids` with the texts by hand: `bibliographyOf`
  (`shared/bibliography.js`) does, for PowerPoint and Word. Some styles leave a kind of paper out on purpose (APA: letters, interviews). So Word only speaks of a reference that has
  neither title nor people (`isBare`), also where the style prints just its number (`saysNothing`).
- Papers of one author and year stand in the order of their letters (`inLetterOrder` in `cite.js`), also in the citation's data, or Zotero would print them the other way round. No style asks
  for it: they sort by author and date only. `orders` says where each paper of a citation goes, and whatever prints or stores one uses `inOrder` (`shown.js`). Not with "Keep this order", with
  *without the author*, and not where the text stays as the person has it (`keepsOrder`).
- Word gives no style ("") for the paragraph in which a list's field starts, nor for the one in which it ends, but it takes one for them. `getRange("Start").style` tells which
  they have (`startOf`), and so does "End"; "Whole" and "Content" don't (measured in Word for Windows and for Mac, 2026-12-31). A paragraph counts as an entry only if nothing else is in it (`lineOf`).
- The last entry of a list keeps what its paragraph has of its own, because Word gives and takes the list without that paragraph mark. So `stylesNow` asks Word about it, and
  `setListLayout` gives it what the paragraph style says of the space above and the right indent.
- Words typed into an entry (`byhand.js`): only what the person asked for with Update writes over them, and says so (`typedOver`). Everything else passes
  `byHand: "keep"` to `planRefresh`. A word counts as typed only if the style has it neither now nor in what the entry said before, or a corrected title would never get into the list.
- To check these rules, random documents did more than any test written by hand (thousands of them on 2026-12-31: words typed, lines added, citations moved, Undo, a new session, then Cite or
  Update, and a model of what has to be there). What is left on purpose: after opening a document, an entry in the middle of a numbered list whose paper is cited no more goes with Cite, also with
  words typed into it, and an entry changed in several places stays as a line beside the new one until Update.
- Text that replaces the end of a field may land behind it. So the last entry gets its new text in front of the old one, which goes then.
- Word for Mac can't close a window that was open when the add-in's page was shown for the first time (`showAsTaskpane`, the citations panel): `close()` does nothing then, and
  what the window says isn't heard (seen on 2026-12-31; at any other time windows close, also while their page loads). So `togglePanel` closes all windows first (`host.clear`) and lets
  none open until the panel is there (`behind`), which can take seven seconds. A click in that time is done right after it, the last one if there are several. A "closed" message that comes while a page loads may be about the window before: that one is in doubt (`lost`).
- When a window of the add-in closes while the citations panel is open, Word for Mac gives the keyboard to the panel. `onClosed` in
  `shared/dialog.js` and `backToText` in `document.js` give it back to the text. Whoever moves the cursor after a window has closed may do it
  while the person types: a range read a round trip ago is behind by then, and the letters land in the wrong order. So Edit Citation moves it
  when its window opens (`leaveCitation`).
- Word for the web makes an Undo step of every `expandTo` (office-js #5715), so what only looks doesn't use it there.
- An item of a menu needs an `<Icon>` of its own in the manifest: Word for Mac draws a dark blue one otherwise, which can't be read in dark mode.
- WebKit rings the timers of a page out of sight late, and later the longer it is hidden: probably why While You Write took 5 to 30
  seconds in its first hand test (Details in Preferences say how late they ring). What has to come in time uses
  `shared/clock.js`.
- Zotero remembers a document while it runs, by the session ID in its settings, and a citation by its ID. So a change that
  Zotero must notice needs a new ID: the rules are at the top of `word/zotero.js`.

## Check in real PowerPoint before a release (web, Mac, Windows)
The stand-in can't show these; do them on the web first, with several slides, and look at every slide afterwards.
1. Links read back: `textRange.hyperlinks` with the part after `#`, and where they start, also after a Greek letter.
2. Italics, bold and subscripts land on the right letters in a footer and a References list of several lines.
3. A second Refresh changes nothing (no flashing slides, nothing to undo).
4. Changing the style between numbers and author-year with the citations on slides that aren't open.
5. Delete, edit and type over markers; duplicate a slide; copy a text box; paste a sentence into another box; group a box.
6. After Insert, typing goes behind the marker, and the new words aren't part of its link.
7. A presentation from 0.2.1: Refresh keeps its numbers and formats its lines.
8. *Paper titles at the foot*: the box fits its text and stands above the slide's lower edge, with one line and with three; the gaps in the References list look like gaps.
   Delete a line with its line break, and write words of your own behind another: Update keeps the look of the rest.
9. A list of 40 papers goes on to a second slide right behind it, also with a second talk after it, and back when papers go. Slides stay in order on the web.
10. On the web: cut a box at the foot and paste it on another slide; insert with several slides selected (it asks for a click). Anywhere: a slide with the date or a footer (the box
   stands above it), 4:3 slides, and Undo after an insert.
11. In the short style, a web page with only an address (or a DOI) between two papers on one slide: its line is the address, and both papers have their own.

## Versions and releases
- Version kept equal in: `shared/version.js`, `<Version>` in both manifests (X.Y.Z.0) and
  CHANGELOG.md (dated entry, written for Brandon).
- Bump the `?v=` query strings in the HTML files and in every import on each release (`tests/version.test.mjs` checks), so Office doesn't keep old files from its cache.
- Tag `vX.Y.Z` on `main` and push the tag.

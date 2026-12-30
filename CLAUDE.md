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
  after hand edits), `rich.js` (italics and bold as pieces of text), `cite.js` (citeproc), `library.js` and
  `connection.js` (Florilegium), `ribbon.js` (the tab's buttons, which run in the add-in's page: a shared runtime).
- **The work needs no panel since 0.6.0.** `word/host.html` and `powerpoint/host.html` are the add-in's page, out of sight: `host.js` there
  says what each button does. In Word it can be shown as the citations panel: `word/overview.js` (what it lists, no Office),
  `word/panel.js` (its page; `tests/fake-dom.mjs` stands in for the browser). Word decides on which side it opens. `shared/host.js`: a window only when there is something to choose, to read or to wait for.
  The Word tab has eight big buttons since 0.8.0 (icons in `assets/tab/`); a new icon gets a new file name, because Office keeps
  old ones by their address. The names of the old buttons stay in `host.js` for old manifests.
  `shared/dialog.js` opens the windows, `shared/window.*` is the page in them, built with `shared/dom.js`; an Office dialog can only send and receive
  text, so it asks the host for everything that touches the document. `taskpane.*` is the old panel, for manifests from
  before 0.6.0: remove it once nobody has one.
- `powerpoint/`: `deck.js` (the presentation), `session.js` (what the buttons do), `messages.js` (what is said afterwards).
- `word/`: `zotero.js` (Zotero's field format), `typed.js` (text markers, `[[flor: Kim 2020 #ID]]`), `richtext.js`, `cite.js` (citeproc), `plan.js` (what a Refresh writes), `entries.js` (what of a reference list),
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
  Document._GetObjectByReferenceId"). The stand-in does the same. So use what the last `collect` gave.
- A text marker never goes silently: it becomes a citation, stays as text, or Update says that it took it out (`twins` in
  `word/document.js`). When in doubt, both stay.
- Every write is an Undo step of its own; Office.js can't join them. An Undo can stop anywhere, so each state on the way has to be
  known: a field that is still a Quote (`unfinished`), a marker beside its citation (`twin`), a citation that says "[?]".
- Undo steps can leave text and code of a citation that don't fit: `createOurs` in `word/plan.js` knows what Florilegium wrote for each
  citation, so that isn't taken for a change by hand. A marker that Undo has brought back (`back`) waits for Update.
- The add-in never starts with a document (`setStartupBehavior`): Word writes the add-in's name and version into the file then, and says "This
  add-in is no longer available" to whoever has another version or none (seen on 2026-12-30). `startOnlyByClick` takes it back.
- A reference list is written entry by entry where it can be (`entries.js`, `writeChanges`): each entry takes about ten writes, and the
  whole list of a long document took over 40 seconds on a Mac (2026-12-30). Only a new style gets
  all of it, or a list that isn't as this session wrote it when the person clicks Update. If Word does something else with the few changes, the
  whole list is written, and after the second time in a row always (`createWritten`).
- Text that replaces the end of a field may land behind it. So the last entry gets its new text in front of the old one, which goes then.
- When a window of the add-in closes while the citations panel is open, Word for Mac gives the keyboard to the panel. `onClosed` in
  `shared/dialog.js` and `backToText` in `document.js` give it back to the text.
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

## Versions and releases
- Version kept equal in: `shared/version.js`, `<Version>` in both manifests (X.Y.Z.0) and
  CHANGELOG.md (dated entry, written for Brandon).
- Bump the `?v=` query strings in the HTML files and in every import on each release (`tests/version.test.mjs` checks), so Office doesn't keep old files from its cache.
- Tag `vX.Y.Z` on `main` and push the tag.

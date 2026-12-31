# Checking the Word add-in by hand

Since 0.6.0 there is no pane: "the pane" below is the Florilegium tab and its small windows. *Refresh* is Update, *Add reference
list* is More > Insert Reference List. The buttons have their names of 0.8.0 here. A window opens only when there is something to choose
or to read: after an insert or an Update without problems there is none. How many citations there are stands in the Citations Panel.

The tests (`node --test 'tests/*.test.mjs'`) run the add-in against a stand-in for Word. They can't show what real Word and
real Zotero do. This list does. **Use new documents or copies, never the only copy of something you need.**

Write down for each step: the computer (Mac, Windows, web), the Word version (More > Settings > Details), and what
you saw. If a step fails, stop there, press Undo, and note the message in the pane.

## Install

Take `manifest/word.xml` from this repository (the pages it points to must be online).

- **Mac:** copy it into `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` (make the `wef` folder if it isn't
  there) and restart Word. Then Home > Add-ins > **Developer Add-ins** > Florilegium. That puts the **Florilegium** tab in
  the ribbon. The tab is gone after Word quits: start it from Add-ins again each time.
- **Windows:** put it in a shared folder, add that folder under File > Options > Trust Center > Trust Center Settings >
  Trusted Add-in Catalogs (tick *Show in Menu*), restart Word, then Home > Add-ins > Advanced > Shared Folder.
- **Web:** Home > Add-ins > More add-ins > My add-ins > Upload My Add-in.

On the Mac, Word reaches Florilegium only at `https://127.0.0.1:23121` (plain http is blocked), so Florilegium's certificate
must be trusted once: Florilegium > Settings > PowerPoint for Mac > Trust…

## A. Citing (Mac, then Windows)

New document. Type three paragraphs of a few sentences, an empty line, and a last line "Appendix" in the style Heading 1.

| Step | Do | Look for |
|---|---|---|
| A1 | Open the Citations Panel, and Style > More Styles | "No citations in this document yet." The window lists your styles |
| A2 | Pick a numbered style (ACS or IEEE). Click in the middle of the second paragraph. Search, tick one paper, Insert citation | The number is where the cursor was, in the format of the style. The panel lists it |
| A3 | Without clicking, type a word | The word is **behind** the citation, not in it: click Refresh, and no "Changed by hand" appears. It isn't raised either |
| A4 | Alt+F9 (Mac: Option+Fn+F9), look, and press it again | The code reads `{ ADDIN ZOTERO_ITEM CSL_CITATION {"citationID": …} }` |
| A5 | Click in the first paragraph and insert two other papers as one citation | It becomes 1,2 (or `[1], [2]`); the first one becomes 3 by itself |
| A6 | Click in the empty line > Add reference list | Three entries, numbers in order, titles or journals in italics, volumes bold where the style wants it, hanging indent. "Appendix" is still a heading of its own |
| A7 | Insert one more paper near the top | All numbers and the list follow; "Appendix" is still apart |
| A8 | Update, twice | No window, nothing flashes, and Undo offers nothing new |
| A9 | Style: Nature or ACS (raised numbers), then APA | Raised numbers appear, then normal text `(Kim, 2020)` with nothing left raised; the list changes too |
| A10 | Click in a citation > Edit citation. Page 12, text before "see", Save | `(see Kim, 2020, p. 12)`. On the Mac, "see" stays lowercase while you type it, also at the space after it, and holding "u" still lets you pick "ü" |
| A11 | Edit the citation with two papers: Down, Save. Again: Remove one, Save | The order you chose, then one paper less, also in the list |
| A12 | Type a word **inside** a citation, Refresh | "Changed by hand" shows both texts, and the document keeps yours. Show selects it. Keep mine, Refresh: still yours, not asked again |
| A13 | Do that to another one > Use the style's | The text of the style is back |
| A14 | Copy a sentence with a citation and paste it at the end, Refresh | Both citations are right. Edit one: the other doesn't change |
| A15 | Delete a citation in the text, Refresh | The numbers close up; its paper leaves the list if nothing else cites it |
| A16 | Insert > Footnote, click in the footnote, insert a citation | It is numbered by where the footnote's number stands; the panel lists it in its place, as one in a footnote |
| A17 | A citation in a table cell and one in a figure caption, Refresh | Numbered in the order of the page. If the document has a list of figures, note whether citations in captions count there first (they do in Zotero) |
| A18 | Review > Track Changes on, insert a citation, Refresh | Track Changes is still on afterwards; no old and new numbers side by side |
| A19 | Click in a header, insert | Refused with a reason; nothing changed |
| A20 | Press Undo until the last insert is gone, then Refresh | The document is whole. Note how many Undos one insert takes |
| A21 | Quit Florilegium. Save, close and reopen the document, delete a citation, Update. Then Cite | Update works all the same. Cite says that Florilegium isn't running and how to start it |
| A22 | Your longest real document with citations, **as a copy**: Refresh | Note the time and the number of citations. Check the list and ten citations against the original |
| A23 | Every button of the Florilegium tab, one after the other, with no window open | Only Citations Panel opens a panel. Cite, Edit Citation, More Styles and Settings open a small window; the others just do it. The cursor is behind the citation after an insert |
| A24 | A document with EndNote citations: Library > Convert a Word document… in Florilegium, open the copy, Refresh | The same numbers as before; the list in the style you chose; the text around them unchanged |
| A25 | Type `[[flor: x #ID]]` with the ID of a paper of yours (Florilegium: Copy as text marker), and one with a made-up ID. Refresh | The first becomes a citation with the right number. The second stays, and the pane says why. `{ }`, `[1]` and `[[note]]` elsewhere stay |
| A25b | Type two such markers. Track Changes on; delete two letters of the name in the first one, and the whole second one. Update. Then accept the changes and Update | Word answers at once. Both stay as they are, and the message says that the first has tracked changes in it. After accepting, the first becomes a citation. If Word shows deletions in balloons (Review > Markup Options > Balloons), the first becomes a citation at once |
| A26 | A document with a long reference list: change the style to APA, Nature, ACS and back | No red text in the pane; as many entries as references each time, each on its own line; no empty lines added at the end |
| A27 | Open Paper in a citation with one paper, in one with two, in normal text and in a header | Florilegium comes to the front with the paper selected; for two papers a window asks which; in normal text and in a header your library comes to the front |
| A28 | A document with a reference list: style APA, then ACS or Nature, then APA again. Then set the list's line spacing yourself (Modify Style > Bibliography) and cite one more paper | Line spacing and indents change with each style, the same as Zotero sets them (Document Preferences: another style, OK, then this one again, OK). Your own spacing stays until the next choice of a style, also after Zotero > Add/Edit Citation. With ten papers or more, note whether the entries of 1 to 9 start as far in as that of 10: a tab stop that Zotero set for another numbered style stays (Zotero > Document Preferences sets a new one) |
| A29 | The same in a copy of a document converted from EndNote, whose list has the style "EndNote Bibliography" | Every entry has the new indents, **the first and the last one too**, and the paragraph after the list hasn't changed |
| A30 | A cited article without an author. Style APA, then Nature, then APA again | The title is in “double quotes” again, and Zotero > Document Preferences says English (US) |
| A31 | The cursor right behind an equation in a line of text, Cite. Then press the Right arrow once, type a space and insert it again. Delete the space, Update | The message says these steps, and nothing changed. The second time the citation is there, the equation is as it was, and the citation stays whole without the space |

## B. With Zotero (Mac and Windows)

Needs Zotero running and its tab in Word (Zotero > Settings > Cite > Word Processors). Nothing here changes your Zotero library.

| Step | Do | Look for |
|---|---|---|
| B1 | Open the document from A (no answers pending). Zotero tab > Refresh | **No dialog at all**: no "you have modified this citation", no Document Preferences. Citations look the same |
| B2 | Zotero tab > Document Preferences | The style you picked in Florilegium. Choose another one, OK: citations and list change |
| B3 | Back in the Florilegium pane: Refresh | Style > More Styles shows Zotero's choice; at most a few entries are rewritten, no questions |
| B4 | Zotero tab > Add/Edit Citation: add a paper from your Zotero library between two others. Then Refresh in the pane | It is numbered with the rest; the panel lists one more |
| B5 | Cite, from the pane, a paper you also cited with Zotero in B4 | One number for both, one entry in the list. Zotero > Refresh: still one |
| B6 | Zotero > Add/Edit Citation on a citation made by Florilegium | Zotero opens it with its papers, page and prefix |
| B7 | Zotero > Add/Edit Bibliography: leave a paper out, edit an entry by hand. Refresh in the pane | The list keeps both changes |
| B8 | A document started in Zotero (a copy): open the pane, Refresh, then Zotero > Refresh | Florilegium takes over the style; no questions on either side; the text behind the list hasn't joined it |
| B9 | Send the document to someone else (or another computer) who doesn't have these papers. Their Zotero > Refresh | Works from the data in the document; no "item not found" |
| B10 | Document Preferences > store citations as bookmarks. Open the pane, Refresh | The pane explains that it can't change these; nothing is changed |
| B11 | Word File > Info (Mac: File > Properties > Custom) | `ZOTERO_PREF_1`, `_2`, …; no private notes of yours in the field codes (search for a word from one) |
| B12 | Zotero > Refresh. Choose another style on the Florilegium tab, and **without a Refresh** Zotero > Add/Edit Citation: add a paper. The same again after going back to the first style | No "experienced an error updating your document", no `{Citation}` left in the text; the new citation is in the style you chose |
| B13 | Zotero > Refresh. Edit Citation (Florilegium) on a citation with two papers: Remove one, Save. Then, without a Refresh, Zotero > Add/Edit Citation somewhere else | The paper you removed doesn't come back, in the text or in the list |
| B14 | Zotero > Refresh. In Florilegium, correct the title of a cited paper that isn't in your Zotero library, Update, then Zotero > Refresh | The list keeps the corrected title. (A paper that is in your Zotero library gets the title it has there) |

## C. Word for the web

The add-in refuses to write there. That is on purpose: setting the text of such a field can freeze the document
([office-js #4891](https://github.com/OfficeDev/office-js/issues/4891)).

| Step | Do | Look for |
|---|---|---|
| C1 | Open the document from A in Word for the web; every button of the tab. Open the Citations Panel, type a word and press Ctrl+Z once | A window explains why it can't write there; nothing changes. The panel lists the citations, but no text markers. The one Ctrl+Z takes the word back |
| C2 | Type a sentence beside a citation, close, open it in desktop Word, Update there | The citations are whole; at most new numbers, no questions |
| C3 | Zotero > Refresh there | No dialog |

## D. New in 0.7.0 (Mac, then Windows)

Take the new `manifest/word.xml` first (see Install) and restart Word: **More** has *Turn All Citations into Text*,
and **Settings** says when citations are updated. Use the document from A, with a list, in APA. On a Mac all but D12 ran on 2026-12-30.
After that much changed in how text markers, Undo and While you write work, so do D8, D9, D13 to D15 and D17 to D28 again there. On 2026-12-30 they ran there again and on Windows; after that the search for text
markers, the writing of the list and the cursor after Edit Citation changed, so do D8, D9, D13, D14, D23 to D24, E11 to E11c and part G once more, and part H for the first time. D28b and D28c are new.

| Step | Do | Look for |
|---|---|---|
| D1 | More on the Florilegium tab, and More > Settings | The items of the menu, and "When citations are updated in this document" with three choices |
| D2 | Cite, Show as: In a sentence, one paper. Then two papers at once | "Kim et al. (2020)", then "Kim et al. (2020) and Brown (2019)", each year behind its own name. The name is normal text, the cursor is behind the last citation. Note how many Undos take it back |
| D3 | The same in Nature or ACS | "Kim et al." with the number behind it; the name isn't raised |
| D4 | Show as: Without the year, Without the author. Then style ACS, then APA | "(Kim et al.)" and "(2020)"; numbers; the same as before. Zotero > Refresh asks nothing and leaves both |
| D5 | Show as: Only in the reference list. Then Zotero > Refresh, then Update | The paper is in the list; Zotero takes it out if it isn't in your Zotero library; Update puts it back |
| D6 | Click in the list > Edit Citation > Take out | A window names the papers that are only there; the paper goes from the list |
| D7 | First insert one citation with five papers, and give two of them pages. Then More > Turn All Citations into Text | Every citation is `[[flor: …]]`, not raised, not gray when clicked, also in footnotes, tables and captions. Alt+F9 (Mac: Option+Fn+F9) shows no code for them. The list is still there |
| D8 | Move a paragraph, delete one marker, then Update | Citations again, in the new order, pages and words before them included. The list follows |
| D9 | D7 again with Track Changes on | Track Changes is on afterwards, and Word shows no changes for the citations |
| D10 | Click in one citation > More > Turn This Citation into Text. Then Undo until it is back, and Update | Only that one is text. After Undo the citation is whole and Update is content |
| D11 | D7 in your longest document, **as a copy** | Note the number of citations and the time, there and back. Compare ten citations with the original |
| D12 | D7, save, open the file in Google Docs, change some words, download it as .docx, open that in Word, Update | Citations again. Note whether the list is a list still or plain text now |
| D13 | More > Settings: While you write. Type `[[flor: x #ID]]` with the ID of a paper of yours and stop. Go on typing when it changes | Two to four seconds later it is a citation; the cursor is behind it and what you type goes there. Note the time, and what the details in Settings say behind "Updating while you write" and "The last update" |
| D14 | Then Undo, one at a time, and wait ten seconds after each. Then the same again, but stop with the marker and its citation side by side and click Update | Nothing changes by itself between two Undos. The marker is back after about four (more with a reference list) and stays text. Update in between leaves one citation and no marker, and says so in a window |
| D15 | Delete a citation; cut a paragraph with one and paste it further up | The numbers follow by themselves each time |
| D16 | Type normally for some minutes in a long document with it on | Typing doesn't stutter; nothing flashes |
| D17 | While you write is on. Save, close and open the document, and type a marker **before any click on the tab**. Then click any button of the tab and type another one | Word opens the document without any message. The first marker stays text at first. When you type the second one, both become citations by themselves |
| D18 | More > Turn All Citations into Text, then More > Settings. Cite twice, also In a sentence. Then Update, and Settings again | A fourth choice, "As text until you click Update", is there and is the selected one. Cite puts in text markers right away, in the place of the cursor. Update makes citations of all of them, and the setting is the one from before |
| D19 | The cursor right behind an equation: Cite, In a sentence; and while the citations are text (D18) a normal one | Both are refused with the steps of A31 and leave nothing behind, no name and no text marker in the equation. After the Right arrow and a space the marker goes in, and Update makes a citation of it |
| D20 | While you write is on. A line that starts with a citation; at the end of the line above it type a text marker of the same paper. The same with Update instead of While you write, and with a space, a tab or a line break (Shift+Enter) between the two | Each time the marker becomes a citation: two citations of one paper, and nothing disappears |
| D21 | Cite a paper with Cite. Type a text marker of the same paper right in front of it, with nothing in between, then Update | Both stay. A window says that the same citation stands right behind it, and to delete one of the two |
| D22 | A document that an older version saved with While you write on. Open it, Update, save, close, open it again. Then a new document with While you write on, saved: open it on a computer without the add-in | The old one may say "This add-in is no longer available" the first time, not after Update. The new one opens without any message everywhere. If a message stays: rename a copy to .zip and note what is in `word/webextensions` |
| D23 | **Save all other documents first: Word froze here before.** Type four text markers, each in a paragraph of its own, with Track Changes off. Turn it on and delete a few letters: of the name in the first, of the ID in the second, one of the two last brackets in the third, the word "flor" in the fourth. Update; open the Citations Panel; Cite in the same paragraph; While you write on, and type a word. Then accept the changes, Update. All of it with deletions shown in the line, and once more in balloons | Word answers each time. **In the line:** all four stay text, and a window says that they have tracked changes. After accepting, the first becomes a citation; the second is named as not in your library, or without an ID; the third as one whose ]] is missing. The fourth is ordinary text by then, and isn't named. **In balloons:** all that happens at once, without accepting. Note it if Word does something else there |
| D23a | **Save all other documents first.** With Track Changes on, in one paragraph: a text marker without its last bracket, and a cross-reference behind it (References > Cross-reference). Click in the cross-reference and press F9. In another paragraph, a text marker with a link between its brackets: `[[flor: x #ID, https://example.org]]`, with a space behind the address so that Word makes it a link. Update; Citations Panel; While you write on, and type a word | Word answers each time. Both markers stay text, and the window says why: the ]] is missing, and a link is in it. The cross-reference and the link are still there |
| D23b | A text marker with one bracket missing at its end, and one with a square bracket in its words. Update | Both stay text, and a window names them and says why |
| D24 | While you write and Track Changes on. Type a text marker and stop. Then delete a citation | The marker becomes a citation. Track Changes is on afterwards, and Word marks no changes at the citation it made. The deleted citation keeps its number and its entry in the list until the deletion is accepted; then the numbers follow |
| D25 | Style Nature, While you write on, two citations further down. Type a text marker above them. When it is a citation, Undo **once**, wait ten seconds, then type another text marker somewhere else | Nothing by itself after the Undo. After the second marker all numbers are right, and Update asks nothing |
| D26 | Type a text marker, put a footnote inside it, Update | It stays text, the footnote is still there, and a window says why |
| D27 | While you write on. Type a text marker; when it is a citation, Undo until both stand side by side. Edit Citation, page 12, Save, then Update | One citation with the page. The marker is gone, and a window says so |
| D28 | Insert a citation, then Undo until it says "[?]" (if it ever does), then Update | "[?]" is gone, and a window says so. With Alt+F9 (Mac: Option+Fn+F9) no field is left there |
| D28b | The same up to "[?]", but **don't click** then: type a few words, look with Alt+F9 (Mac: Option+Fn+F9) whether they are inside the field, and Update. Then once more after a click between the brackets, and once more with Track Changes on | The words stay, as normal text, and only "[?]" goes (after a click between the brackets, these stay around your words). Afterwards Alt+F9 shows no field there. Note where the cursor is after the last Undo: in it or behind it |
| D28c | The same up to "[?]", but cite again instead of typing, without a click and after a click between the brackets. Both with At each click and with Number as you go. Then Update | The new citation is there in the place of "[?]", and stays after Update. Go on typing: the words go behind it |
| D29 | A long copy in a style with numbers. Update, then Cite in front of all others, twice. Note both times what Settings says under Details behind "Last update". Then type over a number (only the digits), and in another citation type a word behind the number. Update | All numbers are right, and still raised if the style raises them. The second time is no longer than the first. The number you typed over is put right without a question; the word is asked about |

## E. The citations panel (Mac, then Windows)

A long document with headings, as a copy.

| | Do | Expected |
|---|---|---|
| E1 | Citations Panel on the tab, twice | It opens beside the text and closes again. Note on which side, and whether you can drag it to the other side |
| E2 | Open it in the long document | Every citation in the order of the text, under its heading, footnotes included. Compare the number with Update's. Note what the details in Settings say behind "Citations panel" |
| E3 | Click citations far apart, one in a footnote, one in a table | Word goes there and selects it. The panel stays open |
| E4 | Click in a citation in the text | The panel marks it and scrolls to it |
| E5 | Edit, Open paper; By paper: the numbers of a paper cited several times, Cite again | The window for that citation; Florilegium with that paper; each number goes to its place; the citation lands where the cursor was |
| E6 | Insert a citation, delete one, move a paragraph, change the style | The panel follows a few seconds later, and stays where it was scrolled to |
| E7 | Type normally for some minutes with the panel open | Typing doesn't stutter |
| E8 | Search for an author with an accent, without typing the accent; two words | The right ones are left |
| E9 | Change the text of a citation by hand | "1 needs a look". A click shows only that one |
| E9b | **Most important on the Mac.** Start Word, open a long document (130 citations or more), and click Citations Panel first of all. Start again: click Cite, and while its window is open Citations Panel. Start again: Cite, and Citations Panel at once, before that window is there. Then Cite and insert a paper | No "Working…" window opens, though the panel can take several seconds the first time. The Cite window goes when you click Citations Panel. No window stays that can't be closed or whose buttons do nothing, and Cite works as usual afterwards |
| E9c | The same document in a freshly started Word: click Update first of all. Then click Cite, Settings and Update quickly one after the other, a few times | "Working…" goes when the work is done. No blank window stays |
| E9d | Start Word and open the long document. Click Citations Panel, and while it is still opening click Cite. Start again: Citations Panel, then twice more on it while it opens | The Cite window comes right after the panel. After the clicks on its own button the panel is open, and no window |
| E10 | Close the panel with its own X, then type; then Citations Panel again | It opens with everything up to date |
| E10b | Read the line at the foot of the panel and click *Got it*. Close the panel and open it again. Then save with the panel closed, close Word and open the document | The line stays away. Word says nothing about a missing add-in |
| E11 | With the panel open, and the cursor in the text: Cite, choose a paper, Insert. Then type a word **without a click**. The same after Edit Citation, More Styles, Settings and Help, and after closing each window with its X | The word lands in the text, behind the citation or where the cursor was. If it doesn't: More > Settings > Details, the line "The panel had the keyboard when it opened or the last window closed" |
| E11b | With the panel open and with it closed: click **in** a number, Edit Citation, add a page, Save, and type a word **as soon as the window is gone**. The same with Cancel and with the X. Once more, but click somewhere else in the text while the window is open. Then open the panel with its button and type a word without a click | The word stands behind the citation each time, never in it, with its letters in order; after a click somewhere else, it stands there. After the panel opens, the word lands in the text |
| E11c | In a numbered style with raised numbers, type a word over a number. Update, *Use the style's* | The number is back and raised |
| E12 | Scroll the panel in the long document, to the middle and to the end, in both views | The headings stay at the top and nothing shows through them |
| E13 | Click a citation far down in the panel. Edit it there and Save, twice in a row, without waiting | The list stays where it was, and the window opens for that citation both times |
| E14 | Click in the panel's search field and type while an update runs (While you write) | What you type stays in the field |

## F. The new tab, new in 0.8.0 (Mac, then Windows)

Take the new `manifest/word.xml` first (see Install) and restart Word.

| | Do | Expected |
|---|---|---|
| F1 | The Florilegium tab, with the window at its usual size, then narrow | Eight big buttons in three groups: Cite, This Document, Florilegium. All with their icon, a golden dot behind it, sharp and not cut off, in light and in dark. Note which fold away first when it is narrow |
| F2 | Point at each button and each item of Style and More | A title and one or two sentences that fit what it does |
| F3 | Open Style and More, in light and in dark. Then every item of More, one after the other | Each item has an icon of its own that can be read well. Each does what it says; Settings and Help open; nothing else changes |
| F4 | Before you replace the manifest, if you can: a button of the old tab, such as Go to Florilegium and Instant Formatting | They still work with the new version |

## G. Speed (Mac, then Windows)

Your longest document, **as a copy**, with a reference list and a numbered style.

| | Do | Expected |
|---|---|---|
| G1 | Update once. Then While you write on, a text marker in the middle, and stop typing | Note when it is a citation, when all numbers are right, and when the list is; and the line "The last update" in More > Settings > Details |
| G2 | Compare the list with the one before | One entry more, the others have the next number. Italics, bold, tabs, indents and line spacing are the same in every entry, the new one too. No empty line, and the text behind the list is as it was |
| G3 | The same with a marker behind the last citation, with one in front of the first, and with a citation deleted | The entry comes at the end or at the beginning, or goes; all as in G2 |
| G4 | Undo, one at a time, until the marker is back. Then Update | Fewer steps than there are entries in the list. The document is right after Update |
| G5 | The same in APA with a paper that comes first in the alphabet, and one that comes last | As in G2 |
| G6 | A text marker in front of the first citation, Update, and save (Ctrl+S, Mac: Cmd+S) while the window says "Writing the reference list". Open the saved file | Every entry is in the list, also if some still have the old number |
| G7 | In a freshly started Word: Update with a new marker in front of the first citation, and note "The last update". Go on for half an hour or 20 such updates and do it again | The second time takes about as long as the first. If not, note both and the memory Word uses |
| G7b | In a freshly started Word: Update, without any change. Then change a letter of one entry by hand, make the number of another one bold and give a third one the paragraph style Normal, save, close and start Word, cite one more paper and Update | Quick both times. "The last update" says "in one piece" for the second one ("only what changes" in a list of fewer than 40), and all three are right. **Note how long the list took**: a few changes in a list of 149 took 14 seconds on Windows before |
| G8 | Choose another style and watch the list. Then the first one again. Note "The last update" both times, with the times for the list and "its layout" | Every entry has the look of the new style: italics, bold, tabs, indents. No empty line, and none twice or missing once the update is done. The list is never empty meanwhile |
| G9 | Delete two sentences whose papers stand side by side in the list, and Update. Type a word right behind the last entry of the list, and Update with one more paper. Move a sentence with a citation from the end of the document to its beginning, and Update | Quick each time; note what "The last update" in Details says. No empty line; the word behind the list is still there |
| G10 | **Most important on the Mac.** A list of 40 entries or more, in a style with numbers. Note how it looks: tabs, indents, line spacing, font, italics. Update, then Cite a new paper in front of all others (setting At each click) | Settings, Details, "The last update" says "in one piece" for the list. If it says "after …", note the words behind it exactly. All numbers are right, and the list looks as before in every entry, the first and the last one too. No empty line behind it, and the text behind it is as it was |
| G11 | Right after G10: look where the cursor and the page are. Then Undo once | The cursor is behind the new citation, and the page didn't jump. One Undo brings the whole old list back, not a part of it. Update puts all right again |
| G12 | Make a word in one entry bold by hand and highlight another entry. Cite another paper in front of all others | Both entries have the next number and are still bold and highlighted. Details says "in one piece" |
| G13 | **Most important.** Track Changes on: type a word into an entry of the list, and highlight that entry. Cite in front of all others. Then Update. The same without Track Changes | After Cite the word and the highlight are still there, the word is still marked as a change of yours, and the entry has the next number. Details says "in one piece" in both cases, and Cite takes about as long as in G10. Update writes only that entry as the style has it, quickly, and a window says which word it took out, and where. Undo brings the word back |
| G13a | **Most important.** Track Changes on: type a word into one entry of the list, delete one in another, and turn it off. Choose another style, then the first one again | A window says which words it took out. The list is quick both times (note the time), and no entry is there twice or missing |
| G13b | Put a comment on an entry, and Cite in front of all others. Then Update. Then close Word, open the document and Update again | The comment is still there after Cite. Note whether it is after each Update |
| G13c | A list that EndNote made or that has indents of its own on its entries (converted, as a copy). Give the last entry a right indent and a space above, too. Choose another style, then the first one | Every entry has the indents and spacing of the style, the first and the last one too. The text in front of the list and behind it keeps its own |
| G13d | Give an entry in the middle the paragraph style Normal, and Update without anything else. The same with the first entry, and with the last one. Then with the last entry: cite one more paper behind all others, look at the list, and then Update. Then with the first, the second and the last entry, and another citation style | It has the style and the indent of the others again; the new last entry has them right after Cite. The heading in front of the list and the paragraph behind it keep theirs. Note how long an Update takes that has nothing to do |
| G13e | Two papers by the same people in the same year, only one of them cited. Edit that citation: take the paper out and put the other one in | The list has the new paper's entry and not the old one's. No window speaks of words you typed |
| G13f | In the long document, Update; while the window says "Writing the reference list", click in the list and type a word into an entry. A few times, at another moment each time. Once more from a style with numbers to one without them (ACS, then APA), and the same in a freshly started Word | The word is in the list afterwards, or a window says that Update took it out. If it says that the document has changed, it also names the words that are gone already, and Update again puts everything right and names the words you typed, not the beginning of the entry and no number. No other word is gone, and Undo doesn't bring a half list |
| G13h | The same, but type **over** a word: double-click a word in an entry and type another. Then type a longer sentence without a stop while the update runs | As in G13f, for every letter. Words may stand at the end of their entry instead of in it |
| G13i | Press Enter behind an entry in the middle and type a paper of your own there. Cite in front of all others. Then Update | After Cite your line is still behind the same entry, without a number. Update takes it out, and a window says so |
| G13k | The same line of your own once more. Delete the last citation of the document, save, close Word, and open the document. Cite in front of all others, twice. Then Update | Your line and the entry of the deleted citation are still there after both. The first Cite's window names both, the second one opens none. Update takes both out, and a window names them |
| G13j | Update. Then change the volume or a page of a cited paper in Florilegium, close Word, open the document and click Update | The entry has the new number, and no window speaks of words somebody typed |
| G13g | In APA: cite two papers of one author and year in one citation, the later one (b) first. Then with *Keep this order* in Edit Citation. In a document with Zotero, Zotero > Refresh | (Kim, 2020a, 2020b). With your own order it is (Kim, 2020b, 2020a). Zotero changes nothing |
| G14 | In a list of 40 entries or more, choose another style, then the first one again. Then delete the list and insert it anew, right after the text and once in a line with an indent. Then Undo Insert Reference List, and insert it once more. Then a text marker behind all other citations, and Update | "In one piece" each time, or note what it says. Every entry has the look of the style, the first one, those in the middle and the last one: italics, bold, tabs, indents. In Word's Styles pane each says Bibliography |
| G15 | While you write on, in the same long document: right after G10, and then once more in a freshly started Word. A text marker in front of all others, and go on typing. Note "The last update": from 5 seconds on it has a time for each 20 citations. Once more without typing | After G10 the list is written in one piece, in a fresh Word entry by entry. No letter gets lost or lands elsewhere, and the cursor stays where you type |

## H. Number as you go, new in 0.8.0 (Mac, then Windows)

Your longest document, **as a copy**, with a reference list, in Nature or ACS. Update once, then More > Settings: Number as you go. Open the
citations panel.

| | Do | Expected |
|---|---|---|
| H1 | In the middle of the text: Cite with a paper that isn't cited yet. Then with one that is | The new paper gets the highest number and one more, the other one its own number. No other citation and nothing in the list changes. Note the time from Insert to the citation, and compare it with the setting At each click |
| H2 | Look at the citations panel. Click *Update* there | It said how many citations and that the reference list wait for Update. All count whose number changes, so in the middle of a long document there are many. After the update the numbers follow the text, the list has the new paper, the line is gone, and no window asks anything |
| H3 | Cite ten times in a row, then type a word. Then Undo until all ten are gone, then Update | The tenth takes as long as the first. Note how many Undos one citation takes. After Update the document is as it was |
| H4 | Edit Citation: a page; then another one: take a paper out and add one | Only that citation changes. Papers that stay keep their numbers |
| H5 | Without an Update: delete the citation with the highest number and one in the middle, move a sentence, then Cite a new paper | No number stands for two papers. A new one gets a number above all others |
| H6 | Cite: In a sentence, Without the author, Only in the reference list. Click in the list > Edit Citation > Take out | The first two as in D2 to D4, with the next number. For the last two a window says that the list follows with the next Update |
| H6b | In a long document with the setting At each click, once the updates take more than five seconds: Cite twice in front of all others. The first time type a few spaces and Enter when the window appears, then choose Not now, close and open the document, do it again and choose Number as you go. In another document: Don't ask again | After the second slow one the window asks "Citing takes long in this document". No key chooses for you. With Not now it doesn't ask again until Word has been closed, with Don't ask again never in this document. With Number as you go, Settings shows it chosen. If no Cite takes that long, this can't be checked: note that |
| H7 | APA: Cite two papers of one author and one year that aren't cited yet, one after the other | The second one gets a letter of its own, such as (Kim, 2004b). The first one stays (Kim, 2004) until Update, which gives both their letters in the order of the list |
| H7b | After that Update: Edit Citation in (Kim, 2004b), add a page. Then one with both papers, and with a third one of that author and year | (Kim, 2004b, p. 5): the letter stays. Both together: (Kim, 2004a, 2004b). The third one is 2004c, and nothing else changes |
| H7c | Delete the citation of 2004a, then Cite a new paper of the same author and year | It gets no letter that another paper has, in the text or in the list |
| H8 | Without an Update: Zotero > Refresh. Then Update (only where Zotero is) | Zotero asks nothing and puts everything in order. Update asks nothing either |
| H9 | Cite, then More > Update and Save | The numbers and the list are right first, then the document is saved: Word doesn't ask when you close it |
| H9b | The same in a new document that has no name yet. Wait ten seconds in Word's own window before you give it a name. In another new document, click Cancel there | Word asks for a name, and no window of Florilegium stands in its way. After Cancel nothing more happens. Note it if Word saves without asking, and what Settings says under Details behind "Update and Save, last time", once while Word's window was closed with Cancel and once after a name |
| H9b2 | A new document with a text marker of a paper that you don't have, `[[flor: Nobody 2020 #RNBODY2222]]`: More > Update and Save, close the window, and the same again | The first time a window names the marker and says that the document has no name yet. The second time Word asks for the name |
| H9b3 | More > Update and Save clicked twice, quickly, in a new document and in one with a file | Word asks once, and no window says that the document isn't saved |
| H9b4 | In a long document with a file: Update and Save, and type on in the text while it works | It is saved. If a window says that it isn't, or that something has changed since, note what the file has |
| H9c | **Most important.** Go on in the document that got its name in H9b: cite again, and Update and Save again. Look at the time of the file, then close the document. Then the same in a new document that you name yourself with Word's own Save, after the first click on the Florilegium tab | Word doesn't ask whether to save when you close it, and the file has the second citation. If a window says that the document isn't saved yet although it is, note it |
| H9d | A new document with the citations panel open, and with the Settings window open too: Update and Save | The Settings window goes before Word asks. What you type goes into Word's field for the name, not into the text |
| H10 | Type a letter behind a number, inside the citation, then More > Update and Save, and choose *Use the style's* in the window. The same in a style with raised numbers | The number is right, and raised where the others are, and the document is saved after that too: Word doesn't ask when you close it |
| H10b | In the long document: Update, and More > Update and Save while the first one still works | The second one comes after the first, and the document is saved |
| H10c | The cursor inside a citation: Cite Selected, and at once More > Update and Save | One window says both: that the cursor is inside a citation, and that the document is saved |
| H11 | Cite in front of others, so that numbers are out of order. Then More > Settings: At each click | Everything is put in order right away, the Settings window stays open, and the panel's line about waiting citations goes. The next Cite updates everything, as before |
| H12 | Number as you go with a style that has italics in its citations, such as Science or Harvard Cite Them Right: Cite, Edit Citation, Cite again right behind it | Each works, and the italics are there. No window says that the cursor is in a citation |
| H13 | Number as you go: More > Turn This Citation into Text. Then Cite somewhere else. Then Update | Only that citation is text. Cite still puts in a number, not a text marker. After Update all are citations again |

## If something goes wrong

- "Word didn't take the change of a citation": the add-in stopped after the first one. Undo, then note the two texts in
  the message.
- A citation or the list appears twice, or text lands beside a citation: Undo, and note the step.
- A question about every citation in Zotero (B1): Word gives the text back differently from what was written. Note one
  citation's text exactly, spaces too.

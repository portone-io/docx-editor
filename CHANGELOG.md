# @portone/docx-editor

## 0.6.10

### Patch Changes

- [#277](https://github.com/portone-io/docx-editor/pull/277) [`4b657f1`](https://github.com/portone-io/docx-editor/commit/4b657f1199163de15641d30d5eee37377b0695c9) Thanks [@Deea222](https://github.com/Deea222)! - Text that holds a bookmark can now be typed over, deleted, cut, pasted over and dragged like any other text.
  Selecting a bookmarked heading or clause and typing or pressing Delete used to do nothing at all, and so did Backspace at the start of one, because the selection took in an end of the bookmark that is not shown.
  As in Word, a bookmark is deleted with the text it is around, stays on what is left when only part of that text goes, and moves with the text when it is cut and pasted or dragged.
  A bookmark around a content control stays on it when the control is filled in or emptied.
  Links and cross-references to a deleted bookmark lead nowhere, and undo brings the bookmark back.
  A copied table with a bookmark that starts or ends between its rows or cells can now be pasted, which adds the table without the bookmark; pasting it used to do nothing.
  A block the editor keeps as a placeholder can no longer be deleted while it holds only one end of a bookmark or similar range, which left a document that could not be exported.
  Text typed right after a commented passage takes the formatting of that passage instead of the comment's reference mark.

- [#283](https://github.com/portone-io/docx-editor/pull/283) [`0392586`](https://github.com/portone-io/docx-editor/commit/03925861bda16cc821bd7d6e565cf6ee413f9af5) Thanks [@Deea222](https://github.com/Deea222)! - Pressing the redo key with nothing left to redo no longer undoes the last edit when Caps Lock is on.
  On Windows and Linux, `Ctrl+Shift+Z` did that in the document and in its footnotes and endnotes; the key now does nothing there.

- [#284](https://github.com/portone-io/docx-editor/pull/284) [`49d16d5`](https://github.com/portone-io/docx-editor/commit/49d16d596a6da8071caf8270e8b2a7e295b2f1e9) Thanks [@Deea222](https://github.com/Deea222)! - Composing over a content control's text, erasing the word before it is finished, and typing again now writes into the control.
  The new text used to land beside the control, which stayed empty.

- [#273](https://github.com/portone-io/docx-editor/pull/273) [`1426dd3`](https://github.com/portone-io/docx-editor/commit/1426dd320ec4a2b92b5d3efaa06e271d7729d825) Thanks [@Deea222](https://github.com/Deea222)! - Deleting a column also removes a row that is left with no cell of its own because cells merged from above cover the rest of it, and the row above takes its height.
  Such a row used to be given a stray empty cell, and the saved table opened again as a placeholder that could not be edited.
  
  Deleting the column is unavailable where such a row carries a bookmark or a similar marker or is locked against deletion, and where the row above it, or another row a cell reaches down into it from, has locked contents.
  
  After a column is deleted the caret stands in the cell beside it, in the same row where that row is left.
  Deleting the last column from the bottom row used to move the caret out of the table.

- [#281](https://github.com/portone-io/docx-editor/pull/281) [`08c7e56`](https://github.com/portone-io/docx-editor/commit/08c7e561469f79d08cc988cec7393523143d8a65) Thanks [@Deea222](https://github.com/Deea222)! - Typing, deleting, or pressing Enter right beside a content control that shows a hint such as "Click here to enter text" no longer turns the hint into real contents in the exported file, and a temporary control is no longer removed by an edit beside it.
  Adding a column beside a table cell wrapped in such a control, or shading the cell, leaves the control as it was too.

- [#279](https://github.com/portone-io/docx-editor/pull/279) [`7a556be`](https://github.com/portone-io/docx-editor/commit/7a556be70ddb552347066fb084b80be02c374dea) Thanks [@Deea222](https://github.com/Deea222)! - Pressing Enter at the end of a line goes on in the formatting of the text before it, such as its font, size, bold, and color, or a format switched on just before the key.
  The new line used to start in the plain look of its paragraph style, so each paragraph of a formatted contract had to be formatted again.
  The formatting is kept in the file for that line, so it is still there after saving or after moving the caret away and back.
  
  The look of a link, of a placeholder, and of a note's number is not carried over, and splitting a line in the middle works as before.

- [#279](https://github.com/portone-io/docx-editor/pull/279) [`7a556be`](https://github.com/portone-io/docx-editor/commit/7a556be70ddb552347066fb084b80be02c374dea) Thanks [@Deea222](https://github.com/Deea222)! - A format switched on or off in an empty line stays with the line.
  Bold switched off below a bold heading used to be on again after the caret left the line and came back.
  The format is written into the document, so undo takes it back and the file keeps it, as in Word.
  Formatting a selection reaches the empty lines in it too, and works on empty lines alone; both were left as they were.
  
  The toolbar shows the formatting of the paragraph style in an empty line and on text typed there, so bold is shown as on in a bold heading.

- [#278](https://github.com/portone-io/docx-editor/pull/278) [`397126b`](https://github.com/portone-io/docx-editor/commit/397126b26ba46f4803c2b826da183b7c18e41090) Thanks [@Deea222](https://github.com/Deea222)! - Hangul composed right after the start or end of a bookmark or a commented passage in the middle of a line no longer writes its first syllable twice in Chrome.

- [#272](https://github.com/portone-io/docx-editor/pull/272) [`fa6a958`](https://github.com/portone-io/docx-editor/commit/fa6a958702e2fd30f80686a4e199401438adf58c) Thanks [@Deea222](https://github.com/Deea222)! - Merging every cell of two or more whole rows leaves one row holding the merged cell, at least as tall as the heights set on those rows added up.
  It stays a header row only where every row merged into it was one.
  It used to add stray empty cells to the table, and the saved table opened again as a placeholder that could not be edited.
  The same happened when the columns beside the merged cells were already covered by a cell merged from above, and is fixed there too.
  
  The merge is unavailable where a row it would remove carries a bookmark or a similar marker, or is locked against deletion, and where a cell reaching down beside the merged ones starts in a row whose contents are locked.

- [#276](https://github.com/portone-io/docx-editor/pull/276) [`4edba77`](https://github.com/portone-io/docx-editor/commit/4edba77ea2ac21aac6ea543cc9f699273c32577e) Thanks [@Deea222](https://github.com/Deea222)! - Editing a table no longer strips the cells a file holds under a vertical merge.
  
  A docx writes a cell on every row a vertical merge covers, and only the first one shows on the page.
  Any edit in the table, even adding a comment, used to replace the others with empty copies of the first, so their borders, shading, width, paragraph settings, and text were gone from the exported file with nothing said.
  They now go back out as they came.
  Formatting the merged cell formats them too, splitting it removes them, and a copied table starts over with empty ones.
  
  A table with one end of a bookmark in such a cell used to fail to export after any edit in it, and now exports.
  A table with a bookmark right after such a cell now opens for editing instead of standing as a placeholder.
  
  `onlyCommentsChangedBy` and `compareDocx` now see a change to one of those cells, so a returned file that altered one is no longer reported as changed in its comments alone.
  
  Heads-up if you verify returned files on a server: upgrade the page that shows the editor first, have open tabs reloaded, and then upgrade the server.
  A server upgraded first answers `body-changed` for every file an earlier editor returns with a comment in a table that has a vertical merge, however honest the file is.

- [#284](https://github.com/portone-io/docx-editor/pull/284) [`49d16d5`](https://github.com/portone-io/docx-editor/commit/49d16d596a6da8071caf8270e8b2a7e295b2f1e9) Thanks [@Deea222](https://github.com/Deea222)! - Composing over the text of a content control that stands inside another, such as writing Hangul over its placeholder, now keeps both controls around the word.
  The outer one was lost from the saved file where it was marked as showing a placeholder too.
  Pasting into the inner one after deleting what it held lost the outer one in the same way.
  Typing into the inner one after deleting what it held was refused where it stands at the end of a group control; the text goes into both now.

- [#274](https://github.com/portone-io/docx-editor/pull/274) [`6ec6735`](https://github.com/portone-io/docx-editor/commit/6ec673520fa159fe7107ddacd3926f1efb98ba00) Thanks [@Deea222](https://github.com/Deea222)! - Each cell of a new table row takes the paragraph formatting of the cell it is made from, such as its alignment, paragraph style and list number, whether the row is added by Tab, from the table menu, or by `addRowAfter` or `addRowBefore`.
  It used to take the height, shading and borders alone, so a price typed below a right-aligned column stood at the left.
  A body row that has only a header row to take it from still starts with plain paragraphs.
  
  A page break before the paragraph, a frame around it and tracked changes on it are not copied.

- [#282](https://github.com/portone-io/docx-editor/pull/282) [`9c2485c`](https://github.com/portone-io/docx-editor/commit/9c2485c0874813700646666a4897184532a74541) Thanks [@Deea222](https://github.com/Deea222)! - In the document body, one undo now takes back a word composed over everything a content control holds, such as Hangul written over its placeholder text, and brings back what the word replaced.
  The first undo used to leave the control empty, and only a second one brought the text back.

- [#270](https://github.com/portone-io/docx-editor/pull/270) [`eb5b5bd`](https://github.com/portone-io/docx-editor/commit/eb5b5bd63503b6350fcb60c3389df8a1162c9137) Thanks [@Deea222](https://github.com/Deea222)! - Leave a file whose paragraph ids already repeat as it arrived.
  
  Such a file came back changed when it was opened and exported with no edit made, and `onlyCommentsChangedBy` refused it as `body-changed` when a reviewer had only commented.
  Files like this are common: the same `w14:paraId` stands on more than one paragraph.
  Controls around table cells or rows written exactly alike had the same effect.
  Now such a file exports byte for byte when nothing was edited, and a comment on it verifies.
  
  Heads-up: the editor that writes the file is what has to be upgraded, not only the server that verifies it, and a file an older version already saved stays refused.

- [#274](https://github.com/portone-io/docx-editor/pull/274) [`6ec6735`](https://github.com/portone-io/docx-editor/commit/6ec673520fa159fe7107ddacd3926f1efb98ba00) Thanks [@Deea222](https://github.com/Deea222)! - A row added right below a table's header rows takes its height and the look of its cells from the body row under it, rather than from the header.
  Where the table has no body row, it still takes them from the header row.

- [#271](https://github.com/portone-io/docx-editor/pull/271) [`0092803`](https://github.com/portone-io/docx-editor/commit/0092803691ecc7ff121ab72b3cef27f717ee1dc7) Thanks [@Deea222](https://github.com/Deea222)! - A row added below a table's header rows is a body row rather than one more header row, whether it is added from the table menu, by `addRowAfter` or `addRowBefore`, or by Tab.
  A table grown from its header row alone used to consist of header rows only, and was drawn running past the end of the page instead of breaking across pages.

- [#271](https://github.com/portone-io/docx-editor/pull/271) [`0092803`](https://github.com/portone-io/docx-editor/commit/0092803691ecc7ff121ab72b3cef27f717ee1dc7) Thanks [@Deea222](https://github.com/Deea222)! - Pressing Tab in the last cell of a table adds a row below and moves the caret into its first cell, in the document and in a footnote or an endnote.
  It used to move the focus out of the editor, so what was typed next was lost, and in a list paragraph it changed the list level instead.
  Undo takes the row away and puts the caret back; text typed right after the Tab can go in the same step.
  
  Where a lock keeps the table from taking a row, or the last cell from being typed in, Tab changes nothing and the caret stays.
  A row the lock refuses is reported through `onEditRefused`.
  With a link selected in the last cell, Tab adds the row instead of moving to the link's card, as it already moved on from every other cell.
  Shift+Tab in the first cell still leaves the editor.

- [#279](https://github.com/portone-io/docx-editor/pull/279) [`7a556be`](https://github.com/portone-io/docx-editor/commit/7a556be70ddb552347066fb084b80be02c374dea) Thanks [@Deea222](https://github.com/Deea222)! - Text typed into a cell of a new table row or column looks like the first text of the cell it was made from, such as its font, size, bold, and color.
  It used to come out in the plain look of the paragraph style, so each added row of a price table had to be formatted by hand.
  
  A body row that has only a header row to take it from still starts plain.
  The look of a link or of a placeholder is not taken over.

- [#280](https://github.com/portone-io/docx-editor/pull/280) [`50f5f12`](https://github.com/portone-io/docx-editor/commit/50f5f12599b48d2bd1d8cf99664518f72cb64822) Thanks [@Deea222](https://github.com/Deea222)! - Text typed, composed, or pasted as plain text over a content control's placeholder takes the formatting the control sets for its contents, as in Word.
  Where the control sets none, it takes the look of the text around the control.
  It used to keep the placeholder's gray.
  The same holds for text typed right after deleting the whole placeholder.
  Bold or another format put on a whole placeholder is kept by the text that replaces it.

- [#274](https://github.com/portone-io/docx-editor/pull/274) [`6ec6735`](https://github.com/portone-io/docx-editor/commit/6ec673520fa159fe7107ddacd3926f1efb98ba00) Thanks [@Deea222](https://github.com/Deea222)! - A row or a cell made from another one, by adding a row or a column or by splitting a cell, no longer copies the tracked changes recorded on it.
  A row added beside one marked as inserted or deleted used to go into the file marked the same way, under the same author.
  The cell that stays after a merge or a split keeps its own.

- [#279](https://github.com/portone-io/docx-editor/pull/279) [`7a556be`](https://github.com/portone-io/docx-editor/commit/7a556be70ddb552347066fb084b80be02c374dea) Thanks [@Deea222](https://github.com/Deea222)! - Text typed, composed, or pasted as plain text into an empty paragraph takes the formatting Word keeps for that line, such as its font, size, and color, and the toolbar shows it while the caret is there.
  It used to come out in the plain look of the paragraph style, so filling an empty cell of a form gave text unlike the text around it.
  
  Plain text pasted right after a format is switched on with nothing selected takes that format too.
  
  Text typed behind a note's number, a comment, a link, a placeholder, or an image takes the look of the text before it; it used to come out in the look of what it was typed behind.

- [#285](https://github.com/portone-io/docx-editor/pull/285) [`3a7c201`](https://github.com/portone-io/docx-editor/commit/3a7c2017277e332e8439f11b55c6517d575e108e) Thanks [@Deea222](https://github.com/Deea222)! - Undo in a footnote or an endnote takes back what was typed without a pause in one step, as it does in the body.
  Every letter, and every change of a composed syllable, was a step of its own.
  Undo and redo also put the caret back where the edit in the note was.

- [#257](https://github.com/portone-io/docx-editor/pull/257) [`7673c62`](https://github.com/portone-io/docx-editor/commit/7673c62f342910b834b7747e0132662269c7333a) Thanks [@dependabot](https://github.com/apps/dependabot)! - With prosemirror-view 1.43 or later, pressing the left half of a highlighted blank (a run with no text) put the caret in front of it, so what was typed carried on the text before the blank instead of filling it; the press puts the caret after the blank again.

## 0.6.9

### Patch Changes

- [#240](https://github.com/portone-io/docx-editor/pull/240) [`f452989`](https://github.com/portone-io/docx-editor/commit/f452989ef7871fe0885273104dc570a6f15a9856) Thanks [@Deea222](https://github.com/Deea222)! - The type declarations now resolve in projects that use TypeScript's `node16` or `nodenext` module resolution.
  Their relative imports left the file extension off, which those settings do not accept, so such a project got `any` for almost every export, or errors inside the package with `skipLibCheck` off.
  Heads-up: code in such a project that was going unchecked is now typechecked against the package and may report type errors it had all along.

## 0.6.8

### Patch Changes

- [#219](https://github.com/portone-io/docx-editor/pull/219) [`7271f4b`](https://github.com/portone-io/docx-editor/commit/7271f4b5ce80b0acbad84f28ae04b24d2807e57d) Thanks [@Deea222](https://github.com/Deea222)! - With prosemirror-view 1.42.6, typing with an IME at the start of a footnote or endnote (in front of its number) or over a bookmark broke, and a page break opened an empty line in front of itself; both behave as before again.

## 0.6.7

### Patch Changes

- [#209](https://github.com/portone-io/docx-editor/pull/209) [`55cf73e`](https://github.com/portone-io/docx-editor/commit/55cf73e3f66b3b461b2a42b5a29634e2265b3515) Thanks [@Deea222](https://github.com/Deea222)! - Show and fill a highlighted run that holds no text, the blank a form leaves to be filled in.
  
  A run with formatting and no characters, such as a yellow-highlighted empty table cell, used to be kept as invisible XML: nothing showed where the blank was, and text typed there came out unformatted.
  Where the run's own properties paint a highlight or a shading, the editor now draws it as a short box, whose width the `--docx-editor-empty-run-width` property sets.
  Any other empty run still takes no room, including one whose highlight or shading comes only from a style.
  
  Clicking the box and typing, composing, or pasting fills it: the text takes the run's formatting, whatever formatting pasted text carried, and the box goes in the same undo step.
  Bookmarks and other markers that draw nothing beside the box do not stop it filling, and a blank of other formatting beside it stays.
  In a content control holding only such a run, the text goes into the control and what is typed next stays in it.
  A blank inside a hyperlink, or in a control whose lock keeps its contents from being edited, is not filled; the text goes beside it in the formatting of the text around it.
  
  A blank nobody filled goes back out in the file byte for byte as it came, even when the paragraph around it was edited.
  
  Typed text now takes the formatting of the nearest text in its paragraph, the text before the caret or else the text after it, passing over what draws nothing, as Word does.
  Text typed beside a bookmark, a comment's range marker, or a formatted run with no text used to take that element's formatting, which usually meant none.
  In a paragraph with no text, typed text takes the properties of a formatted run with no text in it, including properties nothing draws, such as `w:rtl w:val="0"` that Google Docs writes, and the run's revision ids; such text is no longer drawn with the paragraph style's character formatting alone.

## 0.6.6

### Patch Changes

- [#199](https://github.com/portone-io/docx-editor/pull/199) [`e315ab9`](https://github.com/portone-io/docx-editor/commit/e315ab93fff2b33f865ee0fbd0bbb16da97282e0) Thanks [@Deea222](https://github.com/Deea222)! - The comments panel shows when each comment and reply was written in the reader's time zone and browser language, rather than in UTC.
  `DocumentComment.date` and `DocumentCommentReply.date` are now that instant as an ISO 8601 string: the UTC time Word 2019 and later record for a comment where the file has one, and otherwise the comment's clock time read on the reader's clock, which is what Word shows.
  A comment added with `NewComment.date` reads the same instant back, and the saved file records it the way Word does, so Word shows it in each reader's time zone as well.
  A comment written by an earlier version of the editor recorded only a UTC time, so its UTC clock digits are now shown as the reader's local time, as Word shows them: it appears shifted by the reader's UTC offset.
  `onlyCommentsChangedBy` accepts the parts Word records a comment's time in, `commentsIds.xml` and `commentsExtensible.xml`, as the editor writes them, and refuses a returned file that removes an entry of a comment still in it from any comment part.
  Put the server running `onlyCommentsChangedBy` on this release or later before, or together with, the editor, as [the verifier's version rule](https://docx-editor.portone.io/docs/core/verifying-a-commenters-file#how-files-are-compared) asks: an earlier verifier refuses every file in which this editor wrote a new comment.

- [#192](https://github.com/portone-io/docx-editor/pull/192) [`de9da98`](https://github.com/portone-io/docx-editor/commit/de9da989b23871ecaa32074813c66c9d7704dd28) Thanks [@Deea222](https://github.com/Deea222)! - `compareDocx` on the core entry lists the paragraphs, tables, comments and package parts that differ between two files.
  `onlyCommentsChangedBy` now also refuses a file that declares a comment content type for anything but a comment part it holds, including by extension, or relates a comment part it does not hold.

## 0.6.5

### Patch Changes

- [#182](https://github.com/portone-io/docx-editor/pull/182) [`13e5f9f`](https://github.com/portone-io/docx-editor/commit/13e5f9f42d27c047144f3fb22c00b2ac26dae168) Thanks [@Deea222](https://github.com/Deea222)! - Tell the application when an edit is refused, and let it theme locked content.
  
  `DocxEditor` takes `onEditRefused`, called when typing, deleting, pasting,
  dropping or formatting in the document body is turned down. It is handed an
  `EditRefusal`: the rule that refused the edit (`lock`, `protection`,
  `controlEdge`, `preserved` or `section`), what the edit would have done, and,
  for a lock, the controls it reached with their `tag`, `alias`, `id`, lock and
  level. Before this a refused keystroke did nothing at all and said nothing.
  
  The right-click menus now say "Locked content can't be edited." when the
  selection, or the table under it, holds locked content, which is why their
  editing entries stand disabled.
  
  Four custom properties theme how controls are drawn:
  `--docx-editor-locked-background` and `--docx-editor-locked-outline` for locked
  content, which keeps its yellow tint and orange outline by default, and
  `--docx-editor-control-background` and `--docx-editor-control-outline` for a
  content control that stays editable, which is not marked by default.
  
  The yellow now shows over a locked table cell or row whose shading the
  document states as `auto`, which used to hide it, and a cell's own shading
  shows through the tint rather than hiding it.

- [#183](https://github.com/portone-io/docx-editor/pull/183) [`2423668`](https://github.com/portone-io/docx-editor/commit/242366886c89e96d633d2bc31312f42aaf37e4fd) Thanks [@Deea222](https://github.com/Deea222)! - Keep an inline content control when everything it holds is written over or deleted.
  
  Selecting all of the text inside a content control that stands in a paragraph - a bracketed placeholder a template leaves to be filled in, say - and typing over it used to take the control away: the new text landed beside it as ordinary text, and the tag and id a server looks for when it fills the document in were gone. The same happened with a drag carried past the end of the line, a Shift-click, a triple click, a composition, and a paste. The new text now goes into the control, which keeps its tag, its id, and everything else it states, and what is typed next goes on into it.
  
  Deleting everything the control holds now leaves the control in the file with nothing inside it, and text typed right after goes back into it. A control locked against deletion alone (`sdtLocked`) takes all of this, since its contents may be edited; before, deleting or retyping everything it held was refused. A selection that also takes in text outside the control still removes the control with that text, and a control locked against deletion still refuses it.

## 0.6.4

### Patch Changes

- [#171](https://github.com/portone-io/docx-editor/pull/171) [`2a610ee`](https://github.com/portone-io/docx-editor/commit/2a610ee732cd2e024e0ce735efa5c91b1ddc9428) Thanks [@Deea222](https://github.com/Deea222)! - Draw nothing for a content control a paragraph holds with nothing inside it.
  
  A `w:sdt` standing between the words of a paragraph whose `w:sdtContent` was empty, or which wrote no content element at all, used to open as a dotted box saying the content was preserved. A server that answers a failed condition by leaving a tagged phrase empty - a clause that does not apply, a signing date to be filled in later - therefore drew a box in the middle of a sentence, in every draft, and the reader could neither open it nor take it away. Such a control now opens as a node of its own that holds nothing and takes no width, so the sentence reads on as the file says it should.
  
  Everything the control states about itself is kept: its tag, its id, its lock and its data binding all ride back out untouched, a control nobody edited goes out as the bytes it arrived as, and a control standing inside another control or inside a hyperlink still has that wrapper closed around it. Backspace and Delete beside it pass over it and take the character on the far side, as if it were not there, so the control goes only with a selection that covers it, and then only if its lock does not say otherwise; a control holding nothing that carries a lock also keeps a selection covering it from being replaced or deleted. Copying a sentence it stands in leaves the control behind, since it holds nothing to carry, and a document holding one no longer reports it as content that was preserved rather than read, since nothing of it was lost.
  
  The control a file writes with nothing inside it between paragraphs, which 0.6.3 released as one that goes only when it is selected whole, now follows the same rule: it can no longer be selected on its own, and a selection covering it is what removes it.

- [#172](https://github.com/portone-io/docx-editor/pull/172) [`d882a25`](https://github.com/portone-io/docx-editor/commit/d882a25aac4d0434e4a9d95a79447dcaee4f3b00) Thanks [@Deea222](https://github.com/Deea222)! - Open a document whose WordprocessingML is written under another prefix.
  
  A file whose main part spells the wordprocessing namespace `ns0:` or leaves
  it as the default namespace - what Python's `xml.etree` writes, and what
  Word and Google Docs both open - used to be refused as content the editor
  cannot write back. Such a package now opens: each part is rewritten to the
  prefixes the editor writes, tag and attribute names only, before anything is
  read, so a comment, a footnote, a header and the body all come through and
  the file goes back out spelled `w:` throughout. A part that had already
  bound `w`, `r` or another prefix the editor writes to a namespace of its own
  is left exactly as it arrived, since respelling it would change what its
  preserved markup means; the checks that applied before still decide such a
  file, so a main part that binds `w` itself to some other namespace - the one
  arrangement no respelling can reach - is refused as it was. A package
  already spelling those prefixes is untouched and still exports byte for
  byte.

## 0.6.3

### Patch Changes

- [#158](https://github.com/portone-io/docx-editor/pull/158) [`c946c8c`](https://github.com/portone-io/docx-editor/commit/c946c8cf82ccd4765a3897e676b64cd5ef4fe5fa) Thanks [@Deea222](https://github.com/Deea222)! - Open a block-level content control as the blocks it holds.
  
  A `w:sdt` standing under the body or inside a table cell used to open as a placeholder: a box saying the content was preserved, with the paragraphs and tables inside it neither readable on the page nor editable. It now opens as the content it wraps, so the text of a clause held in a rich text control reads and edits like any other text, and a control holding a table holds a table. The control's own opening XML - its id, its lock, its type, its data binding - is kept whole and written back untouched, and a control nobody edited still goes out as the bytes it arrived as.
  
  Controls nest as the file nested them, so a `w:group` around a rich text control comes back that way round, and a control inside a table cell keeps the formatting the cell dressed it with. A control that is duplicated gets an id of its own on the way out, and its data binding stays with the first copy, so two controls never edit each other.
  
  Two kinds are still preserved whole, because opening them would let an edit write a file Word reads differently: a `w:text` control, whose content may be no more than one paragraph, and a `w:picture` control, whose content may be no more than one picture.
  
  Locks are read off a block control but not yet enforced against an edit, and a control does not yet break across a page.

- [#160](https://github.com/portone-io/docx-editor/pull/160) [`e62e154`](https://github.com/portone-io/docx-editor/commit/e62e154e616400b702e4516544bb2176e22f3036) Thanks [@Deea222](https://github.com/Deea222)! - Hold the edge of a block-level content control, and act on the two properties that say a control does not outlive an edit.
  
  Backspace at the start of a control's first block and Delete at the end of its last one no longer carry a paragraph out of the control or pull the block after it in; they do nothing, and the caret stays where it was. A selection running from outside a control into it, or the other way round, is refused rather than closed by moving text across the boundary. A control left holding a single empty paragraph is removed whole instead, unless its lock says it may not be deleted.
  
  A control carrying `w:temporary` now loses its wrapper on the first edit inside it, as the specification requires, and one carrying `w:showingPlcHdr` stops claiming that what it holds is placeholder text, so a document exported after typing into it no longer shows that text as a placeholder in Word. Both go into the history with the edit that caused them, so one undo takes them back together, and a comment left on a document changes neither.
  
  Placeholder text itself is not selected or replaced when a control stops claiming it holds a placeholder, so it is edited and deleted like any other text.

- [#164](https://github.com/portone-io/docx-editor/pull/164) [`3054980`](https://github.com/portone-io/docx-editor/commit/30549809ae6675f22523a0b83b36e4e40d8422ff) Thanks [@Deea222](https://github.com/Deea222)! - Let a kept run inside a block-level content control go when no page can hold it.
  
  Paragraphs inside a control that ask to be kept with the next one (`w:keepNext`) closed the boundaries between them for good, so a kept run longer than a page had nowhere to part and the control ran off the sheet. Such a boundary is now closed only while a page could hold what is kept together, and let go whole where none can, which is how a run of kept paragraphs outside a control has always been treated.

- [#159](https://github.com/portone-io/docx-editor/pull/159) [`6a41b2b`](https://github.com/portone-io/docx-editor/commit/6a41b2ba2d1aa954946f6ca14bf96b8fe0008df8) Thanks [@Deea222](https://github.com/Deea222)! - Enforce the lock a block-level content control carries, and refuse edits inside a group control.
  
  A `w:sdt` standing under the body or inside a table cell was drawn as locked when its `w:lock` said so, and was then editable and deletable anyway. Its lock is now honored the way a wrapped cell's already was: where the control locks its contents, typing, formatting and deleting inside it are refused, a partial deletion that crosses its edge is refused with them, and so is an edit made in a table the control holds. A control locked against deletion is kept even when the selection covers it from end to end, while a `contentLocked` control may still be deleted whole and no less than whole. Unlocking from the editor now reaches a block control too, leaving the control itself standing under the id the file gave it.
  
  A control that names `w:group` refuses edits to its contents even though it states no lock, which is what the specification asks of a group (§17.5.2.17). Its own paragraphs are refused, while a control standing inside it - a text control, a cell, or another block-level control - stays editable, and the group itself may still be deleted whole. There is no lock on such a control to lift, so the editor offers none, and `selectionLock` answers the new `shut` for a selection standing there rather than `none`.
  
  A lock reaches every control standing inside the one that carries it, so text inside an open control held by a locked cell, by a locked block control or by a locked text control is refused as well.

- [#162](https://github.com/portone-io/docx-editor/pull/162) [`c3e5b75`](https://github.com/portone-io/docx-editor/commit/c3e5b75e301454b6950e9c1f78f0562aac5cf14b) Thanks [@Deea222](https://github.com/Deea222)! - Break a block-level content control across pages, read the sections written inside one, and draw the header text it holds.
  
  A `w:sdt` opened as a container was measured as one unbreakable block, so a control longer than a page ran off the sheet, a page break written inside it only started a page after the whole control, and a table inside one lost the row-by-row pagination it has everywhere else. A control now pages as the blocks it holds do: a page opens between any two of them, a page break cuts where it stands, a held table keeps its rows and repeated headers, and a control inside a control is parted the same way one level down. A paragraph inside a control that asks for a page of its own now gets one at every level of nesting, a keep (`w:keepNext`) holds between two blocks a control holds as well as between the control and the block after it, and a held table still asks the page it starts on for its repeated headers and one body row. The control is drawn as one box around everything it holds, so a piece of it on a continued page still reads as standing inside the control.
  
  A paragraph inside a control may end a section, since a control holds what the body holds (§17.5.2.34). Such a paragraph's `w:sectPr` was written back untouched but drawn as nothing: the paper, the margins, the headers and the footers of everything up to it were read off the next section instead. The break is now read, so the section it closes gets its own paper, its own header and footer stories, and note numbering restarting there where the section says so. A `w:sectPr` written inside a table cell is preserved rather than read, which is what Word makes of one.
  
  Text modelled inside a control in a header or footer part now appears in the on-page header and footer preview, along with the page numbers its fields print, and the preview follows the alignment of the first paragraph even where a control stands around it.

- [#168](https://github.com/portone-io/docx-editor/pull/168) [`7c654c9`](https://github.com/portone-io/docx-editor/commit/7c654c98aff8e33580fd009005fb8213832ed885) Thanks [@Deea222](https://github.com/Deea222)! - End a section at the paragraph inside a content control that carries its break, and read every break a control holds.
  
  A section break written on a paragraph inside a block-level `w:sdt` now ends its section at that paragraph, as it does for a paragraph outside a control, and every break a control holds is read.
  What the control holds after a break starts the next section's page, on that section's paper and under its header and footer, as Word parts the control across the next sheets, while the control stays one control in the document.
  Footnote and endnote numbering that restarts per section, and the width a table is fitted to, follow the section the paragraph is in.

- [#167](https://github.com/portone-io/docx-editor/pull/167) [`8442ce6`](https://github.com/portone-io/docx-editor/commit/8442ce6956fdce772d38b60191c5b7dec3e8f48c) Thanks [@Deea222](https://github.com/Deea222)! - Draw nothing for a content control with nothing inside it.
  
  A `w:sdt` whose `w:sdtContent` was empty, or which wrote no content element at all, used to open as a grey box saying the content was preserved. A server that answers a failed condition by leaving a tagged control empty therefore drew a box for the clause that is not there, and the reader could neither open it nor take it away. Such a control now opens as a node of its own that holds nothing and takes no room on the page, so the clause reads as the nothing the file says it is.
  
  Everything the control states about itself is kept: its tag, its id, its lock and its data binding all ride back out untouched, and a control nobody edited goes out as the bytes it arrived as. Backspace and Delete beside it pass over it, so it goes only when it is selected whole, and then only if its lock does not say otherwise; a copy of one gets an id of its own the way every other control does.

- [#161](https://github.com/portone-io/docx-editor/pull/161) [`1865d19`](https://github.com/portone-io/docx-editor/commit/1865d19f5c881d1a195b5603b8172bb8bd7391a7) Thanks [@Deea222](https://github.com/Deea222)! - Open a table whose row stands inside a content control, instead of standing the whole table down.
  
  A `w:sdt` around a `w:tr` used to be markup nothing read, so one such control cost every row, cell, merge and paragraph of the table it stood in: the table opened as an uneditable placeholder. The control is now read onto the row it wraps, exactly as a control around a cell has always been read onto the cell, so the table is editable and the wrapper goes back around the same row on export. A table nobody edited still goes out byte for byte, and an edit in another row rewrites the table with the control back where it stood.
  
  The lock such a control carries is honored on the row: typing anywhere in a locked row is refused, so is a paragraph or formatting command inside it and a change to its height, while a row beside it is edited as ever. A row deletion is the control being taken away whole, which a lock against deletion refuses; a column deletion reaches into what the control holds, which a lock over its contents refuses. A `w:group` shuts a row's contents without a lock, lifting a lock reaches a row, and a row inserted beside a wrapped one carries no control, so no second control claims the first one's `w:id`.
  
  A control the row cannot carry back out still keeps the table whole: one holding more than the single row the specification describes, one holding another control instead of a row, and one around a row that only continues a vertical merge, since such a row is rebuilt on export rather than written from the document.

## 0.6.2

### Patch Changes

- [#143](https://github.com/portone-io/docx-editor/pull/143) [`2238131`](https://github.com/portone-io/docx-editor/commit/2238131792ecab86ad544545bc28eae24841cbca) Thanks [@Deea222](https://github.com/Deea222)! - Say which content blocks an export, and where it stands.
  
  Every entry `exportProblems`, `documentExportProblems` and a `blocked` `downloadDocx` report now carries a `reason`: a discriminated union naming the situation met and the content it is about, such as `unwritten-story-change` with the story and what was done to it, or `missing-content-types` with the part. It tells apart the situations one code covers, so a host can write the sentence its own user reads instead of matching an English message. The codes and messages are unchanged, so a `switch` over `code` keeps working.
  
  A problem about a footnote or an endnote now carries `pos` as well, the first reference to that note in the body, since the note's own text stands nowhere there. A note nothing refers to still has no position.
  
  `DocxExportError` carries the entry it was raised for as `problem`, so a `catch` reads the same `reason` and `pos` without asking again. A refusal met while writing that the invariants did not predict leaves it absent.
  
  The checks are now asked of every side story an edit reached - a footnote, an endnote, a header, a footer, a comment body - as well as of the body, so an unmatched bookmark, a vertical merge past its table, a placeholder that lost its XML or a paragraph in an undefined list is refused wherever it stands instead of going into the file unchecked. Each such reason carries a `story` saying where, `null` for the body. A story nobody touched goes out as it arrived and is not asked about.
  
  Since 0.6.1, `exportBytes` and `exportDocx` refuse a document holding a change nothing writes back - a header or footer story added or removed, an edited footnote or endnote separator - instead of saving the file without it. Check `exportProblems` before writing, or catch `DocxExportError`.

## 0.6.1

### Patch Changes

- [#137](https://github.com/portone-io/docx-editor/pull/137) [`a2f1a96`](https://github.com/portone-io/docx-editor/commit/a2f1a96a97c9dd45e07c962ae4a85e8d6954f657) Thanks [@Deea222](https://github.com/Deea222)! - Typing with an IME over a selection that begins at a footnote's number now replaces the selection. Selecting the whole of a footnote and typing over it left its words standing behind the composed text.

- [#138](https://github.com/portone-io/docx-editor/pull/138) [`16467c2`](https://github.com/portone-io/docx-editor/commit/16467c21934d9659f6e0b85d2094277cfcaa7366) Thanks [@Deea222](https://github.com/Deea222)! - Edit, insert, delete, and copy endnotes the way footnotes are, and draw them after the last paragraph of the document.

- [#137](https://github.com/portone-io/docx-editor/pull/137) [`a2f1a96`](https://github.com/portone-io/docx-editor/commit/a2f1a96a97c9dd45e07c962ae4a85e8d6954f657) Thanks [@Deea222](https://github.com/Deea222)! - Paste a copied footnote reference with a copy of its footnote.

- [#137](https://github.com/portone-io/docx-editor/pull/137) [`a2f1a96`](https://github.com/portone-io/docx-editor/commit/a2f1a96a97c9dd45e07c962ae4a85e8d6954f657) Thanks [@Deea222](https://github.com/Deea222)! - Edit footnotes in place: insert one from the right-click menu or with Mod+Alt+F, open it by clicking its number, and leave it with Escape.

- [#136](https://github.com/portone-io/docx-editor/pull/136) [`3c74b87`](https://github.com/portone-io/docx-editor/commit/3c74b87e52233b990e820752d50383411032e81d) Thanks [@Deea222](https://github.com/Deea222)! - Add the `insertFootnote`, `canInsertFootnote`, and `setFootnoteBody` commands, and delete a footnote together with its last reference, so one undo brings both back.

- [#136](https://github.com/portone-io/docx-editor/pull/136) [`3c74b87`](https://github.com/portone-io/docx-editor/commit/3c74b87e52233b990e820752d50383411032e81d) Thanks [@Deea222](https://github.com/Deea222)! - Draw footnotes at the foot of the page that refers to them, with the page ending above them, and list endnotes with their formatting after the last page, in place of the plain-text notes list.

- [#135](https://github.com/portone-io/docx-editor/pull/135) [`d6c701e`](https://github.com/portone-io/docx-editor/commit/d6c701ee3ce60b52772c7413e9f003fc717dbd77) Thanks [@Deea222](https://github.com/Deea222)! - Number footnotes and endnotes in the document's own format, starting number, and section restarts, and renumber them after every edit. A reference that carries its own mark, such as a dagger, is announced by its kind alone rather than by a number it does not have.

- [#135](https://github.com/portone-io/docx-editor/pull/135) [`d6c701e`](https://github.com/portone-io/docx-editor/commit/d6c701ee3ce60b52772c7413e9f003fc717dbd77) Thanks [@Deea222](https://github.com/Deea222)! - Save an edited, added, or deleted footnote or endnote into the file, creating the notes part where the document had none. An export that changed something nothing writes back yet, such as a note separator, is refused rather than saved without the change.

- [#140](https://github.com/portone-io/docx-editor/pull/140) [`a35b24c`](https://github.com/portone-io/docx-editor/commit/a35b24ccbac8cbc9d851381290e0e469a4abc6f1) Thanks [@Deea222](https://github.com/Deea222)! - Fix arrow navigation entering page-break spacing near footnotes, where typed text could appear without being saved in the document.

- [#139](https://github.com/portone-io/docx-editor/pull/139) [`0e8c474`](https://github.com/portone-io/docx-editor/commit/0e8c474a913c5dba8f40cdc539c401782fba5c64) Thanks [@Deea222](https://github.com/Deea222)! - A document breaks into the same pages at every zoom and window width. Below a zoom of about 0.8, a document sitting close to a page boundary could gain a page and its pages could move as the window narrowed; a scale an application puts around the editor, such as a dialog that opens on a scale, no longer moves them either.

## 0.6.0

### Minor Changes

- [#131](https://github.com/portone-io/docx-editor/pull/131) [`5dd468a`](https://github.com/portone-io/docx-editor/commit/5dd468ae14d6210070ab6c8275d16e03b20cf64c) Thanks [@Deea222](https://github.com/Deea222)! - A comment now outlives the text it was written for, and a resolved one stops marking the page.
  
  Deleting commented text used to delete the comment and everything said under it. The thread now
  stays. Trim the highlighted text - type over part of it, backspace through its edge - and the
  comment follows what is left. Delete all of it and the comment comes back detached: no longer drawn
  beside the page, since there is nothing to draw it next to, and listed under All comments marked
  "Original content deleted". Cutting commented text leaves it behind the same way instead of dropping
  it. Word has no detached state, so such a comment reaches the saved file as an ordinary comment
  sitting where the deleted text was. Deleting a comment from its own Delete button still deletes it,
  and undo and redo still take a deletion back and make it again.
  
  Resolving a thread now takes its highlight off the text, and reopening puts it back. Clicking a
  resolved comment's card in All comments selects the text it was written about and scrolls it into
  view, which `selectComment` now does for every caller.
  
  `documentComments` reports a new `anchored` field on every comment, `false` for one that no longer
  marks a stretch of the document. Its existing fields are unchanged, so a panel of your own keeps
  working and can read the new field to decide what a click on a card should do.

## 0.5.1

### Patch Changes

- [#125](https://github.com/portone-io/docx-editor/pull/125) [`88ff33a`](https://github.com/portone-io/docx-editor/commit/88ff33abac21cd56d87723af60d95ab597ccff39) Thanks [@Deea222](https://github.com/Deea222)! - Pasting from Word, Google Docs or LibreOffice now keeps tables as tables and Word lists as lists.
  
  A table on the clipboard used to arrive as a single paragraph holding the text of every cell run
  together. It now arrives as a table: one paragraph for each block a cell held, the columns and rows
  a cell reached across kept, and the same width and lines a table inserted here has.
  
  Word writes list items as ordinary paragraphs that name the list they belong to and draw their own
  bullet or number, so pasting one used to give unnumbered paragraphs each beginning with a stray
  marker. The items of one Word list now join one list, at the level Word gives them, counted when
  the marker Word drew counts.
  
  A table's caption is kept as the paragraph above it, a table inside a list item is read as a table
  rather than as the item's own text, and a table too large for the editor to hold is read as one
  paragraph per row instead of as a single run-on one.
  
  A copy wrapped in a single element, which is how Google Docs writes one, no longer has its
  paragraphs pressed into one.

- [#123](https://github.com/portone-io/docx-editor/pull/123) [`3d6b0a5`](https://github.com/portone-io/docx-editor/commit/3d6b0a58ea9e0a5ca651a5579d5dd0a8b4646ff6) Thanks [@Deea222](https://github.com/Deea222)! - Copied HTML and text now follow one declared outbound shape per node and mark, so what leaves the editor is decided beside the schema rather than filtered out of the page's own drawing afterwards. A copy pasted into another application carries paragraphs, styles, runs, links, images at the size they were drawn, and tables as tables, and none of the document's internals. A comment marker, a bookmark, and the placeholder standing for content the editor could not model now leave nothing behind them, where before they left an element carrying the editor's own name for what stood there.
  
  Copied plain text reads as the page does. A table pasted into a spreadsheet keeps one row per row, with everything a cell holds on the one line that cell stands on, and a block the editor only kept no longer opens a blank line where it stood. A kept line break and a kept character, such as a no-break hyphen, travel with the text they stand in, and so does the text a placeholder draws: a field's cached result and the words of a tracked insertion read in a copy as they read on the page.

- [#124](https://github.com/portone-io/docx-editor/pull/124) [`936b2a0`](https://github.com/portone-io/docx-editor/commit/936b2a08d0d26b1a9b77cf39c718bb85b70a834c) Thanks [@Deea222](https://github.com/Deea222)! - Hyperlinks that hold content controls, and nested controls, open as editable text.
  
  Only one of the arrangements used to be readable - a control holding a link. A link holding a
  control, or a control holding a control, brought the inner one in as a small box naming the element
  it stood for, and the text it held could not be typed in. Any depth and any order of the two is now
  ordinary text wearing a wrapper each, and goes back out nested as it came. A hyperlink inside a
  hyperlink is the one arrangement still kept whole, since a link marks the text it covers once.
  
  A link made on text inside a control is written inside that control, and a lock put on a stretch
  that sits wholly inside a link is written inside that link, instead of either wrapper being split
  around the other. Where a control holds a control, locking shuts the outer one and lifting a lock
  opens the inner one the selection stands in.
  
  Plugins reading the drawn page will find `data-key` and `data-depth` on a control and a link in
  place of `data-sdt-key` and `data-link-key`.

## 0.5.0

### Minor Changes

- [#105](https://github.com/portone-io/docx-editor/pull/105) [`efe7dbf`](https://github.com/portone-io/docx-editor/commit/efe7dbf6f2cb260ee912dbaed4c518c11b3527b7) Thanks [@Deea222](https://github.com/Deea222)! - Keep markup the editor cannot model where it stood, instead of standing the paragraph around it down.
  
  Opening a document used to walk a handful of element names and give up on the rest, and giving up
  travelled outward until a whole paragraph became an "Unsupported content" placeholder. A word
  processor writes a `w:lastRenderedPageBreak` on every page it lays out, so a real document opened
  with one locked paragraph per page.
  
  Every level of the document now has a preservation rule of its own. A run child stays inside its
  run, a paragraph child beside the runs, a block stays a block, and only a marker or a wrapper
  standing between the rows or the cells of a table - where there is no node to keep it in - still
  stands the table down. What is left shows as a small box naming the element it stands for, or as
  nothing where the file drew nothing, and the paragraph around it stays editable.
  
  - A field code and its drawn result, a tracked insertion or deletion, a symbol, a positional tab
    and a content control the editor could not take apart are visible where they stand.
  - Bookmarks, permission ranges, the markers of a moved passage and the pieces of a field cannot be
    removed by an edit; a tracked-change container, a simple field and a symbol can be selected and
    deleted whole.
  - `documentFidelity` and the `notes` of `importDocx` now report `preserved-run-content`, and no
    longer report `paragraph-demoted` for a document being opened.
  - New node `rawRunContent`, and `rawInline` gains the attrs `element`, `display`, `text` and
    `guarded`. A plugin reading the document model sees both.
  - A footnote body, a comment body and a header now read a `w:cr` and a `w:noBreakHyphen` the way
    the document body does.

- [#106](https://github.com/portone-io/docx-editor/pull/106) [`f2871cd`](https://github.com/portone-io/docx-editor/commit/f2871cd5535780c10574906c9dceb2b3ecc4715c) Thanks [@Deea222](https://github.com/Deea222)! - The comment composer keeps the text it was opened over while the document is edited elsewhere, and closes when that text is deleted or the mode turns read-only. The comment is written on that text rather than on whatever is selected when the writer submits.
  
  Opening the composer no longer scrolls the document back to its first page.
  
  `addComment` and `canAddComment` take an optional `{ from, to }` range as their last argument, which a composer of your own can hold across edits the same way; the current selection is still used when none is given.

- [#116](https://github.com/portone-io/docx-editor/pull/116) [`4d9964d`](https://github.com/portone-io/docx-editor/commit/4d9964d59ce66ce52dac06b86968b8ee20dc4f2d) Thanks [@Deea222](https://github.com/Deea222)! - Comment bodies keep their formatting when edited, and `setCommentBody` accepts a formatted body.
  
  **Breaking:** the `commentReference` node loses its `text`, `commentXml` and `imported` attrs and
  the `noteReference` node loses its `text` attr, together with the `data-comment-text`,
  `data-comment-xml`, `data-comment-imported` and `data-note-text` attributes that carried them into
  the DOM. A plugin that matched any of those reads what a comment or a note says through
  `documentComments` and `documentNotes` instead, which answer as they always did.
  
  **Breaking:** `DocumentComment`, `DocumentCommentReply` and `DocumentNote` declare every field
  `readonly`. They are the editor's own records, worked out once per edit and handed out rather than
  copied, so a caller that was writing into one copies it first.
  
  A side story - a comment's body, a footnote's - is now read the way the document body is: the same
  block readers, the same verbatim slices, one document of the editor's own schema per story. It
  stands on the document node under `doc.attrs.stories`, so an edit to it rides a transaction and
  lands in the history, and everything the edit did not touch is written back as the bytes it arrived
  as. Editing a comment used to flatten its body to plain text and rewrite it as one run, which lost
  its bold, its paragraph style and its second paragraph.
  
  `setCommentBody(id, body)` is a new command on `./commands`. It takes a `doc` node of `docxSchema`,
  which is what a composer of your own builds a formatted body as; `updateComment(id, text)` stays
  what it was for a body that is only text.
  
  Dropping those attrs is what the story replaces them with: what a comment or a note says is no
  longer written on the node marking where it stands, so nothing has to keep the two in step, a copy
  of the node no longer carries the body along with it, and neither reaches the clipboard.

- [#108](https://github.com/portone-io/docx-editor/pull/108) [`d783e24`](https://github.com/portone-io/docx-editor/commit/d783e2485eaf6bbbacc3498202019ab053f4e7da) Thanks [@Deea222](https://github.com/Deea222)! - Keep a table whose markers stand between its rows or its cells, and stand every block the editor
  cannot model as one kind of placeholder.
  
  **Breaking:** the `docxRaw` and `bookmarkBlock` node types no longer exist. Both were placeholders
  for a block nobody could read, differing only in where the block stood and whether anything of it
  was drawn, and `rawBlock` is now the one node for all of them. A plugin that matched either name
  matches `rawBlock` instead and reads `display` (`"chip"` for a placeholder box, `"hidden"` for a
  marker that draws nothing) and `guarded` to tell them apart. The class names
  `docx-editor-bookmark-block`, `docx-editor-raw-xml` and `docx-editor-table` are gone with them;
  every placeholder now draws as `docx-editor-raw-block`.
  
  - A bookmark spanning a table column stands under the row rather than inside a cell, and used to
    cost the whole table its structure. Such a table now opens as a table, and the marker goes back
    exactly where it stood. A marker following a cell that only continues a vertical merge is the
    remaining exception, since that cell is created fresh on export.
  - `documentFidelity` and the `notes` of `importDocx` no longer report `table-demoted` for a table
    whose only unread markup is a marker.
  - A placeholder can now be moved between the body and a table cell and still export.
  - `table` and `tableRow` gain a `leadingXml` attr, `tableRow` and `tableCell` a `trailingXml` attr:
    the markers each carries between its children.
  
  Table markers remain protected against deletion, duplication and reordering, including markers
  whose ranges cross into a cell paragraph. Export checks read those fragments in document order.

### Patch Changes

- [#109](https://github.com/portone-io/docx-editor/pull/109) [`05e9431`](https://github.com/portone-io/docx-editor/commit/05e9431c5ba773fa9f751860cbf34760b191d91a) Thanks [@Deea222](https://github.com/Deea222)! - Cache comment and note lists between document edits. Public readers continue to return independent comment, reply, and note records, so changes to their results cannot alter the editor's cached data.

- [#118](https://github.com/portone-io/docx-editor/pull/118) [`7de8870`](https://github.com/portone-io/docx-editor/commit/7de8870596bf4b311ab4b9fe4f19fb1291d37dbb) Thanks [@Deea222](https://github.com/Deea222)! - Every section now previews the headers and footers it names. A document whose second section
  selects a header of its own used to draw the first section's on every page, because only the first
  section's references were ever resolved.
  
  A header and a footer body is read the way the document body is: the same block readers, the same
  verbatim slices, one story per part on the document node beside the comment and footnote stories.
  The plain-text walker each of them used to have is gone, so a `w:cr`, a no-break hyphen and a field
  read the same in a header as they do anywhere else, and a `PAGE` or `NUMPAGES` field is now found by
  pairing the field characters it is written between rather than by scanning the text they surround.
  
  A header story the editor rewrote is written back into its own part, around the two ends that part
  arrived with, and every part nobody rewrote is repacked as the bytes it came as. Editing a header is
  not offered in the editor yet; this is the model and the export path underneath it.

- [#115](https://github.com/portone-io/docx-editor/pull/115) [`9c5331d`](https://github.com/portone-io/docx-editor/commit/9c5331d543b3238f9859c60f5821e7b94fe52bba) Thanks [@Deea222](https://github.com/Deea222)! - Copying and pasting inside the same document now keeps what it was copied as: paragraph and character formatting, tabs, breaks, images, links, and whole tables, instead of the part an HTML reader could make out. Copying a grid of cells and pasting it over selected cells fills them in place. Comment markers, bookmarks, and note references are not copied, so cutting and pasting them back drops them. A pasted list whose numbering the document no longer defines is given a number that it does, keeping the bullets or numbers it was copied with; a list arriving from another document or application is renumbered by the reader that reads it. Content copied from another document, including a second editor on the same page, still comes in through that reader.

- [#119](https://github.com/portone-io/docx-editor/pull/119) [`9b4b3fc`](https://github.com/portone-io/docx-editor/commit/9b4b3fc72ca51b89adf81063ca7fb2fb2c126e3f) Thanks [@Deea222](https://github.com/Deea222)! - Page boundaries and table widths now follow the paper of the section a block sits in. A document
  whose second section is landscape used to be paginated as though the whole of it were the first
  section's portrait paper, and a table put in that section was divided into the upright body width
  and could not be widened past it.
  
  Each page is now as tall as the body its own section leaves, a section break starts a new page
  unless it is marked continuous, and a table is fitted to the body width of the section it is
  inserted or dragged in. An image pasted into a section is fitted to the height that section's paper
  leaves. A page number still carries on across a section boundary rather than restarting where the
  section asks.
  
  One sheet is still drawn at one width, the first section's, because nothing draws two paper widths
  on one sheet. A landscape section is therefore paginated on landscape pages but drawn on the
  sheet's width, and a table wider than the sheet's body is drawn shrunk to fit it while the document
  keeps the width it was given. An even-page or odd-page start is preserved and exported untouched
  but drawn as an ordinary new page.

- [#110](https://github.com/portone-io/docx-editor/pull/110) [`272cd5c`](https://github.com/portone-io/docx-editor/commit/272cd5c55098ef4c62e352fc9837b3db807c1439) Thanks [@Deea222](https://github.com/Deea222)! - Keep a picture's extension lists intact when the image is resized.
  
  A picture written by Word often carries extension lists - the small records a word processor
  attaches to a picture to remember things the format has no field for, such as which application
  created it or what resolution to keep it at. Resizing such an image used to overwrite the name of
  any empty record with the image's new size, which left the document with content Word reads as
  invalid. Only the two sizes an image is drawn from are rewritten now, and every extension record
  goes back out exactly as it came in.
  
  Size updates follow the picture’s own XML paths, so an extension’s nested transforms and size
  records stay unchanged too. Size attributes retain their quoting and surrounding markup.

- [#112](https://github.com/portone-io/docx-editor/pull/112) [`0327d4d`](https://github.com/portone-io/docx-editor/commit/0327d4dabe1de5814d440bf21f89cf5e5d1308b9) Thanks [@Deea222](https://github.com/Deea222)! - Give a document's sections a model of their own. Every `w:sectPr` is now read once - its paper and
  margins, the header and footer stories it selects, whether the first page differs, and the page
  number it starts at - instead of being read twice by two readers that looked for it differently.
  
  The section that closes the body rides on the document node as `sectPr` rather than in the
  preserved tail. It is written straight back out, so an untouched document still exports byte for
  byte, and a submission that rewrites the paper it is written on is refused by
  `onlyCommentsChangedBy` as it was before.
  
  Pressing Enter in the last paragraph of a section continues to leave the break on the later half,
  now on the same reading of `w:pPr` the rest of the package uses.

- [#111](https://github.com/portone-io/docx-editor/pull/111) [`4357635`](https://github.com/portone-io/docx-editor/commit/435763591d456ec26f6466b5e69ecc226a20f743) Thanks [@Deea222](https://github.com/Deea222)! - Take a comment added to a document whose author shares your display name, instead of refusing the whole save.
  A document an older Word wrote has no people part, so its comments name an author and nobody in particular.
  Adding a comment under one of those names no longer records a person for it, which had handed the comments already there to whoever commented next, and `onlyCommentsChangedBy` now takes such a comment back rather than reading it as a forged author.
  Every comment carrying a shared name, the new one included, stays everyone's to edit.
  This also protects comments preserved outside the editable story: their authors are not assigned to a new commenter, and the verifier rejects a people record that would claim them.

- [#113](https://github.com/portone-io/docx-editor/pull/113) [`e61185e`](https://github.com/portone-io/docx-editor/commit/e61185e645b06ce5091e59b08c5926fcaf71da16) Thanks [@Deea222](https://github.com/Deea222)! - Pasting text over selected table cells now fills every selected cell instead of only the first. Pasting the clipboard's plain text (Ctrl/Cmd+Shift+V) ignores accompanying HTML and images. Right-click Paste passes the clipboard's HTML and text through the same handlers as Ctrl/Cmd+V, including image loading and text fallback. Unreadable clipboard content leaves the selection intact when there is no usable text fallback.

- [#117](https://github.com/portone-io/docx-editor/pull/117) [`faf4081`](https://github.com/portone-io/docx-editor/commit/faf4081b43cbfd111985b1aa124e0e90b4136fc9) Thanks [@Deea222](https://github.com/Deea222)! - A hyperlink whose text is already underlined, which is how a word processor writes one, is drawn with one line under it rather than two. The editor's own link line is still drawn under a link the document leaves unstyled.

- [#106](https://github.com/portone-io/docx-editor/pull/106) [`f2871cd`](https://github.com/portone-io/docx-editor/commit/f2871cd5535780c10574906c9dceb2b3ecc4715c) Thanks [@Deea222](https://github.com/Deea222)! - Reject invalid comment range positions without throwing or adding a comment at a rounded position.

## 0.4.0

### Minor Changes

- [#102](https://github.com/portone-io/docx-editor/pull/102) [`4258530`](https://github.com/portone-io/docx-editor/commit/4258530aaf391ba546a282f73dff7b45f7063829) Thanks [@Deea222](https://github.com/Deea222)! - Draw the table styles and list numbering a document defines, and let a document that never held a list take one.
  
  A table style is now displayed part by part: the header row, the closing row, the first and last column, the corners and the banded rows take the shading, the lines and the text formatting the style dresses them with (`w:tblStylePr`), and `w:tblLook` decides which of those parts a table takes.
  The bands are as many rows or columns wide as the style says (`w:tblStyleRowBandSize`, `w:tblStyleColBandSize`), and the header row and the closing row are not banded with the rest.
  Text already in a cell follows its new position after a row edit, and the conditional-formatting markup a document arrived with goes back out untouched.
  
  A list that takes its numbers from a numbering style now draws them.
  Such a list holds no numbers of its own: it names a style (`w:numStyleLink`), the style names a list, and that list's definition is where the numbers are, which is how Word writes a list built from its gallery.
  Alongside decimal, bullets, upper and lower letters and lower Roman numerals, a list may now count in upper Roman numerals, decimal numbers with a leading zero, Ganada, Korean digits and the Chinese counting system; a format past those is still shown with decimal numbers.
  Each level is drawn the way it asks to be: where its counting starts over (`w:lvlRestart`), whether the numbers in its text are all spelled as decimals (`w:isLgl`), what stands between its number and the paragraph text (`w:suff`), and where the number sits in the room kept for it (`w:lvlJc`).
  A marker is also drawn in the character formatting its own level writes down (`lvl/rPr`), so bold, italic, color, size and typeface reach the number and never the text of the paragraph it stands in front of.
  All of this is read; the numbering part goes back out exactly as it arrived.
  
  A new list no longer needs the document to have arrived with a numbering part.
  The export writes `word/numbering.xml`, relates it from the main part and declares it in the content types, so a document that never held a list can take one; the list commands, which used to report that they did not apply in such a document, now do.
  If an existing numbering relationship points to a missing part, the new definition is written at that location so the document can find the list when it is reopened.
  
  A new or pasted list is exported with the definition it was started with, rather than a format inferred from its numbering IDs, and undo restores that registration along with the edit.
  A list whose definition is missing or unsupported is refused as `unsupported-content`, and a package with no `[Content_Types].xml` for the new numbering part to be declared in is refused as `missing-content-types`; `exportProblems` reports either ahead of the write.
  List and abstract definition IDs stay distinct in a document already using the largest safely representable integer, and a value that cannot be written faithfully is rejected rather than silently changed or discarded.
  
  An ECMA-376 Strict package is refused with the new `unsupported-conformance` code, and a document whose main part root does not bind `w` to Transitional WordprocessingML is refused as `unsupported-content`.
  Word saves neither by default, and both used to open far enough to fail later and obscurely: a Strict package as `missing-part`, and a document under another prefix as a `malformed-xml` about bookmarks on its first edit.
  A write needing a prefix already bound to a different namespace is refused instead of silently giving new markup the wrong meaning, and a new hyperlink relationship attribute is checked for a declaration that shadows the root binding.
  The comment and hyperlink writers now have the part's root declare the prefix they write under rather than declaring it on every element written, and editing an existing numbering or comment extension part that uses another prefix adds the writer's declaration at the root, so an untouched document still exports byte for byte and the exported XML stays readable.
  
  `DocxImportErrorCode` gains `unsupported-conformance`.
  `DocxExportErrorCode` loses `missing-numbering-part`, since nothing can reach it any more, and that is a compile error for a `switch` over the code written to be exhaustive; drop the branch.
  `missing-content-types` now also covers the numbering part a new list is defined in.
  On `./core`, `Numbering` gains `added`, and the new `NewList` and `NewListLevel` types describe the definitions the editor registered.
  Level maps are read-only, and a registered definition carries a restart, legal numbering and a suffix, while marker run formatting and custom tab stops stay outside what can be registered.

### Patch Changes

- [#101](https://github.com/portone-io/docx-editor/pull/101) [`1b6c723`](https://github.com/portone-io/docx-editor/commit/1b6c723982eed9c10656d57aca1d496e6baad5ec) Thanks [@Deea222](https://github.com/Deea222)! - Stop drawing the page number on the corner of each page.
  
  The page guides laid a small grey number inside the top right corner of every page, over the paper the text sits on.
  It is gone, and the guides now draw the gaps between pages and the header and footer stories alone.
  A document that prints its own page number through a `PAGE` field in a header or footer is unaffected: that number is the document's, not the editor's.
  
  The `docx-editor-page-badge` class the number carried is no longer emitted, so a rule of your own written against it in the published stylesheet no longer matches anything.

## 0.3.0

### Minor Changes

- [#62](https://github.com/portone-io/docx-editor/pull/62) [`5c481e7`](https://github.com/portone-io/docx-editor/commit/5c481e7c6e9a27373dad90d866a70cd80919b294) Thanks [@Deea222](https://github.com/Deea222)! - `onlyCommentsChangedBy` answers `comment-markup-rejected` where it used to answer `part-changed` for a comment part entry this editor would not have written for this author, or an entry nothing refers to that changed. `part` still names the comment part the entry sits in.
  
  The verdicts themselves are unchanged: every file accepted before is accepted now, and every file refused before is refused now. What moves is the name a server logs, so "a part this file was not supposed to touch" and "markup forged into a comment" no longer read alike. A `switch` over `verdict.reason` needs the new case.

- [#77](https://github.com/portone-io/docx-editor/pull/77) [`a0b5cc6`](https://github.com/portone-io/docx-editor/commit/a0b5cc643bbeb6cf3407a0d729e7cc74fec304d6) Thanks [@Deea222](https://github.com/Deea222)! - Ask whether a document can be exported before trying.
  
  `exportProblems(doc, session)` on the core entry, and `canExport(state)` with `documentExportProblems(state)` on the commands entry, report known reasons the writer would refuse the document, in the order it would raise them: each under the code and with the message the `DocxExportError` would carry, and with its position where the problem stands in the document. `exportDocx` throws the first entry of the same list, so problems reported by the query are also refused by the write.
  
  The editor's handle answers the same list as `exportProblems()` beside `exportBytes()`, and `downloadDocx` asks it first and returns `{ status: "blocked", problems }` instead of throwing. A refusal the list does not foresee, such as a node a plugin stripped of an attribute the writer needs, is still thrown. `DownloadDocxResult` gaining a fourth member is a compile error for a `switch` over `status` written to be exhaustive; add a `blocked` branch that shows the problems.
  
  A document whose comments part arrived as an empty element used to refuse its first comment with `malformed-xml`, since the writer looked for a closing tag the element does not have; the part is now opened for the entry, the way an empty extended comments part already was.

- [#63](https://github.com/portone-io/docx-editor/pull/63) [`1a4ec92`](https://github.com/portone-io/docx-editor/commit/1a4ec92162477d468fdb14a95a47388befba45f9) Thanks [@Deea222](https://github.com/Deea222)! - Read what a document holds that this editor cannot model. `importDocx` returns a `notes` array alongside the document and the session, the new `exportDocxReport` returns the same list beside the bytes it writes, and the new `documentFidelity(state)` on `./commands` answers the question about the document standing in an editor. A `FidelityNote` says how much of the original survived, what kind of content it was, the part and body block it came from, where in the document it stands, and the original element name, so a host can list what a file lost instead of guessing at it. Destructuring `importDocx` is unaffected.
  
  A table now carries its `w:tblGridChange` instead of losing it whenever the table is rebuilt. The grid is still written from the column widths, and the revision markup closes it where CT_TblGrid takes it. `onlyCommentsChangedBy` therefore catches a submission that lost a `w:tblGridChange`, where it used to accept one: a returned file that dropped it now answers `body-changed` rather than `ok`.

- [#79](https://github.com/portone-io/docx-editor/pull/79) [`70d4801`](https://github.com/portone-io/docx-editor/commit/70d48015f52a126824f25bbd03a65b5509699de2) Thanks [@Deea222](https://github.com/Deea222)! - Applying a paragraph style keeps the spacing the document defaults lay down, and formatting a style or the document defaults switch on can be switched off: the off is written into the run (`w:b w:val="0"`) and drawn as off, where it used to be dropped and the style's value drawn again.
  
  Every display value a paragraph or a run carries is now resolved in the ECMA-376 §17.7.2 order by one resolver, whichever path built the paragraph: opening the document, applying a style, a paragraph edit, a paste, or typing into a fresh paragraph. A character style a run points at (`w:rStyle`) takes its place in that order, a hanging indent's implicit tab stop follows the indent actually drawn, and a document's `w:noTabHangInd` setting switches that stop off.
  
  `RunFormat` grows to say so: `bold`, `italic`, `strike` and `smallCaps` are `boolean` (false is a toggle the run switches off outright), and `underline` may be `"none"`. A reader checking `=== true` or a truthy value is unaffected.
  
  Supported character defaults now appear in the text and toolbar, so a default bold setting turns off with one press. Clearing a direct font size immediately restores the inherited paragraph or character style in the formatting controls.

- [#82](https://github.com/portone-io/docx-editor/pull/82) [`f804ba1`](https://github.com/portone-io/docx-editor/commit/f804ba1eb5e5e6ed5ebf811e1edf2fa1858dc601) Thanks [@Deea222](https://github.com/Deea222)! - A paragraph marked keep with next (`w:keepNext`), by its own properties or by its style, stays on the same page as the start of the block after it in the page guides, as it does in Word. A run of such paragraphs moves together with the first piece of the block the keeps end at; a run no page can hold is laid out as if no keep were set. The document is not changed: the mark is read, never written.
  
  `ParagraphFormat` grows `keepNext?: boolean` to say so, beside `pageBreakBefore`.
  
  An explicit off (`w:keepNext w:val="0"`) overrides an inherited keep, so a paragraph can opt out of the keep imposed by its style.

- [#80](https://github.com/portone-io/docx-editor/pull/80) [`a37b4fe`](https://github.com/portone-io/docx-editor/commit/a37b4fea75bbf6e9c342c830d358ba21119dd17c) Thanks [@Deea222](https://github.com/Deea222)! - Run formatting is read, written and compared through one property table, so the value a control reads, the XML an edit writes and the check that leaves text already in that state alone can no longer drift apart. The XML written is byte for byte what it was.
  
  `RunFormat` gains `caps`, `doubleStrike` and `characterSpacingPt`, read off a run's `w:caps`, `w:dstrike` and `w:spacing`. They reach the `format` attr a plugin reads; the editor does not draw or edit them yet.
  
  An underline setter now distinguishes underline kinds; the public underline toggle still turns any existing kind off.

- [#72](https://github.com/portone-io/docx-editor/pull/72) [`578e73e`](https://github.com/portone-io/docx-editor/commit/578e73ed9444f528231048621a13651511438e79) Thanks [@Deea222](https://github.com/Deea222)! - `srcId` now names the block within the session it was opened in. A preserved block used to carry a bare index into the blocks of whichever document it was exported against, so a block moved or pasted in from another document pointed at this document's block of the same number and went out as that block's XML instead of its own. The attribute is now a string naming the document, the story and the place in it, and a block whose document is not the one being exported is refused with `lost-original` rather than written as something else.
  
  A plugin that read `node.attrs.srcId` as a number needs to change: it is a string, and the only thing to do with it is hand it back as it was found. Nothing else about the attribute is public, and no exported type or function signature changed.

- [#60](https://github.com/portone-io/docx-editor/pull/60) [`1b5d0fd`](https://github.com/portone-io/docx-editor/commit/1b5d0fd96f13341de0fe34374c2a7dedec57525c) Thanks [@Deea222](https://github.com/Deea222)! - Hand `importDocx`, `exportDocx`, `onlyCommentsChangedBy`, `documentNumbering` and `parseNumbering` an `xmlParser` to read a document on a runtime that has no `DOMParser` global, instead of installing one.
  
  A call given neither is refused with `DocxImportError` and the new import code `no-xml-parser`. It used to fail with a bare `ReferenceError`, which a server checking a file a counterparty returned could not tell apart from a document that arrived damaged. Reading a document no longer asks for a `Node` global at all, so `DOMParser`, however it is supplied, is the only thing the core entry needs from a DOM.
  
  Each entry point settles its parser as the call comes in, so a runtime holding none is turned down before the bytes are looked at: bytes that are not a docx opened without a parser now report `no-xml-parser` where they reported `not-a-docx`. A parser that answers markup it cannot read by throwing, rather than by handing back a document holding a `parsererror`, is read as `malformed-xml` instead of having its own exception reach the caller.

### Patch Changes

- [#75](https://github.com/portone-io/docx-editor/pull/75) [`c79e417`](https://github.com/portone-io/docx-editor/commit/c79e417bc7c2ec9cc3be804a1010533780558954) Thanks [@Deea222](https://github.com/Deea222)! - Document which schema attributes plugins may rely on and which raw OOXML attributes are internal.
  An internal classification now records the provenance of every node and mark attribute without changing import, editing, or export behavior.

- [#65](https://github.com/portone-io/docx-editor/pull/65) [`a9a7e6d`](https://github.com/portone-io/docx-editor/commit/a9a7e6d92277f7725d995415da43ae5f3488e079) Thanks [@Deea222](https://github.com/Deea222)! - Content control properties are written in the order the schema lays down. Locking a control that declares what kind of control it is - a date picker, a drop-down, plain text - used to write `w:lock` after that declaration, where CT_SdtPr puts `w:lock` before it, so a validator reading the exported file could refuse a control this editor had rewritten. A control carrying `w:label` or `w:tabIndex` was written the same wrong way round.
  
  Untouched documents retain their original XML.

- [#73](https://github.com/portone-io/docx-editor/pull/73) [`ddda545`](https://github.com/portone-io/docx-editor/commit/ddda545d43788007cf8c2c0507a33b1326d593ca) Thanks [@Deea222](https://github.com/Deea222)! - Enter no longer duplicates paragraph identifiers or a paragraph-level section break. The continuing paragraph keeps its identifiers, and the section break stays on the last paragraph of the split.
  
  Deleting or joining away a section-ending paragraph is refused until section editing is supported. Replacing text within that paragraph remains available.

- [#81](https://github.com/portone-io/docx-editor/pull/81) [`94d4ed7`](https://github.com/portone-io/docx-editor/commit/94d4ed748b22f49054acfb0b9cf7abcd83f19f09) Thanks [@Deea222](https://github.com/Deea222)! - The lines of a table's cells and the style values of a paragraph are worked out again by one plugin, which also works every value out again when the document's formatting is replaced under it; no behavior change for a document opened today.
  
  Changing the formatting context also refreshes existing run marks, so text does not keep its previous style after the paragraph display values change. These updates preserve the original run XML, including in locked content and protected documents.

- [#74](https://github.com/portone-io/docx-editor/pull/74) [`c22f1da`](https://github.com/portone-io/docx-editor/commit/c22f1da7e1aec0a4a5ffbd805eb7b761655ea84f) Thanks [@Deea222](https://github.com/Deea222)! - Commands now share guard helpers so their applicability checks and dispatched edits respect the same rules. Formatting at a caret inside locked content is refused; formatting queries continue to report the selected text's values under document protection.

- [#90](https://github.com/portone-io/docx-editor/pull/90) [`3b37fbd`](https://github.com/portone-io/docx-editor/commit/3b37fbd69eb90fd27011af4ecce2dfd47b61b64f) Thanks [@Deea222](https://github.com/Deea222)! - Importing `emuToPx`, `pxToEmu` or `toImageExtent` off `./core`, or the image file helpers off `./commands`, no longer carries the XML naming layer into a consumer's bundle. The picture module read the namespace table at the top of the file, which a bundler keeps as a side effect, so one multiplication cost 817 bytes minified where it costs 182. Nothing written into a document changes.

- [#70](https://github.com/portone-io/docx-editor/pull/70) [`9d7f659`](https://github.com/portone-io/docx-editor/commit/9d7f6598c2f010ee53753cbd3c7952e8b4bc7f1e) Thanks [@Deea222](https://github.com/Deea222)! - The editor reads document-level values such as styles, numbering and page geometry from one snapshot; no visible change.

- [#69](https://github.com/portone-io/docx-editor/pull/69) [`4f8c94a`](https://github.com/portone-io/docx-editor/commit/4f8c94abf38c4b77eecb632dc783f215d5decb41) Thanks [@Deea222](https://github.com/Deea222)! - A page measurement applies its pushes, break spaces and table continuations in one transaction instead of three. The pages look exactly as they did; what changes is that a single measurement now reaches the editor as a single state change, so anything watching transactions - an `onStateChange` handler, a plugin, a React state hook - sees one rather than three per remeasure.
  
  A table's repeated header now also refreshes as soon as its source row is edited, without waiting for the next measurement.
  
  Changing a continued row's formatting keeps its page gap until remeasurement. Page pushes also update when their measured contribution changes but the total top margin stays the same.

- [#83](https://github.com/portone-io/docx-editor/pull/83) [`14f3b87`](https://github.com/portone-io/docx-editor/commit/14f3b875004ae28c41a3fd0d58c7783fa9731d67) Thanks [@Deea222](https://github.com/Deea222)! - A relationships part whose root carries a namespace prefix, or that arrived as an empty element, is now spliced correctly when the export adds a relationship to it: the entry goes inside the root, spelled under the root's own prefix, where the export used to refuse the file with `malformed-xml` for want of a bare closing tag. A numbering part that arrived as an empty element takes a new list definition the same way instead of being refused.
  
  When one export adds several parts, `[Content_Types].xml` now declares them in the order they were added, a media type's `Default` ahead of any `Override`; each writer used to put its own declaration first, so the declarations came out in the reverse order of adding. Every declaration is still placed right after the opening tag, and the rest of the part is left as it arrived.
  
  Every XML part the export rewrites is now read back before the file is repacked, so a part that would not open is refused with `malformed-xml` naming the part rather than handed back.
  
  New part names and content-type requests recognize names differing only in case, avoiding duplicate package entries and declarations.

- [#71](https://github.com/portone-io/docx-editor/pull/71) [`a0bcd87`](https://github.com/portone-io/docx-editor/commit/a0bcd8798a33ecf3aba267bc2cdfbbca2b98d632) Thanks [@Deea222](https://github.com/Deea222)! - Comment-only verification and export now share the definitions for comment package parts. Public types are unchanged.
  
  Verification rejects new or altered content around comment entries, including outside the XML root, while accepting annotations preserved from the original and those removed by normal comment-part rewrites. Namespace rebindings under rewritten comment markup are also rejected.

- [#76](https://github.com/portone-io/docx-editor/pull/76) [`46c8ba7`](https://github.com/portone-io/docx-editor/commit/46c8ba73cedd06cd85141ea44f09119648315396) Thanks [@Deea222](https://github.com/Deea222)! - Table pagination moves into a block-kind module; no visible change. What the page engine knows about a table - where it may be parted between rows, the spacer and repeated header a continued page is drawn with, and which positions a page cut may stand at - used to be spread over the measurer, the decorations and the plugin state. It is now one module beside the paragraph's, and the engine asks whichever kind claims a block. Pages, page breaks and continued tables look exactly as they did.

- [#63](https://github.com/portone-io/docx-editor/pull/63) [`1a4ec92`](https://github.com/portone-io/docx-editor/commit/1a4ec92162477d468fdb14a95a47388befba45f9) Thanks [@Deea222](https://github.com/Deea222)! - Keep namespace bindings declared on a table grid when preserving its revision history, so editing the table can still produce a readable DOCX. Rebuilt tables also retain the required empty table-properties element when no properties are set.

- [#78](https://github.com/portone-io/docx-editor/pull/78) [`3bdf81d`](https://github.com/portone-io/docx-editor/commit/3bdf81dc3c6b0a92091e46fc8312907e60cfc67e) Thanks [@Deea222](https://github.com/Deea222)! - A paragraph copied inside the editor no longer exports a duplicate `w14:paraId`. The copy goes out as a paragraph of its own, without the original's identifiers, and the original still goes out as the bytes it arrived as.
  
  A preserved block copied twice, a body-level bookmark marker or a section break among them, is refused with `unsupported-content` instead of written twice. `exportProblems` and `canExport` report that refusal ahead of the write, at the place the second copy stands.

- [#67](https://github.com/portone-io/docx-editor/pull/67) [`77a468f`](https://github.com/portone-io/docx-editor/commit/77a468f5c4159e619a20b446bd35d14b4833f44a) Thanks [@Deea222](https://github.com/Deea222)! - Universal measures such as `8.5in` are read correctly. A measurement in a document may be written as a length with a unit - `8.5in`, `2.54cm`, `12pt` - as well as a count, and every one of them used to be read as its leading digits alone. A US Letter document whose section says `w:pgSz w:w="8.5in"` was drawn as a page 8.5 twips wide, which is no page at all, so the editor fell back to A4 and showed the wrong paper; a tab stop at `1.5in` landed at 0.08pt and an automatic tab interval of `0.75in` collapsed every tab in that document to no width. Page size and margins, indents, spacing, font sizes, table and cell widths, cell margins, row heights and tab stops are now read as the lengths they name.
  
  `on` and `off` spellings of boolean attributes are read as the schema admits. A style marked `w:default="on"` is now recognised as the default style for its kind, as `w:default="1"` already was, so a document that marks its defaults that way is shown with the formatting they lay down.
  
  Integer measurements retain support for an explicit `+` sign. Table and cell widths with an explicit `%` follow Word's percentage interpretation even when their width type says otherwise. Rebuilt table widths and grid columns are written in whole units; untouched XML is preserved.
  
  Overflowing universal-measure and percentage conversions are rejected during import.

- [#65](https://github.com/portone-io/docx-editor/pull/65) [`a9a7e6d`](https://github.com/portone-io/docx-editor/commit/a9a7e6d92277f7725d995415da43ae5f3488e079) Thanks [@Deea222](https://github.com/Deea222)! - An edit to a cell border, a cell shading, a row height, a paragraph indent, or a line spacing now reads and writes the WordprocessingML attribute alone. A producer's own attribute that shares the local name (`x:val` beside `w:val`, declared ignorable) used to be taken for the formatting value, or written over in its place; it is now left as the producer wrote it, and the value Word reads is the one read and written.

## 0.2.1

### Patch Changes

- [#53](https://github.com/portone-io/docx-editor/pull/53) [`d264803`](https://github.com/portone-io/docx-editor/commit/d264803381c3272ae31e1af1faa7fd158b95a81f) Thanks [@Deea222](https://github.com/Deea222)! - Stop text copied out of the editor from carrying the document's private data.
  
  A copy was drawn the way the editor draws itself, so the HTML it left on the clipboard held the paragraph and run XML, the name and recorded identity of a comment's author, what the comment and its replies say, and the body of a footnote.
  All of it landed in whatever application it was pasted into, and in `comment` mode a reader who may not change the body could take the body out this way.
  A copy now carries only what a reader of it needs, and the paragraph style it names is the style's id rather than the whole `w:pPr`.
  A link goes out as a link, so it can be followed where it lands and comes back as one when it is pasted here again.
  
  The plain text beside it says what was copied: a tab is a tab, a line break is a line, a page break is a form feed, and a table's cells stand apart by a tab and its rows by a line, so a table pasted into a spreadsheet arrives as a table.
  A cell holding a line break is the exception, since the line inside it reads as the start of the next row.

- [#50](https://github.com/portone-io/docx-editor/pull/50) [`41d82c5`](https://github.com/portone-io/docx-editor/commit/41d82c5bee74597baedd813c43c8dcfcdfe74fbf) Thanks [@Deea222](https://github.com/Deea222)! - Stop `onlyCommentsChangedBy` from excusing a part a submission relates as a comment part.
  
  The three comment parts are left out of the byte comparison, and which parts those were came from the submitted file's own relationships.
  A file could relate a second comments, extended comments or people part at any part it liked and have that part go uncompared, so a rewritten styles part, a settings part pointing at a template off the package, replaced image bytes or forged document properties were all reported as a change to nothing but comments.
  The parts left out are now the ones the reader opened, a comment part may be related once, one related for the first time has to be a part the submission brought with it, and a relationship part naming one id twice is turned down.
  
  A file that relates an extended comments part but carries no comments part now has that part read, so writing the first comment into it writes that part rather than a second one beside it.
  Two extended parts related at once was a file whose settled threads a reader would lose, since only the first of them is read.
  
  This affects 0.2.0. A server that accepted files on this verdict should upgrade and run the check again over what it accepted, where such a file now answers `part-changed` naming the part, or `relationship-changed` naming the relationship part.

- [#56](https://github.com/portone-io/docx-editor/pull/56) [`467f6f5`](https://github.com/portone-io/docx-editor/commit/467f6f5781dbf6eb6739dbf3369155c7287ee608) Thanks [@Deea222](https://github.com/Deea222)! - Commands and `canRunCommand` now report false where a bookmark marker or a note reference would be removed, instead of reporting true and changing nothing.
  
  A refusal over one of those markers also ends an open IME composition, the way a refusal over a locked control already did.

- [#59](https://github.com/portone-io/docx-editor/pull/59) [`6d7b97f`](https://github.com/portone-io/docx-editor/commit/6d7b97fdb89e0aba7ac13057b503ec510a5550c1) Thanks [@Deea222](https://github.com/Deea222)! - Formatting XML is now written through shared primitives that consistently escape attribute values while preserving existing formatting behavior.

- [#58](https://github.com/portone-io/docx-editor/pull/58) [`d9edb75`](https://github.com/portone-io/docx-editor/commit/d9edb75fa45e1a6cc81e5741a5242cf500107091) Thanks [@Deea222](https://github.com/Deea222)! - Pagination measures every block as a list of break candidates; no visible change

- [#55](https://github.com/portone-io/docx-editor/pull/55) [`7110baa`](https://github.com/portone-io/docx-editor/commit/7110baae68b75323720a39374c6df58db4367896) Thanks [@Deea222](https://github.com/Deea222)! - Turn down a raw OOXML fragment that does not hold its shape as it enters the document, rather than writing it into the exported file.
  
  Keep imported formatting when a document uses an inherited default namespace or an alternative WordprocessingML prefix. Reject nested namespace rebinding that could disconnect hyperlinks from their targets on export.
  
  The editor draws the original XML of a paragraph, a run, a table, an image or an annotation into the page as a `data-` attribute, so that it can read the live DOM back after an IME composition or a browser edit. A fragment written into one of those attributes from outside, by a consumer plugin or through `view.pasteHTML`, is now held to what that attribute goes back out as: a whole element under an expected name, an opening tag's attributes, or an opening tag the writer closes itself. One that does not hold it is turned down along with the rule reading it, so the content settles one level plainer - a paragraph keeps its text and loses its properties, a run loses its mark, a content control or a hyperlink loses its wrapper - instead of a `data-ppr` reading `</w:p><w:p>...` writing a second paragraph into the exported body, or one that never closed reaching export and failing the whole document with `malformed-xml`.

- [#54](https://github.com/portone-io/docx-editor/pull/54) [`8aea477`](https://github.com/portone-io/docx-editor/commit/8aea477dceab5462c15903b25b29c738980aff47) Thanks [@Deea222](https://github.com/Deea222)! - An untouched table opened in the editor is written back byte for byte, its `w:tblGridChange` included.
  
  Export decided whether a block was untouched by comparing it with the one import produced, attrs and all.
  Opening a document works some of those attrs out again from the formatting around them - a table's shared cell borders among them - so a table nobody had touched compared unequal and was rebuilt, and the rebuild dropped the markup the writer does not model.
  
  Each attr now declares whether the writer writes from it, whether the editor works it out for the screen, or whether it identifies something in the open document, and the comparison ignores the ones worked out for the screen.
  Exporting through `createEditorState` is held to the same byte identity as exporting straight from `importDocx`.

- [#48](https://github.com/portone-io/docx-editor/pull/48) [`de84006`](https://github.com/portone-io/docx-editor/commit/de840061dd60f3b652273410bc2d0a85b9451ad3) Thanks [@Deea222](https://github.com/Deea222)! - Stop `onlyCommentsChangedBy` from refusing a comment written into a table cell.
  
  A commented table is rebuilt on the way out, so it came back worded the way this editor words it while the original carried the wording its producer chose, and the two were compared word for word.
  The story is now compared as this editor writes it back, so two blocks this editor would write alike are read alike: the attribute order inside a `w:tcW` or a `w:tblW`, a percentage width written as `100%` or as `5000`, runs a producer split that say the same text, and a table's `w:tblGridChange`.
  Formatting properties keep the line breaks, comments and text a producer wrote between them, so rewriting a run's bold, a paragraph's alignment or a cell of a rebuilt table no longer drops them.
  A rebuilt table keeps what stood inside its width and span properties too.

- [#52](https://github.com/portone-io/docx-editor/pull/52) [`991ba48`](https://github.com/portone-io/docx-editor/commit/991ba48501e20e60bfc69b3c76862f4a26123b3e) Thanks [@Deea222](https://github.com/Deea222)! - Read the comment parts entry by entry in `onlyCommentsChangedBy`.
  
  The three parts a comment is written across are the ones a comment edit may rewrite, so the package comparison passes over their bytes.
  Nothing read them afterwards, which let a submission carry a field pointing at a remote image inside a comment body, a comment attributed to a third author that nothing refers to, or markup wrapped around a body, and still be answered as a file where only comments changed.
  Each entry now has to arrive as it was, or be one this editor writes for an author who could have written it, and an entry nothing refers to has to stay as it was.
  A file that fails is refused as `part-changed` naming the comment part.
  
  Settling or replying to a comment that arrived with the file no longer rewrites its entry as plain text.
  The entry keeps what it said, and its last paragraph gains the `w14:paraId` the thread state is written against.
  The extended comments part carries an entry only for a comment that has thread state.

## 0.2.0

### Minor Changes

- [#45](https://github.com/portone-io/docx-editor/pull/45) [`3190a35`](https://github.com/portone-io/docx-editor/commit/3190a359e0686bdc14166e22b1d96c761dabe251) Thanks [@Deea222](https://github.com/Deea222)! - Add a `comment` mode and record who wrote each comment.
  
  **Breaking:** `mode` is now required and the `commentAuthor` prop is removed.
  `author: { id, name, initials? }` moves into `mode` for its `comment` and `edit` kinds.
  `contextMenus` moves off `mode` onto `DocxEditor` itself, so `mode: { kind: "edit", contextMenus: false }` becomes `contextMenus={false}`.
  
  In `comment` mode the text can be selected and copied but not changed, while comments can be written, answered, resolved, and reopened.
  A comment records its author's identity in the document, so two authors sharing a display name stay distinct.
  Only a comment's author may edit or delete it, and anyone may reply, resolve, and reopen.
  `mode.editableComments: "all"` opens every comment to a moderator.
  The `canEditComment` and `editingProtection` queries report what the current mode allows.
  A server can check a file coming back with `onlyCommentsChangedBy` from `@portone/docx-editor/core`, which answers `{ ok: true }` or `{ ok: false, reason }` for whether the file differs in nothing but one author's comments.

## 0.1.1

### Patch Changes

- [#36](https://github.com/portone-io/docx-editor/pull/36) [`ab518b9`](https://github.com/portone-io/docx-editor/commit/ab518b9c551afc1d647ad612b265ec5895601240) Thanks [@Deea222](https://github.com/Deea222)! - Read two Unicode spellings of one font name as the same font.
  
  A name a document writes down can be composed or decomposed (NFC or NFD) while the same name elsewhere in the document, or among the toolbar's presets, is written the other way.
  Those spellings used to compare unequal, so the font dropdown listed the same font twice and a selection that all carried one font could report as mixed and blank the dropdown.
  Names are now compared in composed form, and the spelling the document wrote is what stays stored, exported, and shown.
  
  A list marker cut to its length cap is also cut between characters now, instead of possibly splitting an emoji or a combining sequence in half and drawing a replacement glyph.

## 0.1.0

The first release.

[The documentation](https://docx-editor.portone.io/docs) covers what the editor edits, what it preserves untouched, and its current limitations.

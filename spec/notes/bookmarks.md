# Bookmarks

## Range pairing

`w:bookmarkStart` and `w:bookmarkEnd` identify one bookmark by a matching required `w:id`. The start must occur before its matching end in document order. A missing matching marker makes the document non-conformant.

The bookmark name belongs to `w:bookmarkStart`. Where duplicate names occur, the first start marker in document order is maintained and later bookmarks with that name are ignored by a consumer.

Observed 2026-08-22 against ECMA-376 5th edition, Part 1, §§17.13.6.1–17.13.6.2.

## What we preserve

Bookmarks are cross-structure annotations and can span paragraphs. Markers inside a paragraph remain inline preservation nodes carrying `display: "hidden"`, so nothing of them is drawn. Markers directly under `w:body` are invisible block preservation nodes, so they retain their exact XML and order without becoming unsupported-content placeholders.

Both carry `guarded: true`, which is what the deletion guard answers for; [Preservation tiers](./preservationTiers.md) is where that attribute is decided.

Markers under `w:tbl` and `w:tr` have no node of their own, because those two levels hold only rows and cells. They ride along on the child before them - a row's markers on the cell they followed, a table's on the row - and are written back in the same spot, so a bookmark spanning a column no longer costs the table its structure. A cell that only continues a vertical merge has no node either: it is kept whole on the cell its merge starts at, the markers inside it and after it included.

A bookmark with both ends in such cells goes when an edit takes them all away, as it does with any deleted content. An edit that would take one end and leave the other is refused.

Edits cannot remove one of a pair of these attribute-carried markers, duplicate them, or reorder them relative to markers inside cells. The guard and export pairing check traverse the attribute fragments and cell content in the order the writer emits them.

`CT_Row` places `tblPrEx` and `trPr` before its content; a marker before `trPr` is not schema-conformant. `CT_Tbl` allows range markers before `tblPr` and also after `tblGrid`; rebuilding places its leading markers after the grid, still before the first row (ECMA-376 Part 4, `wml.xsd`, `CT_Row` and `CT_Tbl`). Untouched XML retains its original order.

Markers inside a container this reader could not take apart otherwise remain with that container's preserved XML. They are not exposed as independent model nodes. Where such a container holds only one end of a range it is `guarded` itself, because removing it would leave the other end without a partner.

A pasted copy of a bookmarked range does not carry the bookmark. Both markers name the same `w:id` and the range they open is the one the file already holds, so a copy of them would open a second range under an identifier the document may spend only once. Where the document no longer holds the bookmark, because its text was cut or is being dragged, the pair comes in with the text ([below](#what-an-edit-does-to-a-bookmark)).
A marker riding along on a table, a row or a cell is taken off a pasted copy as well.
It comes in with a cut table, but not with cells pasted into another table, whose rows they go into.

A placeholder carries the identity of the session it was read from, and an export refuses one from another session as `lost-original`.

The editor has no command that creates, deletes, renames, or navigates to a bookmark.

## What an edit does to a bookmark

Word writes most bookmarks as an empty pair in front of a heading or a clause, or as a pair around its text, and shows neither.
A selection of the paragraph therefore takes in markers the reader cannot see.
The standard says nothing about editing, so an edit is read as one of the text alone, and the bookmark does what it does in Word:

- A bookmark whose text all goes is deleted with it, whether or not the selection reached over its markers. The end of a paragraph, a row and a cell count as text here.
- A bookmark that holds a whole content control stays around it for as long as the edit leaves the control standing, filled again or empty ([Writing over what an inline control holds](./contentControls.md#writing-over-what-an-inline-control-holds)).
- A bookmark that loses part of its text stays on the rest. What is written over that part falls inside it.
- An empty pair goes when the deleted text reaches past it on both sides, and stays when it stands at either edge. Word's documentation says nothing about an empty pair; this is what LibreOffice does.
- Cut and paste, or a drag, moves a bookmark whose text was taken whole. A copy never carries it, nor does a paste from another document or into a footnote or endnote.
- Letters rewritten at the caret are not deleted, so a syllable being composed or a word being corrected keeps the bookmark around it.

Sources: [Word's page on bookmarks](https://support.microsoft.com/en-us/word/troubleshoot-bookmarks) and `isDeleteMark` in LibreOffice's `sw/source/core/doc/docbm.cxx`, read 2026-12-22.

Permission ranges and the markers of a moved passage do not go with their text, because they say who may edit and what was moved rather than name the text.
They go back in at the edge of what was taken, as does a bookmark's marker whose partner stands elsewhere.

`schema/keptMarkers` settles all of this in the transaction that took the text, so one undo takes both back and no state holds half a pair.
An edit is still refused where a marker that must go back in has no simple place to go: one standing between two paragraphs, one a table carries in its attributes, one in a cell under a vertical merge, and one inside an inline content control, unless its bookmark stays around another control in there.
Even that one is refused where the inner control stands at one edge of an outer control that holds more, or the outer control is temporary.
A merge or a deleted column that would leave a row without a cell is refused where that row carries a marker beside its cells or after it, even both ends of one bookmark: a merge moves the text of the row up rather than deleting it, so the bookmark may not go with the row ([Table cell layout](./tableCellLayout.md#rows-an-edit-leaves-without-a-cell)).
For the same reason a merge is refused where it would take any other marker away, such as one beside a cell merged into the one before it, unless both ends of its range stand in cells hidden under a vertical merge.
A bookmark whose text a merge moves goes with that text, or reaches from it to the end that stood outside the merged cells.
A bookmark ending in locked content is not deleted with its text, since taking its end out would edit that content.

Table bookmarks can use the paired `w:colFirst` and `w:colLast` attributes on the start marker. These and `w:displacedByCustomXml` are retained in original XML rather than interpreted.

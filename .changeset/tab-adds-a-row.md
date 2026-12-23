---
"@portone/docx-editor": patch
---

Pressing Tab in the last cell of a table adds a row below and moves the caret into its first cell, in the document and in a footnote or an endnote.
It used to move the focus out of the editor, so what was typed next was lost, and in a list paragraph it changed the list level instead.
Undo takes the row away and puts the caret back; text typed right after the Tab can go in the same step.

Where a lock keeps the table from taking a row, or the last cell from being typed in, Tab changes nothing and the caret stays.
A row the lock refuses is reported through `onEditRefused`.
With a link selected in the last cell, Tab adds the row instead of moving to the link's card, as it already moved on from every other cell.
Shift+Tab in the first cell still leaves the editor.

---
"@portone/docx-editor": patch
---

Text that holds a bookmark can now be typed over, deleted, cut, pasted over and dragged like any other text.
Selecting a bookmarked heading or clause and typing or pressing Delete used to do nothing at all, and so did Backspace at the start of one, because the selection took in an end of the bookmark that is not shown.
As in Word, a bookmark is deleted with the text it is around, stays on what is left when only part of that text goes, and moves with the text when it is cut and pasted or dragged.
A bookmark around a content control stays on it when the control is filled in or emptied.
Links and cross-references to a deleted bookmark lead nowhere, and undo brings the bookmark back.
A copied table with a bookmark that starts or ends between its rows or cells can now be pasted, which adds the table without the bookmark; pasting it used to do nothing.
A block the editor keeps as a placeholder can no longer be deleted while it holds only one end of a bookmark or similar range, which left a document that could not be exported.
Text typed right after a commented passage takes the formatting of that passage instead of the comment's reference mark.

---
"@portone/docx-editor": patch
---

Deleting a column also removes a row that is left with no cell of its own because cells merged from above cover the rest of it, and the row above takes its height.
Such a row used to be given a stray empty cell, and the saved table opened again as a placeholder that could not be edited.

Deleting the column is unavailable where such a row carries a bookmark or a similar marker or is locked against deletion, and where the row above it, or another row a cell reaches down into it from, has locked contents.

After a column is deleted the caret stands in the cell beside it, in the same row where that row is left.
Deleting the last column from the bottom row used to move the caret out of the table.

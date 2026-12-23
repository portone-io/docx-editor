---
"@portone/docx-editor": patch
---

Each cell of a new table row takes the paragraph formatting of the cell it is made from, such as its alignment, paragraph style and list number, whether the row is added by Tab, from the table menu, or by `addRowAfter` or `addRowBefore`.
It used to take the height, shading and borders alone, so a price typed below a right-aligned column stood at the left.
A body row that has only a header row to take it from still starts with plain paragraphs.

A page break before the paragraph, a frame around it and tracked changes on it are not copied.
The bold, size, or color set on the text itself is not copied either.

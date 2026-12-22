---
"@portone/docx-editor": patch
---

A row or a cell made from another one, by adding a row or a column or by splitting a cell, no longer copies the tracked changes recorded on it.
A row added beside one marked as inserted or deleted used to go into the file marked the same way, under the same author.
The cell that stays after a merge or a split keeps its own.

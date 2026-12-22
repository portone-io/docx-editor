---
"@portone/docx-editor": patch
---

Merging every cell of two or more whole rows leaves one row holding the merged cell, at least as tall as the heights set on those rows added up.
It stays a header row only where every row merged into it was one.
It used to add stray empty cells to the table, and the saved table opened again as a placeholder that could not be edited.
The same happened when the columns beside the merged cells were already covered by a cell merged from above, and is fixed there too.

The merge is unavailable where a row it would remove carries a bookmark or a similar marker, or is locked against deletion, and where a cell reaching down beside the merged ones starts in a row whose contents are locked.

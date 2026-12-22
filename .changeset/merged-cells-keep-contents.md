---
"@portone/docx-editor": patch
---

Editing a table no longer strips the cells a file holds under a vertical merge.

A docx writes a cell on every row a vertical merge covers, and only the first one shows on the page.
Any edit in the table, even adding a comment, used to replace the others with empty copies of the first, so their borders, shading, width, paragraph settings, and text were gone from the exported file with nothing said.
They now go back out as they came.
Formatting the merged cell formats them too, splitting it removes them, and a copied table starts over with empty ones.

A table with one end of a bookmark in such a cell used to fail to export after any edit in it, and now exports.
A table with a bookmark right after such a cell now opens for editing instead of standing as a placeholder.

`onlyCommentsChangedBy` and `compareDocx` now see a change to one of those cells, so a returned file that altered one is no longer reported as changed in its comments alone.

Heads-up if you verify returned files on a server: upgrade the page that shows the editor first, have open tabs reloaded, and then upgrade the server.
A server upgraded first answers `body-changed` for every file an earlier editor returns with a comment in a table that has a vertical merge, however honest the file is.

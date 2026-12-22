---
"@portone/docx-editor": patch
---

A row added below a table's header rows is a body row rather than one more header row, whether it is added from the table menu, by `addRowAfter` or `addRowBefore`, or by Tab.
A table grown from its header row alone used to consist of header rows only, and was drawn running past the end of the page instead of breaking across pages.

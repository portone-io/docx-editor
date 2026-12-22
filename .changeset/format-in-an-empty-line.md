---
"@portone/docx-editor": patch
---

A format switched on or off in an empty line stays with the line.
Bold switched off below a bold heading used to be on again after the caret left the line and came back.
The format is written into the document, so undo takes it back and the file keeps it, as in Word.
Formatting a selection reaches the empty lines in it too, and works on empty lines alone; both were left as they were.

The toolbar shows the formatting of the paragraph style in an empty line and on text typed there, so bold is shown as on in a bold heading.

---
"@portone/docx-editor": patch
---

Text typed, composed, or pasted as plain text into an empty paragraph takes the formatting Word keeps for that line, such as its font, size, and color, and the toolbar shows it while the caret is there.
It used to come out in the plain look of the paragraph style, so filling an empty cell of a form gave text unlike the text around it.

Plain text pasted right after a format is switched on with nothing selected takes that format too.

Text typed behind a note's number, a comment, a link, a placeholder, or an image takes the look of the text before it; it used to come out in the look of what it was typed behind.

---
"@portone/docx-editor": patch
---

In the document body, one undo now takes back a word composed over everything a content control holds, such as Hangul written over its placeholder text, and brings back what the word replaced.
The first undo used to leave the control empty, and only a second one brought the text back.

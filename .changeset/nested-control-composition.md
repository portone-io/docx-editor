---
"@portone/docx-editor": patch
---

Composing over the text of a content control that stands inside another, such as writing Hangul over its placeholder, now keeps both controls around the word.
The outer one was lost from the saved file where it was marked as showing a placeholder too.
Pasting into the inner one after deleting what it held lost the outer one in the same way.
Typing into the inner one after deleting what it held was refused where it stands at the end of a group control; the text goes into both now.

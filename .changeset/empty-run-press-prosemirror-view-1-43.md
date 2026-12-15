---
"@portone/docx-editor": patch
---

With prosemirror-view 1.43 or later, pressing the left half of a highlighted blank (a run with no text) put the caret in front of it, so what was typed carried on the text before the blank instead of filling it; the press puts the caret after the blank again.

---
"@portone/docx-editor": patch
---

Text typed, composed, or pasted as plain text over a content control's placeholder takes the formatting the control sets for its contents, as in Word.
Where the control sets none, it takes the look of the text around the control.
It used to keep the placeholder's gray.
The same holds for text typed right after deleting the whole placeholder.
Bold or another format put on a whole placeholder is kept by the text that replaces it.

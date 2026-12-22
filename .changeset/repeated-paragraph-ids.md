---
"@portone/docx-editor": patch
---

Leave a file whose paragraph ids already repeat as it arrived.

Such a file came back changed when it was opened and exported with no edit made, and `onlyCommentsChangedBy` refused it as `body-changed` when a reviewer had only commented.
Files like this are common: the same `w14:paraId` stands on more than one paragraph.
Controls around table cells or rows written exactly alike had the same effect.
Now such a file exports byte for byte when nothing was edited, and a comment on it verifies.

Heads-up: the editor that writes the file is what has to be upgraded, not only the server that verifies it, and a file an older version already saved stays refused.

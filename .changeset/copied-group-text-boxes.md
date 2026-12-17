---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Keep the text boxes of a shape group inside it, once each, when the group is copied, cut, moved or split from the text after it; deleting the group deletes them. A group's text boxes belong to the nearest group drawing before them in their paragraph: `DrawingGroupChild` no longer stores a `group` fingerprint.

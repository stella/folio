---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Keep the text boxes of a shape group inside it, once each, when the group is copied, cut, moved or split from the text after it; deleting the group deletes them. `DrawingGroupChild` replaces `group`, a fingerprint of the whole group, with `text`, a fingerprint of the text the group holds at the text box's path: a text box goes back only into a group in its own revision that still holds that text there, and is otherwise written as a text box of its own.

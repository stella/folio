---
"@stll/docx-core": minor
"@stll/folio-core": minor
---

Keep the text boxes of a shape group inside it, once each, when the group is copied, cut, dragged, moved or split from the text after it; deleting the group deletes them, and a range starting past the group's picture leaves it whole. `DrawingGroupChild` replaces `group`, a fingerprint of the whole group, with `text`, a fingerprint of the text the group holds at the text box's path: a text box goes back only into the group drawing it stands behind, in that drawing's revision, where the group lifts a text box at its path that still holds that text, and is otherwise written as a text box of its own.

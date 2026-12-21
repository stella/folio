---
"@stll/folio-core": minor
---

Header, footer and note editors take commands and clipboard pastes through the session, as the body editor does: a command run in a story's view (an inserted symbol, a link edit, a content control's value, the registry's undo and redo) and a pasted picture or plain text become the session's change in that story, tracked when it suggests. A read-only editor refuses them as not editable. A table of contents is refused in a story as an invalid request, since it lists the body's headings.

A content control's value set in a header, footer or note is read from that story, not from the body.

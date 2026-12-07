---
"@stll/folio-core": minor
"@stll/folio-agents": minor
---

Add the `deleteNote` document operation: it deletes a footnote or endnote through the marker its reference reads as in the block text (`[^1]`, `[^e1]`). Tracked, the reference and the note's text are deleted by the same author, so accepting removes the note and rejecting keeps both; directly, the reference and the note go. `suggest_changes` offers it by default.

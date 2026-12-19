---
"@stll/docx-core": patch
---

Editor intents read a range start that names no `zeroWidthBefore` after the zero-width leaves at its offset, and such an end before them, as the deletion they compile to does: replacing text retires a comment whose start mark stands at the unnamed start, and a paragraph split ending inside a content control refuses whether its end names the gap or not. Text replacing a whole paragraph while retiring comments no longer rewrites the paragraph with every range boundary kept.

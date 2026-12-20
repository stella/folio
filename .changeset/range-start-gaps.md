---
"@stll/docx-core": patch
---

Editor intents read a range start that names no `zeroWidthBefore` after the zero-width leaves at its offset, and such an end before them, as the deletion they compile to does: replacing text retires a comment whose start mark stands at the unnamed start, and a paragraph split ending inside a content control refuses whether its end names the gap or not. Text replacing a whole paragraph goes through the regular replacement instead of rewriting the paragraph with its range boundaries collected before the text, so pending deletions, bookmarks and comment references in it stay where they stand.

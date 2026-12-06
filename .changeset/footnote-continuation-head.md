---
"@stll/folio-core": patch
---

A long footnote now continues on the next page: the line carrying its reference keeps its page while the note's first lines fit below it (two lines under widow/orphan control), the note fills the rest of that page, and its remainder opens the next page's note area under a full-width continuation separator, ahead of that page's own notes. The headless layout (export, CLI render) now continues notes the same way the editor does, and a page's own notes no longer share the room reserved for a continued note.

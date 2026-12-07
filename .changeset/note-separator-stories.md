---
"@stll/folio-core": patch
"@stll/docx-core": patch
---

A page whose footnote area opens with the rest of a note now opens it with the height of the document's `w:continuationSeparator` footnote story, and endnote areas open with the endnotes part's own `w:separator` and `w:continuationSeparator` stories, with the spacing their paragraphs take from the styles. A part without those stories keeps the previous separator.

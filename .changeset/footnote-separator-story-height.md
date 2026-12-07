---
"@stll/folio-core": patch
"@stll/docx-core": patch
---

A page's footnote area now opens with the height of the document's `w:separator` footnote story: its line and the spacing its paragraph takes from the styles, such as the space after of the Normal style. The body above the notes ends where that story needs it to, and the separator rule crosses the middle of the story's line. A document without a separator story keeps the previous 12px separator band.

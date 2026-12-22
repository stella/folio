---
"@stll/folio-core": minor
"@stll/docx-core": minor
---

Each applied operation's receipt names the paragraphs it put in, in document order, as `blockIds`: an inserted block's paragraphs, a new table's, row's or column's cell paragraphs, a split's second half. A preview names the ones the batch would put in. `@stll/docx-core/ops` exports `storyBodyParagraphIds`, a story's paragraph ids read through the package id cache.
